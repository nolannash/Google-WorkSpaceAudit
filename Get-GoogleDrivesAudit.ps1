<#
.SYNOPSIS
    Audits Google Workspace shared drives and their ACLs in parallel.

.DESCRIPTION
    Uses GAMADV-XTD3 (or GAM7) to fetch all shared (team) drives in a Workspace domain,
    then retrieves the ACL (permission list) for each drive in parallel using a runspace pool.

    By default, outputs drive ACLs as-is (groups shown as groups). Use -ExpandGroups to
    recursively expand group members, producing a fully flattened user list per drive
    (slower, but useful for compliance audits that need "who can access this drive" answers).

.PARAMETER FullDomain
    Primary domain to audit. Auto-detected from `gam info domain` if omitted.

.PARAMETER OutputPath
    Directory to write the CSV to. Defaults to the script's outputs/ folder.

.PARAMETER MaxThreads
    Maximum concurrent runspaces for ACL lookups. Default 8.

.PARAMETER ExpandGroups
    If specified, expands group ACL entries to their individual members (recursive lookup).
    Slower but gives a complete "who has access" picture.

.EXAMPLE
    .\Get-GoogleDrivesAudit.ps1
    Basic audit, groups shown as groups.

.EXAMPLE
    .\Get-GoogleDrivesAudit.ps1 -ExpandGroups
    Full audit with group membership expansion (compliance use case).

.NOTES
    Author:         Nash Consulting
    Requires:       PowerShell 5.1+, GAMADV-XTD3 6.20.00+ or GAM 7.00.00+
    References:
    - https://github.com/taers232c/GAMADV-XTD3/wiki/Shared-Drives

.LINK
    https://github.com/nolannash/Google-WorkspaceAudit
#>

[CmdletBinding()]
param(
    [string]$FullDomain,
    [string]$OutputPath,
    [int]$MaxThreads = 8,
    [switch]$ExpandGroups
)

# --- Shared Helper Functions ---

function Write-Log {
    param(
        [string]$Message,
        [ConsoleColor]$Color = 'White'
    )
    Write-Host $Message -ForegroundColor $Color
    if ($script:LogFile) {
        Add-Content -Path $script:LogFile -Value "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $Message"
    }
}

function Test-GamVersion {
    try {
        $versionOutput = & gam version 2>&1
        if ($LASTEXITCODE -ne 0) { throw "'gam version' returned exit code $LASTEXITCODE" }

        $firstLine = ($versionOutput | Select-Object -First 1).ToString().Trim()

        if ($firstLine -match '^GAMADV-XTD3\s+(\d+\.\d+\.\d+)') {
            Write-Log "  [OK] Detected GAMADV-XTD3 $($Matches[1])" -Color Green
            return $true
        }
        elseif ($firstLine -match '^GAM\s+(\d+)\.(\d+)\.(\d+)') {
            if ([int]$Matches[1] -ge 7) {
                Write-Log "  [OK] Detected GAM $($Matches[1]).$($Matches[2]).$($Matches[3])" -Color Green
                return $true
            }
            Write-Log "  [WARN] Detected Legacy GAM - upgrade to GAMADV-XTD3 or GAM 7.x" -Color Red
            return $false
        }
        Write-Log "  [WARN] Could not identify GAM variant from: $firstLine" -Color Yellow
        return $true
    }
    catch {
        Write-Log "  [FAIL] GAM is not accessible: $($_.Exception.Message)" -Color Red
        return $false
    }
}

function Get-GamDomain {
    try {
        $output = & gam info domain 2>&1
        if ($LASTEXITCODE -ne 0) { throw "'gam info domain' failed." }
        $match = $output | Select-String -Pattern "Primary Domain:" | Select-Object -First 1
        if ($match) { return ($match.ToString() -split ':', 2)[1].Trim() }
        throw "Could not find 'Primary Domain:' in GAM output."
    }
    catch {
        Write-Log "  [FAIL] Could not detect domain: $($_.Exception.Message)" -Color Red
        return $null
    }
}

# --- ACL Lookup Script Block (runs in runspace pool) ---
# GAM print teamdriveacls oneitemperrow returns one row per permission, simplifying parsing.
# Ref: https://github.com/taers232c/GAMADV-XTD3/wiki/Shared-Drives
$AclLookupScript = {
    param(
        [string]$DriveId,
        [string]$DriveName,
        [bool]$ExpandGroups
    )

    $acls = @()
    $memberCount = 0
    $status = 'Success'
    $aclTempFile = [System.IO.Path]::GetTempFileName()

    try {
        & gam print teamdriveacls teamdriveid "$DriveId" oneitemperrow 2>$null | Out-File -FilePath $aclTempFile -Encoding UTF8

        if ($LASTEXITCODE -ne 0) {
            $status = 'Access Denied'
        }
        elseif ((Get-Item $aclTempFile).Length -eq 0) {
            $status = 'No ACLs'
        }
        else {
            $aclData = Import-Csv -Path $aclTempFile -ErrorAction Stop

            foreach ($acl in $aclData) {
                if (-not $acl) { continue }

                # GAM output columns vary slightly by version. Handle the common ones.
                # Reference the top-level property with flexible field mapping.
                $email = ''
                foreach ($f in 'emailAddress', 'permissions.emailAddress', 'email') {
                    if ($acl.PSObject.Properties[$f] -and $acl.$f) { $email = $acl.$f.Trim(); break }
                }
                $name = ''
                foreach ($f in 'displayName', 'permissions.displayName', 'name') {
                    if ($acl.PSObject.Properties[$f] -and $acl.$f) { $name = $acl.$f.Trim(); break }
                }
                $role = 'UNKNOWN'
                foreach ($f in 'role', 'permissions.role') {
                    if ($acl.PSObject.Properties[$f] -and $acl.$f) { $role = $acl.$f.Trim().ToUpper(); break }
                }
                $type = 'USER'
                foreach ($f in 'type', 'permissions.type') {
                    if ($acl.PSObject.Properties[$f] -and $acl.$f) { $type = $acl.$f.Trim().ToUpper(); break }
                }

                if (-not $name) { $name = $email }
                if (-not $name -and -not $email) { continue }

                # If expansion is enabled and this is a group, fetch its members
                if ($ExpandGroups -and $type -eq 'GROUP' -and $email) {
                    $groupTempFile = [System.IO.Path]::GetTempFileName()
                    try {
                        & gam print group-members group "$email" 2>$null | Out-File -FilePath $groupTempFile -Encoding UTF8
                        if ($LASTEXITCODE -eq 0 -and (Get-Item $groupTempFile).Length -gt 0) {
                            $gm = Import-Csv -Path $groupTempFile -ErrorAction SilentlyContinue
                            foreach ($member in $gm) {
                                $mEmail = if ($member.email) { $member.email.Trim() } else { '' }
                                $mName  = if ($member.name -and $member.name -ne 'Unknown') { $member.name.Trim() }
                                          elseif ($mEmail) { $mEmail }
                                          else { 'Unknown' }
                                $mRole  = if ($member.role) { $member.role.Trim().ToUpper() } else { 'MEMBER' }
                                $entry  = if ($mEmail -and $mName -ne $mEmail) {
                                            "$mName <$mEmail> [via Group: $name] (Drive: $role, Group: $mRole)"
                                          } else {
                                            "$mName [via Group: $name] (Drive: $role, Group: $mRole)"
                                          }
                                $acls += $entry
                                $memberCount++
                            }
                        }
                        else {
                            $acls += "$name [GROUP - members not accessible] ($role, GROUP)"
                            $memberCount++
                        }
                    }
                    finally {
                        if (Test-Path $groupTempFile) { Remove-Item $groupTempFile -Force -ErrorAction SilentlyContinue }
                    }
                }
                else {
                    # Include email in output when it differs from name (for orchestrator's membership join)
                    $entry = if ($email -and $name -ne $email) { "$name <$email> ($role, $type)" }
                             else { "$name ($role, $type)" }
                    $acls += $entry
                    $memberCount++
                }
            }
        }
    }
    catch {
        $status = "Error: $($_.Exception.Message)"
    }
    finally {
        if (Test-Path $aclTempFile) { Remove-Item $aclTempFile -Force -ErrorAction SilentlyContinue }
    }

    $concat = if ($acls.Count -gt 0) { $acls -join '; ' } else { $status }

    [PSCustomObject]@{
        DriveId           = $DriveId
        ActualMemberCount = $memberCount
        MemberCountStatus = $status
        MembershipDetails = $concat
    }
}

# --- Initialize ---

if (-not $OutputPath) { $OutputPath = Join-Path $PSScriptRoot "outputs" }
if (-not (Test-Path $OutputPath)) { New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null }

$Timestamp      = Get-Date -Format 'yyyyMMdd_HHmmss'
$script:LogFile = Join-Path $OutputPath "Get-GoogleDrivesAudit_$Timestamp.log"
Set-Content -Path $script:LogFile -Value "Get-GoogleDrivesAudit - $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"

Write-Log ""
Write-Log "Get-GoogleDrivesAudit" -Color Green
Write-Log ("=" * 60) -Color Cyan

# --- Validate GAM ---

Write-Log ""
Write-Log "Validating GAM installation..." -Color Cyan
if (-not (Test-GamVersion)) { exit 1 }

# --- Resolve Domain ---

if (-not $FullDomain) {
    Write-Log ""
    Write-Log "Detecting domain..." -Color Cyan
    $FullDomain = Get-GamDomain
    if (-not $FullDomain) { exit 1 }
}
$DomainShort = ($FullDomain -split '\.')[0]
Write-Log "  Domain: $FullDomain" -Color White
Write-Log "  Max Threads: $MaxThreads | Expand Groups: $ExpandGroups" -Color White

# --- Fetch Drives ---

$DrivesTempFile = Join-Path $env:TEMP "gam_drives_$Timestamp.csv"
$OutputFile     = Join-Path $OutputPath "${DomainShort}_Drives_$Timestamp.csv"

try {
    Write-Log ""
    Write-Log "Step 1: Fetching all shared drives..." -Color Cyan

    # `print teamdrives` returns all shared drives visible to admin
    & gam print teamdrives | Out-File -FilePath $DrivesTempFile -Encoding UTF8
    if ($LASTEXITCODE -ne 0) { throw "Failed to fetch shared drives." }

    $drivesData = Import-Csv -Path $DrivesTempFile -ErrorAction Stop
    if (-not $drivesData -or $drivesData.Count -eq 0) {
        Write-Log "  No shared drives found." -Color Yellow
        exit 0
    }

    Write-Log "  [OK] Retrieved $($drivesData.Count) shared drives." -Color Green

    # --- Runspace Pool ACL Lookups ---

    Write-Log ""
    Write-Log "Step 2: Fetching ACLs for each drive (parallel, $MaxThreads threads)..." -Color Cyan

    $runspacePool = [runspacefactory]::CreateRunspacePool(1, $MaxThreads)
    $runspacePool.Open()

    $jobs = foreach ($drive in $drivesData) {
        $ps = [powershell]::Create().
              AddScript($AclLookupScript).
              AddArgument($drive.id).
              AddArgument($drive.name).
              AddArgument([bool]$ExpandGroups)
        $ps.RunspacePool = $runspacePool

        [PSCustomObject]@{
            PowerShell = $ps
            Handle     = $ps.BeginInvoke()
            Drive      = $drive
        }
    }

    # Collect results with progress
    $total       = $jobs.Count
    $completed   = 0
    $enhanced    = @()
    $totalMembers = 0
    $errorCount  = 0

    foreach ($job in $jobs) {
        $result = $job.PowerShell.EndInvoke($job.Handle)
        $job.PowerShell.Dispose()
        $completed++

        $row = $job.Drive.PSObject.Copy()
        if ($result) {
            $row | Add-Member -NotePropertyName 'ActualMemberCount' -NotePropertyValue $result.ActualMemberCount -Force
            $row | Add-Member -NotePropertyName 'MemberCountStatus' -NotePropertyValue $result.MemberCountStatus -Force
            $row | Add-Member -NotePropertyName 'MembershipDetails' -NotePropertyValue $result.MembershipDetails -Force

            $totalMembers += $result.ActualMemberCount
            if ($result.MemberCountStatus -like 'Error*') { $errorCount++ }
        }
        $enhanced += $row

        if ($completed % 5 -eq 0 -or $completed -eq $total) {
            Write-Progress -Activity "Fetching drive ACLs" -Status "$completed of $total" -PercentComplete (($completed / $total) * 100)
            Write-Log "  [$completed/$total] drives processed" -Color Gray
        }
    }
    Write-Progress -Activity "Fetching drive ACLs" -Completed

    $runspacePool.Close()
    $runspacePool.Dispose()

    # --- Export ---

    Write-Log ""
    Write-Log "Step 3: Exporting CSV..." -Color Cyan
    $enhanced | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8
    Write-Log "  [OK] Written to: $OutputFile" -Color Green

    # --- Stats ---

    $avgMembers = if ($enhanced.Count -gt 0) { [math]::Round($totalMembers / $enhanced.Count, 1) } else { 0 }
    Write-Log ""
    Write-Log ("=" * 60) -Color Cyan
    Write-Log "  Drives: $($enhanced.Count) | Total ACL entries: $totalMembers | Avg/drive: $avgMembers | Errors: $errorCount"
    Write-Log ""

    Write-Output $OutputFile
}
catch {
    Write-Log ""
    Write-Log "[FAIL] $($_.Exception.Message)" -Color Red
    if ($runspacePool) {
        try { $runspacePool.Close(); $runspacePool.Dispose() } catch {}
    }
    exit 1
}
finally {
    if (Test-Path $DrivesTempFile) { Remove-Item $DrivesTempFile -Force -ErrorAction SilentlyContinue }
}