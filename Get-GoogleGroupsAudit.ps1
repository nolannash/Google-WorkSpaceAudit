<#
.SYNOPSIS
    Audits Google Workspace groups and their memberships in parallel.

.DESCRIPTION
    Uses GAMADV-XTD3 (or GAM7) to fetch all groups in a Workspace domain and then retrieves
    the membership of each group in parallel using a runspace pool (far faster than Start-Job
    on Windows PowerShell 5.1).

    For each group: retrieves all members with their role and type (USER/GROUP). Member type
    lets you identify nested group memberships. Runs standalone or from an orchestrator.

.PARAMETER FullDomain
    Primary domain to audit. Auto-detected from `gam info domain` if omitted.

.PARAMETER OutputPath
    Directory to write the CSV to. Defaults to the script's outputs/ folder.

.PARAMETER MaxThreads
    Maximum concurrent runspaces for member lookups. Default 8.
    Higher values are faster but risk hitting Google API rate limits.

.EXAMPLE
    .\Get-GoogleGroupsAudit.ps1
    Auto-detects domain, uses default threading.

.EXAMPLE
    .\Get-GoogleGroupsAudit.ps1 -MaxThreads 15
    More aggressive parallelism for large domains.

.NOTES
    Author:         Nash Consulting
    Requires:       PowerShell 5.1+, GAMADV-XTD3 6.20.00+ or GAM 7.00.00+
    References:
    - https://github.com/taers232c/GAMADV-XTD3/wiki/Groups

.LINK
    https://github.com/nolannash/Google-WorkspaceAudit
#>

[CmdletBinding()]
param(
    [string]$FullDomain,
    [string]$OutputPath,
    [int]$MaxThreads = 8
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
            Write-Log "  [WARN] Detected Legacy GAM $($Matches[1]).$($Matches[2]).$($Matches[3])" -Color Red
            Write-Log "         This toolkit requires GAMADV-XTD3 or GAM 7.x." -Color Red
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

# --- Member Lookup Script Block (runs in runspace pool) ---

$MemberLookupScript = {
    param(
        [string]$GroupEmail
    )

    $details     = @()
    $memberCount = 0
    $status      = 'Success'

    $tempFile = [System.IO.Path]::GetTempFileName()

    try {
        # Direct invocation (no Invoke-Expression) avoids quoting/injection issues
        & gam print group-members group "$GroupEmail" 2>$null | Out-File -FilePath $tempFile -Encoding UTF8

        if ($LASTEXITCODE -ne 0) {
            $status = 'Access Denied'
        }
        elseif ((Get-Item $tempFile).Length -eq 0) {
            $status = 'No Members'
        }
        else {
            $members = Import-Csv -Path $tempFile -ErrorAction Stop
            foreach ($m in $members) {
                $memberCount++
                $name = if ($m.name -and $m.name -ne 'Unknown') { $m.name.Trim() }
                        elseif ($m.email) { $m.email.Trim() }
                        else { 'Unknown' }
                $role = if ($m.role) { $m.role.Trim().ToUpper() } else { 'MEMBER' }
                $type = if ($m.type) { $m.type.Trim().ToUpper() } else { 'USER' }
                $email = if ($m.email) { $m.email.Trim() } else { '' }

                # Format: "Name <email> (ROLE, TYPE)" — email included for orchestrator's membership join
                $entry = if ($email -and $name -ne $email) { "$name <$email> ($role, $type)" }
                         else { "$name ($role, $type)" }
                $details += $entry
            }
        }
    }
    catch {
        $status = "Error: $($_.Exception.Message)"
    }
    finally {
        if (Test-Path $tempFile) { Remove-Item $tempFile -Force -ErrorAction SilentlyContinue }
    }

    $concat = if ($details.Count -gt 0) { $details -join '; ' } else { $status }

    [PSCustomObject]@{
        GroupEmail        = $GroupEmail
        ActualMemberCount = $memberCount
        MemberCountStatus = $status
        MembershipDetails = $concat
    }
}

# --- Initialize ---

if (-not $OutputPath) { $OutputPath = Join-Path $PSScriptRoot "outputs" }
if (-not (Test-Path $OutputPath)) { New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null }

$Timestamp      = Get-Date -Format 'yyyyMMdd_HHmmss'
$script:LogFile = Join-Path $OutputPath "Get-GoogleGroupsAudit_$Timestamp.log"
Set-Content -Path $script:LogFile -Value "Get-GoogleGroupsAudit - $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"

Write-Log ""
Write-Log "Get-GoogleGroupsAudit" -Color Green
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
Write-Log "  Max Threads: $MaxThreads" -Color White

# --- Fetch Groups ---

$GroupsTempFile = Join-Path $env:TEMP "gam_groups_$Timestamp.csv"
$OutputFile     = Join-Path $OutputPath "${DomainShort}_Groups_$Timestamp.csv"

try {
    Write-Log ""
    Write-Log "Step 1: Fetching all groups..." -Color Cyan

    # allfields returns every group attribute; we'll preserve them in the output
    # Ref: https://github.com/taers232c/GAMADV-XTD3/wiki/Groups
    & gam print groups allfields | Out-File -FilePath $GroupsTempFile -Encoding UTF8
    if ($LASTEXITCODE -ne 0) { throw "Failed to fetch groups." }

    $groupsData = Import-Csv -Path $GroupsTempFile -ErrorAction Stop
    if (-not $groupsData -or $groupsData.Count -eq 0) {
        Write-Log "  No groups found." -Color Yellow
        exit 0
    }

    Write-Log "  [OK] Retrieved $($groupsData.Count) groups." -Color Green

    # --- Runspace Pool Member Lookups ---

    Write-Log ""
    Write-Log "Step 2: Fetching members for each group (parallel, $MaxThreads threads)..." -Color Cyan

    # Build runspace pool - much faster than Start-Job since no PS process spin-up
    $runspacePool = [runspacefactory]::CreateRunspacePool(1, $MaxThreads)
    $runspacePool.Open()

    # Kick off all jobs
    $jobs = foreach ($group in $groupsData) {
        $ps = [powershell]::Create().AddScript($MemberLookupScript).AddArgument($group.email)
        $ps.RunspacePool = $runspacePool

        [PSCustomObject]@{
            PowerShell = $ps
            Handle     = $ps.BeginInvoke()
            Group      = $group
        }
    }

    # Collect results with progress
    $total          = $jobs.Count
    $completed      = 0
    $enhanced       = @()
    $totalMembers   = 0
    $errorCount     = 0

    foreach ($job in $jobs) {
        $result = $job.PowerShell.EndInvoke($job.Handle)
        $job.PowerShell.Dispose()
        $completed++

        # Clone original group row and add membership fields
        $row = $job.Group.PSObject.Copy()
        if ($result) {
            $row | Add-Member -NotePropertyName 'ActualMemberCount' -NotePropertyValue $result.ActualMemberCount -Force
            $row | Add-Member -NotePropertyName 'MemberCountStatus' -NotePropertyValue $result.MemberCountStatus -Force
            $row | Add-Member -NotePropertyName 'MembershipDetails' -NotePropertyValue $result.MembershipDetails -Force

            $totalMembers += $result.ActualMemberCount
            if ($result.MemberCountStatus -like 'Error*') { $errorCount++ }
        }
        $enhanced += $row

        # Progress update every 10 groups or on completion
        if ($completed % 10 -eq 0 -or $completed -eq $total) {
            Write-Progress -Activity "Fetching group members" -Status "$completed of $total" -PercentComplete (($completed / $total) * 100)
            Write-Log "  [$completed/$total] groups processed" -Color Gray
        }
    }
    Write-Progress -Activity "Fetching group members" -Completed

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
    Write-Log "  Groups: $($enhanced.Count) | Total members: $totalMembers | Avg/group: $avgMembers | Errors: $errorCount"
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
    if (Test-Path $GroupsTempFile) { Remove-Item $GroupsTempFile -Force -ErrorAction SilentlyContinue }
}