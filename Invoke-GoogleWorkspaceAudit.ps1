<#
.SYNOPSIS
    Orchestrates a comprehensive Google Workspace audit (users, groups, shared drives).

.DESCRIPTION
    Runs Get-GoogleUsersAudit.ps1, Get-GoogleGroupsAudit.ps1, and Get-GoogleDrivesAudit.ps1
    in sequence, then enhances the user data by cross-referencing group and drive memberships.

    If the ImportExcel module is available, produces a single multi-sheet Excel workbook
    (Users, Groups, Shared Drives). Otherwise outputs individual CSVs.

    Audit sequence: Groups → Drives → Users (users last because we need group/drive CSVs
    to enhance user records with membership data).

.PARAMETER FullDomain
    The primary domain to audit. If omitted, prompts the user after confirming GAM's current domain.

.PARAMETER OutputPath
    Directory for all output files. Defaults to the script's outputs/ folder.

.PARAMETER MaxThreads
    Concurrency for group/drive lookups. Default 8.

.PARAMETER SkipExcel
    Skip Excel workbook creation even if ImportExcel is installed.

.PARAMETER ExpandDriveGroups
    Pass -ExpandGroups to the drives audit (expands group ACLs to individual members).

.EXAMPLE
    .\Invoke-GoogleWorkspaceAudit.ps1

.EXAMPLE
    .\Invoke-GoogleWorkspaceAudit.ps1 -FullDomain "company.com" -MaxThreads 15

.NOTES
    Author:         Nash Consulting
    Requires:       PowerShell 5.1+, GAMADV-XTD3 6.20.00+ or GAM 7.00.00+
    Optional:       ImportExcel PowerShell module (for combined .xlsx output)

.LINK
    https://github.com/nolannash/Google-WorkspaceAudit
#>

[CmdletBinding()]
param(
    [string]$FullDomain,
    [string]$OutputPath,
    [int]$MaxThreads = 8,
    [switch]$SkipExcel,
    [switch]$ExpandDriveGroups
)

# --- Helpers ---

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
            Write-Log "  [WARN] Detected Legacy GAM - requires GAMADV-XTD3 or GAM 7.x" -Color Red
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

function Get-EmailsFromMembershipDetails {
    <#
    .SYNOPSIS
        Extracts email addresses from the MembershipDetails column produced by the
        Groups and Drives audit scripts. Handles formats:
          "Name <email@domain.com> (ROLE, TYPE)"
          "email@domain.com (ROLE, TYPE)"
        Returns an array of lowercase email addresses.
    #>
    param([string]$Details)

    if ([string]::IsNullOrWhiteSpace($Details)) { return @() }
    if ($Details -in 'No Members', 'Access Denied', 'No ACLs') { return @() }

    # Standard email regex
    $emailPattern = '([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})'
    $matchResults = [regex]::Matches($Details, $emailPattern)
    return @($matchResults | ForEach-Object { $_.Value.ToLower() } | Select-Object -Unique)
}

function Add-UserMemberships {
    <#
    .SYNOPSIS
        Enhances the users CSV with Group Memberships and Drive Access columns by
        cross-referencing the groups and drives CSVs.
    #>
    param(
        [string]$UsersCsv,
        [string]$GroupsCsv,
        [string]$DrivesCsv,
        [string]$OutputFile
    )

    Write-Log ""
    Write-Log "Enhancing user data with group and drive memberships..." -Color Cyan

    $users = Import-Csv -Path $UsersCsv

    # Initialize per-user membership sets (using HashSet to auto-dedupe)
    $userGroups = @{}
    $userDrives = @{}
    foreach ($u in $users) {
        $email = $u.'Email Address'.ToLower()
        $userGroups[$email] = [System.Collections.Generic.HashSet[string]]::new()
        $userDrives[$email] = [System.Collections.Generic.HashSet[string]]::new()
    }

    # Walk groups CSV
    if ($GroupsCsv -and (Test-Path $GroupsCsv)) {
        $groups = Import-Csv -Path $GroupsCsv
        # Determine group name column (email is consistently 'email')
        $nameCol = if ($groups[0].PSObject.Properties['name']) { 'name' } else { 'email' }

        foreach ($g in $groups) {
            $groupLabel = $g.$nameCol
            $emails = Get-EmailsFromMembershipDetails -Details $g.MembershipDetails
            foreach ($email in $emails) {
                if ($userGroups.ContainsKey($email)) {
                    [void]$userGroups[$email].Add($groupLabel)
                }
            }
        }
        Write-Log "  [OK] Processed $($groups.Count) groups." -Color Green
    }

    # Walk drives CSV
    if ($DrivesCsv -and (Test-Path $DrivesCsv)) {
        $drives = Import-Csv -Path $DrivesCsv
        $nameCol = if ($drives[0].PSObject.Properties['name']) { 'name' } else { 'id' }

        foreach ($d in $drives) {
            $driveLabel = $d.$nameCol
            $emails = Get-EmailsFromMembershipDetails -Details $d.MembershipDetails
            foreach ($email in $emails) {
                if ($userDrives.ContainsKey($email)) {
                    [void]$userDrives[$email].Add($driveLabel)
                }
            }
        }
        Write-Log "  [OK] Processed $($drives.Count) shared drives." -Color Green
    }

    # Build enhanced rows
    $enhanced = foreach ($u in $users) {
        $email   = $u.'Email Address'.ToLower()
        $groupsStr = if ($userGroups[$email].Count -gt 0) { ($userGroups[$email] | Sort-Object) -join '; ' } else { 'No Group Memberships' }
        $drivesStr = if ($userDrives[$email].Count -gt 0) { ($userDrives[$email] | Sort-Object) -join '; ' } else { 'No Drive Access' }

        [PSCustomObject]@{
            'Full Name'         = $u.'Full Name'
            'User ID'           = $u.'User ID'
            'Email Address'     = $u.'Email Address'
            '2SV Status'        = $u.'2SV Status'
            'Assigned License'  = $u.'Assigned License'
            'Status'            = $u.Status
            'Group Memberships' = $groupsStr
            'Drive Access'      = $drivesStr
        }
    }

    $enhanced | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8
    Write-Log "  [OK] Enhanced user data written to: $OutputFile" -Color Green
    return $OutputFile
}

function New-CombinedExcelReport {
    <#
    .SYNOPSIS
        Builds a multi-sheet Excel workbook from the three CSV outputs.
        Silently skips if ImportExcel is not available.
    #>
    param(
        [string]$UsersCsv,
        [string]$GroupsCsv,
        [string]$DrivesCsv,
        [string]$OutputFile
    )

    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Write-Log ""
        Write-Log "ImportExcel module not installed. Skipping Excel workbook." -Color Yellow
        Write-Log "  Install with: Install-Module ImportExcel -Scope CurrentUser" -Color Gray
        return $null
    }

    Import-Module ImportExcel -Force -ErrorAction Stop

    Write-Log ""
    Write-Log "Building combined Excel workbook..." -Color Cyan

    $params = @{
        AutoSize     = $true
        AutoFilter   = $true
        BoldTopRow   = $true
        FreezeTopRow = $true
    }

    if ($UsersCsv -and (Test-Path $UsersCsv)) {
        Import-Csv $UsersCsv | Export-Excel -Path $OutputFile -WorksheetName "Users" -TableStyle Medium2 @params
        Write-Log "  [OK] Added Users sheet" -Color Green
    }
    if ($GroupsCsv -and (Test-Path $GroupsCsv)) {
        Import-Csv $GroupsCsv | Export-Excel -Path $OutputFile -WorksheetName "Groups" -TableStyle Medium6 @params
        Write-Log "  [OK] Added Groups sheet" -Color Green
    }
    if ($DrivesCsv -and (Test-Path $DrivesCsv)) {
        Import-Csv $DrivesCsv | Export-Excel -Path $OutputFile -WorksheetName "Shared Drives" -TableStyle Medium4 @params
        Write-Log "  [OK] Added Shared Drives sheet" -Color Green
    }

    Write-Log "  [OK] Workbook: $OutputFile" -Color Green
    return $OutputFile
}

# --- Initialize ---

if (-not $OutputPath) { $OutputPath = Join-Path $PSScriptRoot "outputs" }
if (-not (Test-Path $OutputPath)) { New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null }

$Timestamp      = Get-Date -Format 'yyyyMMdd_HHmmss'
$script:LogFile = Join-Path $OutputPath "Invoke-GoogleWorkspaceAudit_$Timestamp.log"
Set-Content -Path $script:LogFile -Value "Invoke-GoogleWorkspaceAudit - $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"

Write-Log ""
Write-Log ("=" * 60) -Color Cyan
Write-Log "  Google Workspace Comprehensive Audit" -Color Green
Write-Log ("=" * 60) -Color Cyan
Write-Log ""

# --- Validate GAM ---

Write-Log "Step 1: Validating GAM installation..." -Color Cyan
if (-not (Test-GamVersion)) { exit 1 }

# --- Resolve Domain ---

Write-Log ""
Write-Log "Step 2: Resolving domain..." -Color Cyan

$currentDomain = Get-GamDomain
if (-not $currentDomain) { exit 1 }

if (-not $FullDomain) {
    Write-Log "  GAM is currently configured for: $currentDomain" -Color White
    $confirm = Read-Host "  Audit this domain? (Y/n)"
    if ($confirm -and $confirm.ToLower() -ne 'y' -and $confirm -ne '') {
        Write-Log "  Configure GAM for the correct domain ('gam select <profile> save') and re-run." -Color Yellow
        exit 0
    }
    $FullDomain = $currentDomain
}
elseif ($FullDomain.ToLower() -ne $currentDomain.ToLower()) {
    Write-Log "  [WARN] Requested '$FullDomain' but GAM is configured for '$currentDomain'" -Color Yellow
    Write-Log "  Configure GAM to match, or omit -FullDomain to use the active profile." -Color Yellow
    exit 1
}

$DomainShort = ($FullDomain -split '\.')[0]
Write-Log "  Domain: $FullDomain" -Color Green

# --- Locate Sub-Scripts ---

Write-Log ""
Write-Log "Step 3: Locating audit scripts..." -Color Cyan

$scripts = @{
    Users  = Join-Path $PSScriptRoot "Get-GoogleUsersAudit.ps1"
    Groups = Join-Path $PSScriptRoot "Get-GoogleGroupsAudit.ps1"
    Drives = Join-Path $PSScriptRoot "Get-GoogleDrivesAudit.ps1"
}

foreach ($key in $scripts.Keys) {
    if (-not (Test-Path $scripts[$key])) {
        Write-Log "  [FAIL] Missing: $($scripts[$key])" -Color Red
        exit 1
    }
    Write-Log "  [OK] Found $key audit: $($scripts[$key] | Split-Path -Leaf)" -Color Green
}

# --- Confirm ---

Write-Log ""
Write-Log ("=" * 60) -Color Cyan
Write-Log "  Audit Plan" -Color Cyan
Write-Log ("=" * 60) -Color Cyan
Write-Log "  Domain:       $FullDomain"
Write-Log "  Output:       $OutputPath"
Write-Log "  Max Threads:  $MaxThreads"
Write-Log "  Expand Group ACLs on drives: $ExpandDriveGroups"
Write-Log "  Combined Excel: $(-not $SkipExcel)"

$proceed = Read-Host "`n  Proceed? (Y/n)"
if ($proceed -and $proceed.ToLower() -ne 'y' -and $proceed -ne '') {
    Write-Log "Cancelled." -Color Yellow
    exit 0
}

# --- Run Audits ---

$startTime = Get-Date

# Groups first (needed to enhance users)
Write-Log ""
Write-Log ("=" * 60) -Color Cyan
Write-Log "Step 4: Groups Audit" -Color Cyan
Write-Log ("=" * 60) -Color Cyan
$groupsCsv = & $scripts.Groups -FullDomain $FullDomain -OutputPath $OutputPath -MaxThreads $MaxThreads | Select-Object -Last 1

# Drives second
Write-Log ""
Write-Log ("=" * 60) -Color Cyan
Write-Log "Step 5: Shared Drives Audit" -Color Cyan
Write-Log ("=" * 60) -Color Cyan

$driveParams = @{
    FullDomain = $FullDomain
    OutputPath = $OutputPath
    MaxThreads = $MaxThreads
}
if ($ExpandDriveGroups) { $driveParams['ExpandGroups'] = $true }
$drivesCsv = & $scripts.Drives @driveParams | Select-Object -Last 1

# Users last (will be enhanced)
Write-Log ""
Write-Log ("=" * 60) -Color Cyan
Write-Log "Step 6: Users Audit" -Color Cyan
Write-Log ("=" * 60) -Color Cyan
$usersCsv = & $scripts.Users -FullDomain $FullDomain -OutputPath $OutputPath | Select-Object -Last 1

# --- Enhance Users ---

Write-Log ""
Write-Log ("=" * 60) -Color Cyan
Write-Log "Step 7: Merging Membership Data" -Color Cyan
Write-Log ("=" * 60) -Color Cyan

$enhancedUsersCsv = Join-Path $OutputPath "${DomainShort}_Users_Enhanced_$Timestamp.csv"
if ($usersCsv -and (Test-Path $usersCsv)) {
    Add-UserMemberships -UsersCsv $usersCsv -GroupsCsv $groupsCsv -DrivesCsv $drivesCsv -OutputFile $enhancedUsersCsv | Out-Null
}
else {
    Write-Log "  [WARN] Users CSV missing, skipping enhancement." -Color Yellow
    $enhancedUsersCsv = $null
}

# --- Build Excel ---

$excelFile = $null
if (-not $SkipExcel) {
    $excelFile = Join-Path $OutputPath "${DomainShort}_WorkspaceAudit_$Timestamp.xlsx"
    $result = New-CombinedExcelReport -UsersCsv $enhancedUsersCsv -GroupsCsv $groupsCsv -DrivesCsv $drivesCsv -OutputFile $excelFile
    if (-not $result) { $excelFile = $null }
}

# --- Summary ---

$duration = (Get-Date) - $startTime
Write-Log ""
Write-Log ("=" * 60) -Color Cyan
Write-Log "  Audit Complete" -Color Green
Write-Log ("=" * 60) -Color Cyan
Write-Log "  Duration: $($duration.Hours)h $($duration.Minutes)m $($duration.Seconds)s"
Write-Log "  Output:   $OutputPath"
Write-Log ""
Write-Log "  Files produced:"
if ($enhancedUsersCsv -and (Test-Path $enhancedUsersCsv)) {
    Write-Log "    Users (enhanced):  $($enhancedUsersCsv | Split-Path -Leaf)" -Color White
}
elseif ($usersCsv) {
    Write-Log "    Users:             $($usersCsv | Split-Path -Leaf)" -Color White
}
if ($groupsCsv) { Write-Log "    Groups:            $($groupsCsv | Split-Path -Leaf)" -Color White }
if ($drivesCsv) { Write-Log "    Drives:            $($drivesCsv | Split-Path -Leaf)" -Color White }
if ($excelFile) { Write-Log "    Combined Excel:    $($excelFile | Split-Path -Leaf)" -Color Green }
Write-Log ""