<#
.SYNOPSIS
    Audits Google Workspace users, exporting a CSV with licenses, 2SV status, and account state.

.DESCRIPTION
    Uses GAMADV-XTD3 (or GAM7) to collect user account data for a Google Workspace domain.
    Combines two bulk GAM queries (user info + license info) and joins them by email.

    Runs standalone (auto-detects current domain) or accepts parameters from an orchestrator.
    Requires GAMADV-XTD3 6.20.00+ or GAM 7.00.00+ (the advanced "license" field on print users is
    not available in standard/legacy GAM).

.PARAMETER FullDomain
    The primary domain to audit (e.g. "company.com"). If not provided, detected from `gam info domain`.

.PARAMETER OutputPath
    Directory to write the CSV to. Defaults to the script's outputs/ folder.

.EXAMPLE
    .\Get-GoogleUsersAudit.ps1
    Auto-detects domain, writes to outputs/.

.EXAMPLE
    .\Get-GoogleUsersAudit.ps1 -FullDomain "company.com" -OutputPath "C:\Audits"

.NOTES
    Author:         Nash Consulting
    Requires:       PowerShell 5.1+, GAMADV-XTD3 6.20.00+ or GAM 7.00.00+
    References:
    - https://github.com/taers232c/GAMADV-XTD3/wiki/Licenses
    - https://github.com/taers232c/GAMADV-XTD3/wiki/Users

.LINK
    https://github.com/nolannash/Google-WorkspaceAudit
#>

[CmdletBinding()]
param(
    [string]$FullDomain,
    [string]$OutputPath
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
    <#
    .SYNOPSIS
        Confirms GAM is GAMADV-XTD3 or GAM7. Exits with warning for standard/legacy GAM.

    .DESCRIPTION
        Parses the first line of `gam version` output to identify the GAM variant.
        GAMADV-XTD3 and GAM7 both support the advanced commands this toolkit requires:
        - print users ... license
        - print teamdriveacls oneitemperrow
        - print groups allfields

        Legacy/standard GAM will fail on these commands.
    #>
    try {
        $versionOutput = & gam version 2>&1
        if ($LASTEXITCODE -ne 0) {
            throw "'gam version' returned exit code $LASTEXITCODE"
        }

        $firstLine = ($versionOutput | Select-Object -First 1).ToString().Trim()

        # First line formats:
        #   "GAMADV-XTD3 6.68.07 - https://github.com/taers232c/GAMADV-XTD3"
        #   "GAM 7.06.00 - https://github.com/GAM-team/GAM"
        #   "GAM 5.35.08 - ..." (Legacy GAM - not supported)
        if ($firstLine -match '^GAMADV-XTD3\s+(\d+\.\d+\.\d+)') {
            Write-Log "  [OK] Detected GAMADV-XTD3 $($Matches[1])" -Color Green
            return $true
        }
        elseif ($firstLine -match '^GAM\s+(\d+)\.(\d+)\.(\d+)') {
            $major = [int]$Matches[1]
            if ($major -ge 7) {
                Write-Log "  [OK] Detected GAM $($Matches[1]).$($Matches[2]).$($Matches[3])" -Color Green
                return $true
            }
            else {
                Write-Log "  [WARN] Detected Legacy GAM $($Matches[1]).$($Matches[2]).$($Matches[3])" -Color Red
                Write-Log "         This toolkit requires GAMADV-XTD3 or GAM 7.x." -Color Red
                Write-Log "         Install GAMADV-XTD3: https://github.com/taers232c/GAMADV-XTD3" -Color Yellow
                return $false
            }
        }
        else {
            Write-Log "  [WARN] Could not identify GAM variant from: $firstLine" -Color Yellow
            Write-Log "         Proceeding, but some commands may fail if this is not GAMADV-XTD3 or GAM 7.x." -Color Yellow
            return $true
        }
    }
    catch {
        Write-Log "  [FAIL] GAM is not accessible: $($_.Exception.Message)" -Color Red
        Write-Log "         Ensure 'gam' is in your PATH and authenticated. Run 'gam info domain' to verify." -Color Yellow
        return $false
    }
}

function Get-GamDomain {
    <#
    .SYNOPSIS
        Returns the primary domain from `gam info domain` output.
    #>
    try {
        $output = & gam info domain 2>&1
        if ($LASTEXITCODE -ne 0) {
            throw "'gam info domain' failed. Run 'gam oauth create' to authenticate."
        }

        $match = $output | Select-String -Pattern "Primary Domain:" | Select-Object -First 1
        if ($match) {
            return ($match.ToString() -split ':', 2)[1].Trim()
        }
        throw "Could not find 'Primary Domain:' in GAM output."
    }
    catch {
        Write-Log "  [FAIL] Could not detect domain: $($_.Exception.Message)" -Color Red
        return $null
    }
}

# --- Initialize ---

# Resolve OutputPath first so we can set up logging
if (-not $OutputPath) {
    $OutputPath = Join-Path $PSScriptRoot "outputs"
}
if (-not (Test-Path $OutputPath)) {
    New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null
}

$Timestamp       = Get-Date -Format 'yyyyMMdd_HHmmss'
$script:LogFile  = Join-Path $OutputPath "Get-GoogleUsersAudit_$Timestamp.log"
Set-Content -Path $script:LogFile -Value "Get-GoogleUsersAudit - $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"

Write-Log ""
Write-Log "Get-GoogleUsersAudit" -Color Green
Write-Log ("=" * 60) -Color Cyan

# --- Validate GAM ---

Write-Log ""
Write-Log "Validating GAM installation..." -Color Cyan
if (-not (Test-GamVersion)) {
    exit 1
}

# --- Resolve Domain ---

if (-not $FullDomain) {
    Write-Log ""
    Write-Log "Detecting domain..." -Color Cyan
    $FullDomain = Get-GamDomain
    if (-not $FullDomain) { exit 1 }
}
$DomainShort = ($FullDomain -split '\.')[0]
Write-Log "  Domain: $FullDomain" -Color White

# --- Fetch Users ---

$UsersTempFile    = Join-Path $env:TEMP "gam_users_$Timestamp.csv"
$LicensesTempFile = Join-Path $env:TEMP "gam_licenses_$Timestamp.csv"
$OutputFile       = Join-Path $OutputPath "${DomainShort}_Users_$Timestamp.csv"

try {
    Write-Log ""
    Write-Log "Step 1: Fetching user accounts..." -Color Cyan

    # Bulk user info: name, email, id, 2SV status, suspended status
    # Ref: https://github.com/taers232c/GAMADV-XTD3/wiki/Users
    & gam print users domain "$FullDomain" name.givenname name.familyname primaryemail id isenrolledin2sv suspended | Out-File -FilePath $UsersTempFile -Encoding UTF8
    if ($LASTEXITCODE -ne 0) {
        throw "Failed to fetch user data. Verify GAM auth and domain access."
    }

    $userData = Import-Csv -Path $UsersTempFile
    Write-Log "  [OK] Retrieved $($userData.Count) users." -Color Green

    # --- Fetch Licenses ---

    Write-Log ""
    Write-Log "Step 2: Fetching license assignments..." -Color Cyan

    # Bulk license fetch - single API call (much faster than per-user)
    # Ref: https://github.com/taers232c/GAMADV-XTD3/wiki/Licenses
    & gam print users domain "$FullDomain" license | Out-File -FilePath $LicensesTempFile -Encoding UTF8
    if ($LASTEXITCODE -ne 0) {
        Write-Log "  [WARN] License fetch failed. Proceeding without license data." -Color Yellow
        "primaryEmail,licenses.sku" | Out-File -FilePath $LicensesTempFile -Encoding UTF8
    }

    # Build lookup: email -> license SKU
    # GAM may use different column names depending on version; check common variants
    $licenseMap = @{}
    $licenseRows = Import-Csv -Path $LicensesTempFile -ErrorAction SilentlyContinue
    $licenseFields = @('licenses.sku', 'licensesku', 'License', 'license', 'licenses')

    foreach ($row in $licenseRows) {
        if (-not $row.primaryEmail) { continue }
        $email = $row.primaryEmail.Trim().ToLower()

        foreach ($field in $licenseFields) {
            if ($row.PSObject.Properties[$field] -and -not [string]::IsNullOrWhiteSpace($row.$field)) {
                $licenseMap[$email] = $row.$field.Trim()
                break
            }
        }
    }

    Write-Log "  [OK] Built license map with $($licenseMap.Count) entries." -Color Green

    # --- Process Users ---

    Write-Log ""
    Write-Log "Step 3: Building user records..." -Color Cyan

    $processedUsers = foreach ($user in $userData) {
        $given  = $user.'name.givenName'
        $family = $user.'name.familyName'
        $email  = $user.primaryEmail.Trim()

        $fullName = ($given, $family | Where-Object { $_ }) -join ' '
        if ([string]::IsNullOrWhiteSpace($fullName)) { $fullName = $email }

        [PSCustomObject]@{
            'Full Name'        = $fullName
            'User ID'          = $user.id
            'Email Address'    = $email
            '2SV Status'       = if ($user.isEnrolledIn2Sv -match '^(true|TRUE)$') { 'Enabled' } else { 'Disabled' }
            'Assigned License' = if ($licenseMap.ContainsKey($email.ToLower())) { $licenseMap[$email.ToLower()] } else { 'No License Assigned' }
            'Status'           = if ($user.suspended -match '^(true|TRUE)$') { 'Suspended' } else { 'Active' }
        }
    }

    # --- Export ---

    Write-Log ""
    Write-Log "Step 4: Exporting CSV..." -Color Cyan
    $processedUsers | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8
    Write-Log "  [OK] $($processedUsers.Count) users written to: $OutputFile" -Color Green

    # --- Stats ---

    $licensed  = @($processedUsers | Where-Object { $_.'Assigned License' -ne 'No License Assigned' }).Count
    $enrolled  = @($processedUsers | Where-Object { $_.'2SV Status' -eq 'Enabled' }).Count
    $suspended = @($processedUsers | Where-Object { $_.'Status' -eq 'Suspended' }).Count

    Write-Log ""
    Write-Log ("=" * 60) -Color Cyan
    Write-Log "  Users: $($processedUsers.Count) | Licensed: $licensed | 2SV Enabled: $enrolled | Suspended: $suspended"
    Write-Log ""

    # Return the output file path so orchestrator can use it
    Write-Output $OutputFile
}
catch {
    Write-Log ""
    Write-Log "[FAIL] $($_.Exception.Message)" -Color Red
    exit 1
}
finally {
    # Cleanup temp files
    @($UsersTempFile, $LicensesTempFile) | ForEach-Object {
        if (Test-Path $_) { Remove-Item $_ -Force -ErrorAction SilentlyContinue }
    }
}