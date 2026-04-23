# Google-WorkspaceAudit

PowerShell toolkit for auditing a Google Workspace domain via [GAMADV-XTD3](https://github.com/taers232c/GAMADV-XTD3) or [GAM7](https://github.com/GAM-team/GAM). Produces comprehensive CSV and Excel reports of users, groups, and shared drives with their memberships.

Each audit script runs independently (auto-detecting the current GAM domain) or can be orchestrated together into a single combined report.

## Project Structure

```
Google-WorkspaceAudit/
├── README.md
├── LICENSE
├── .gitignore
├── outputs/                              # CSV/XLSX/log files (auto-created, git-ignored)
├── Invoke-GoogleWorkspaceAudit.ps1       # Orchestrator - runs all 3 audits + merges
├── Get-GoogleUsersAudit.ps1              # Users with licenses, 2SV, status
├── Get-GoogleGroupsAudit.ps1             # Groups with memberships (parallel)
└── Get-GoogleDrivesAudit.ps1             # Shared drives with ACLs (parallel, optional group expansion)
```

## Requirements

1. **PowerShell 5.1 or later** (Windows PowerShell or PowerShell Core)
2. **GAMADV-XTD3 6.20.00+** or **GAM 7.00.00+** — the toolkit validates this at startup and refuses to run on Legacy GAM.
   - Download: [GAMADV-XTD3 releases](https://github.com/taers232c/GAMADV-XTD3/releases) or [GAM7 releases](https://github.com/GAM-team/GAM/releases)
   - Must be authenticated: `gam info domain` should succeed
3. **ImportExcel** module — optional but recommended for combined Excel output:
   ```powershell
   Install-Module ImportExcel -Scope CurrentUser
   ```

## Quick Start

```powershell
# Run the full audit (groups -> drives -> users -> enhanced merge -> Excel)
.\Invoke-GoogleWorkspaceAudit.ps1
```

The orchestrator will:
1. Validate GAM installation and version
2. Confirm the active GAM domain
3. Run each audit in sequence
4. Merge group and drive memberships into the users CSV
5. Build a combined Excel workbook (if ImportExcel is installed)

## Individual Script Usage

Each script runs standalone. No parameters needed — they auto-detect the current GAM domain.

```powershell
# Users only
.\Get-GoogleUsersAudit.ps1

# Groups with custom thread count
.\Get-GoogleGroupsAudit.ps1 -MaxThreads 12

# Drives with full group member expansion (slower, more complete)
.\Get-GoogleDrivesAudit.ps1 -ExpandGroups

# Explicit domain and output directory
.\Get-GoogleUsersAudit.ps1 -FullDomain "company.com" -OutputPath "C:\Audits"
```

## What Each Script Collects

### Get-GoogleUsersAudit.ps1
Bulk-fetches user directory + licenses, produces one row per user with:
- Full Name, User ID, Email
- 2-Step Verification status
- Assigned License SKU
- Account status (Active/Suspended)

Uses two bulk GAM calls (`gam print users ... name/email/2sv/suspended` and `gam print users ... license`), then joins by email. This is significantly faster than per-user license lookups.

### Get-GoogleGroupsAudit.ps1
Fetches all groups with every available attribute, then parallel-queries members for each group:
- All standard group fields (email, name, description, settings)
- `ActualMemberCount` — real-time member count
- `MemberCountStatus` — Success / No Members / Access Denied / Error
- `MembershipDetails` — concatenated "Name <email> (ROLE, TYPE)" entries

### Get-GoogleDrivesAudit.ps1
Fetches all shared drives then parallel-queries ACLs:
- All standard drive fields
- `ActualMemberCount` — total ACL entries (or expanded member count)
- `MembershipDetails` — concatenated ACL entries with role and type

With `-ExpandGroups`, group-type ACL entries are recursively expanded to show individual users who have effective access via group membership.

### Invoke-GoogleWorkspaceAudit.ps1
Orchestrates the above and adds a **merge step** that enhances the users CSV with two new columns:
- `Group Memberships` — which groups each user belongs to
- `Drive Access` — which shared drives each user can access (via direct ACL)

The enhanced users CSV plus the groups and drives CSVs are combined into a single Excel workbook with three sheets (if ImportExcel is available).

## Performance Notes

- All parallel work uses **PowerShell runspace pools**, not `Start-Job`. Runspaces share the host process (no Python-like process spinup per job), making them 5–10x faster for small, I/O-bound tasks like GAM API calls.
- Default `-MaxThreads 8` is a reasonable balance. For large domains (5000+ users/groups), 12–15 works well. Go higher at your own risk — Google's API rate limits kick in fast.
- Temp files are written to `$env:TEMP` and cleaned up on completion (even on errors).

## Output Files

All output is written to the `outputs/` folder (or the path given via `-OutputPath`).

| File | Description |
|------|-------------|
| `{domain}_Users_{timestamp}.csv` | Basic user audit |
| `{domain}_Users_Enhanced_{timestamp}.csv` | Users with group/drive memberships (from orchestrator) |
| `{domain}_Groups_{timestamp}.csv` | Groups with membership details |
| `{domain}_Drives_{timestamp}.csv` | Shared drives with ACL details |
| `{domain}_WorkspaceAudit_{timestamp}.xlsx` | Combined workbook (orchestrator only, if ImportExcel installed) |
| `*.log` | Per-script execution logs |

The `outputs/` folder is git-ignored — audit data contains sensitive organizational information.

## Troubleshooting

### "GAM is not accessible" / "Could not identify GAM variant"
Ensure `gam` is in your PATH and authenticated. Verify with:
```powershell
gam version
gam info domain
```

### "Detected Legacy GAM"
The advanced commands (`print users ... license`, `print teamdriveacls oneitemperrow`, `print groups allfields`) are only available in GAMADV-XTD3 and GAM7. Upgrade per the [GAM7 installation guide](https://github.com/GAM-team/GAM/wiki/How-to-Upgrade-GAMADV-XTD3-to-GAM7).

### License column is empty or "No License Assigned"
- The admin account running GAM must have license management permissions
- Verify with: `gam print users domain yourdomain.com license`
- Some license SKUs may not appear if your GAM version is older than the SKU's release

### Excel workbook missing
The orchestrator skips Excel generation if ImportExcel isn't installed:
```powershell
Install-Module ImportExcel -Scope CurrentUser
```
Individual CSVs are always produced regardless.

### Scripts timing out / hitting rate limits
Reduce `-MaxThreads` to 4 or lower.

## References

- [GAMADV-XTD3 Wiki](https://github.com/taers232c/GAMADV-XTD3/wiki)
- [GAM7 Wiki](https://github.com/GAM-team/GAM/wiki)
- [GAMADV-XTD3 Shared Drives commands](https://github.com/taers232c/GAMADV-XTD3/wiki/Shared-Drives)
- [GAMADV-XTD3 Licenses commands](https://github.com/taers232c/GAMADV-XTD3/wiki/Licenses)
- [GAMADV-XTD3 Groups commands](https://github.com/taers232c/GAMADV-XTD3/wiki/Groups)

## License

[MIT](LICENSE)

## Author

**Nash Consulting** — IT/MSP services, systems administration, security, and automation.