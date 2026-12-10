# Active Directory User Monitoring

This project contains two PowerShell report generators and a standalone dashboard page for reviewing fictional sample data. The PowerShell scripts query Active Directory and do not modify AD.

## Files

- `AD-User-Monitoring-v1.ps1` retrieves users and generates CSV, TXT, an HTML dashboard, and optional XLSX reports when `ImportExcel` is installed and loads successfully. It opens the generated dashboard at the end.
- `AD-User-Monitoring.ps1` generates TXT and XLSX reports. It requires `ImportExcel`; it does not generate the HTML dashboard or CSV files.
- `AD-Monitoring-Dashboard-Review.html` is a static UI preview with fictional sample records. It does not connect to AD and is safe to open offline for a visual review.

## Requirements and offline use

- A Windows computer with the `ActiveDirectory` PowerShell module installed (usually provided by RSAT). The module must be available before running the script; the scripts do not install or download it.
- A signed-in account that can read the requested AD attributes, and a working connection to a domain controller over the organization’s LAN. Internet access is not required when the computer can reach AD and the required modules are already installed.
- Permission to create files under the configured output folder, which defaults to `C:\AD-User-Monitoring`.
- For `AD-User-Monitoring.ps1`, install `ImportExcel` locally before going offline. It is optional for `AD-User-Monitoring-v1.ps1`; without it, that script skips XLSX output and still creates its other reports.

The scripts do not require administrator rights merely to read AD, but the account must have the needed directory permissions and filesystem write access. Follow your organization’s PowerShell execution-policy requirements; this README does not recommend bypassing them.

## Configure and run

Before running either script, review its configuration near the top. Defaults include:

- `$ExportPath = "C:\AD-User-Monitoring"`
- `$RootOUName = "CPB_Users"`
- `$HeadOfficeName = "Head Office"`
- `$UserGroupsName = "User Groups"`
- `$BranchContainerName = "Branches"`

Run the desired script from PowerShell in the project folder:

```powershell
.\AD-User-Monitoring-v1.ps1
```

Or run the TXT/XLSX-only version:

```powershell
.\AD-User-Monitoring.ps1
```

Each run writes to a timestamped subfolder beneath `C:\AD-User-Monitoring` (or the configured `$ExportPath`).

- The dashboard script creates `All-AD-Users.csv`, `All-AD-Users.txt`, `Location-Summary.csv`, per-location `Users.csv` and `Users.txt`, and `AD-Monitoring-Dashboard.html`. If `ImportExcel` loads, it also creates XLSX reports.
- The TXT/XLSX-only script creates `AD-User-Monitoring.txt`, `AD-User-Monitoring.xlsx`, and per-location `Users.txt` and `Users.xlsx` reports.

The dashboard script opens its generated HTML report after exporting.

## Query scope and OU interpretation

Both scripts use `Get-ADUser -Filter *` without a server or search-base argument. This queries users in the current/default AD domain, not necessarily every domain in a forest. `$RootOUName` helps interpret and classify distinguished names; it does **not** limit which users are queried. Set the names above to match the actual OU names and hierarchy in your environment.

The scripts recognize Head Office, User Groups, and the configured Branches container below the root OU, and retain custom child OU names in report locations. Branch users are grouped by the next OU level; custom OU classification records its first child as the location and the following child as the OU department. `FullOUPath` preserves the parsed OU hierarchy for review. Accounts under a default `CN=Users` container do not have an `OU=` component and may be classified as `Other`.

The dashboard script uses the AD `Department` attribute when present and falls back to the parsed OU department for its `Department` report field; `ADDepartment` and `OUDepartment` are included separately. The TXT/XLSX-only script reports the AD Department value separately from `OUDepartment`.

## Output and data handling

The reports may include names, email addresses, phone numbers, manager information, account status, timestamps, and distinguished names. Treat the output folder as sensitive employee data and apply appropriate access controls.

`LastLogonDate` is the AD module’s replicated last-logon estimate, not an exact real-time logon timestamp. A manager name can be blank if the manager’s account is not part of the users returned by the query. Review exported results against your organization’s directory structure before using them for operational decisions.

## Verification status

The scripts were parsed and their OU classification logic was exercised against synthetic scenarios for Head Office, User Groups, branches, a custom OU, a root-level account, and a legacy OU layout. The static review page’s embedded JSON and sample custom/root-level records were also validated. These checks do not prove connectivity or permissions in a particular environment: a live AD query and report-generation run still need to be tested on a domain-connected computer with the required modules installed.