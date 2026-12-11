# SharePoint library permissions and sharing links report (PowerShell)

Script: `Get-LibraryPermissionReport.ps1`

Shows who can actually open a SharePoint Online document library: at site, library and folder level, through which groups, and through how many sharing links. Read-only.

Microsoft 365 Copilot shows people anything they already have access to. Run this before you turn Copilot on, or after a migration, to find oversharing in the libraries that matter most (HR, finance, legal).

## What it reports

1. The library's item count, and whether the library has its own permissions or inherits from the site.
2. Who has access at site and library level, what kind of account each is (user, SharePoint group, security group), and their permission level.
3. The members of every SharePoint group that grants access.
4. Which top-level folders have their own permissions, and who has access to each.
5. How many sharing links exist, by type. Anonymous links (anyone with the link, no sign-in) are shown in red.
6. With `-ScanItems`, every file and folder that has its own permissions.

It uses one REST call per securable, so it stays fast on large sites.

## Output

CSV files in the output folder, named `LibraryPermissions-<library>-<timestamp>-*.csv`:

| File | What's in it |
|---|---|
| `RoleAssignments` | Scope (site, library, folder), principal, type, permission level |
| `GroupMembers` | Members of each SharePoint group that grants access |
| `Folders` | Top-level folders and whether each has unique permissions |
| `SharingLinks` | Each sharing link found, with its type |
| `SharingLinkMembers` | Who each specific-people link was given to (`-ExpandSharingLinks`) |
| `UniqueItems` | Files and folders with unique permissions (`-ScanItems`) |

## Requirements

- PowerShell 7.2 or later
- [PnP.PowerShell](https://pnp.github.io/powershell/) 2.x or later
- Your own Entra ID app registration for PnP PowerShell (see [one-time setup](../../../docs/setup.md))
- Site Owner (Full Control) on the site

## Usage

```powershell
.\Get-LibraryPermissionReport.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Finance `
    -Library Documents -ClientId <your-app-client-id>
```

Full scan, every file plus who each sharing link went to:

```powershell
.\Get-LibraryPermissionReport.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Finance `
    -Library Documents -ClientId <your-app-client-id> -ScanItems -ExpandSharingLinks -OutputFolder C:\Reports
```

| Parameter | Required | What it does |
|---|---|---|
| `-SiteUrl` | Yes | Site that holds the library |
| `-Library` | Yes | Library title, URL or ID |
| `-ClientId` | Yes | Your PnP app registration's client ID |
| `-ScanItems` | | Check every item for unique permissions. One request per item, so allow about 10 minutes per 5,000 items |
| `-ExpandSharingLinks` | | List who each specific-people link was given to |
| `-OutputFolder` | | Where the CSVs go. Default: current folder |

## Sample run (made-up data)

```text
Connected to https://contoso.sharepoint.com/sites/Finance

=== 1. LIBRARY SETTINGS ===
Title                : Documents
ItemCount            : 8412
HasUniquePermissions : True
RootFolderUrl        : /sites/Finance/Shared Documents

=== 2. ROLE ASSIGNMENTS ===
--- SITE level ---
Principal               PrincipalType   Roles
---------               -------------   -----
Finance Owners          SharePointGroup Full Control
Finance Members         SharePointGroup Edit
Everyone except externals SecurityGroup Read

--- LIBRARY level ---
(library has its own permissions: this list is what counts)
Principal               PrincipalType   Roles
---------               -------------   -----
Finance Owners          SharePointGroup Full Control
Finance Members         SharePointGroup Edit
Avery Example           User            Contribute

=== 3. SHAREPOINT GROUP MEMBERS ===
Group            Member          Type
-----            ------          ----
Finance Owners   Jordan Sample   User
Finance Members  Riley Placeholder User
Finance Members  Accounts Team   SecurityGroup

=== 4. TOP-LEVEL FOLDERS ===
  Budgets                                       UniquePerms: False
  Payroll                                       UniquePerms: True
Principal       PrincipalType   Roles
---------       -------------   -----
Finance Owners  SharePointGroup Full Control
Payroll Team    SecurityGroup   Edit

=== 6. SHARING LINKS ===
  OrganizationView       4
  Flexible               2
  AnonymousView          1
  'Anonymous' = anyone with the link, no sign-in needed. Review these first.

Exported to C:\Reports (C:\Reports\LibraryPermissions-Documents-20261211-093000-*.csv)
```

In this example, "Everyone except externals" has Read at site level but the library has its own permissions, so that group doesn't reach the library. The anyone link is the item to fix first.

[TenantCraft](https://tenantcraft.ca) runs this across every site as a pre-Copilot check.

---
MIT License. Provided as-is, without warranty. By [TenantCraft](https://tenantcraft.ca).
