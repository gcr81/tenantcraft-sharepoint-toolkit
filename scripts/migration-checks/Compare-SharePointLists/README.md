# Compare SharePoint lists after a migration, on-premises vs SharePoint Online (PowerShell)

Script: `Compare-SharePointLists.ps1`

Proves a migration lost nothing. Compares every list and library on an on-premises SharePoint site with its SharePoint Online copy, down to the item and column. Read-only on both sites.

ShareGate and SPMT tell you what they copied. This script reads both sites afterwards and lists what's on the old site but missing from the new one, and what changed in between.

## What it checks

1. Every list and library exists on both sites, with item counts.
2. Columns on the old list that are missing on the new one.
3. Items missing on the new site, and items that only exist on the new site.
   - Lists are matched on Created (to the second) plus Title.
   - Libraries are matched on folder path plus file name.
4. Matched items whose values differ, column by column: text, multi-line text, number, choice, yes/no, date, lookup, person and link columns.
5. Library files whose size differs.

The old site is read through the classic `Lists.asmx` web service, so nothing needs to be installed on the old farm. Works with SharePoint 2010, 2013, 2016, 2019 and Subscription Edition.

## Output

A folder (default `.\ListCompare-<date>-<time>`) holding:

| File | What's in it |
|---|---|
| `Summary.txt` | Per-list results and an overview table (MATCH, differences, GAPS, MISSING ON NEW) |
| `<list>-MissingOnNew.csv` | Items on the old site with no match on the new one |
| `<list>-OnlyOnNew.csv` | Items only on the new site |
| `<list>-ValueDifferences.csv` | One row per item and column that differs, old value and new value |

## Requirements

- PowerShell 7.2 or later
- [PnP.PowerShell](https://pnp.github.io/powershell/) 2.x or later
- Your own Entra ID app registration for PnP PowerShell (see [one-time setup](../../../docs/setup.md))
- Read access on both sites. The old site uses your Windows account; you are prompted for it.

## Usage

```powershell
.\Compare-SharePointLists.ps1 -SourceWebUrl https://sharepoint.contoso.local/sites/Projects `
    -TargetSiteUrl https://contoso.sharepoint.com/sites/Projects -ClientId <your-app-client-id>
```

Only some lists:

```powershell
.\Compare-SharePointLists.ps1 -SourceWebUrl https://sharepoint.contoso.local/sites/Projects `
    -TargetSiteUrl https://contoso.sharepoint.com/sites/Projects -ClientId <your-app-client-id> `
    -ListTitle "Project Tracker","Documents"
```

Several sites, one report each:

```powershell
$pairs = @(
    @{ Old = 'https://sharepoint.contoso.local/sites/Projects'; New = 'https://contoso.sharepoint.com/sites/Projects' }
    @{ Old = 'https://sharepoint.contoso.local/sites/HR';       New = 'https://contoso.sharepoint.com/sites/HR' }
)
$cred = Get-Credential
foreach ($p in $pairs) {
    .\Compare-SharePointLists.ps1 -SourceWebUrl $p.Old -TargetSiteUrl $p.New -ClientId <your-app-client-id> `
        -SourceCredential $cred -OutputFolder ".\Compare-$(Split-Path $p.New -Leaf)"
}
```

| Parameter | Required | What it does |
|---|---|---|
| `-SourceWebUrl` | Yes | Old on-premises site |
| `-TargetSiteUrl` | Yes | New SharePoint Online site |
| `-ClientId` | Yes | Your PnP app registration's client ID |
| `-SourceCredential` | | Account for the old site; prompted if left out |
| `-ListTitle` | | Only compare these lists |
| `-OutputFolder` | | Report folder |
| `-AllowHttp` | | Allow an `http://` old site. Off by default because your password would cross the network unencrypted |

## Sample run (made-up data)

```text
Old-site login OK
OLD: https://sharepoint.contoso.local/sites/Projects
NEW: https://contoso.sharepoint.com/sites/Projects

----- Project Tracker -----
  type: list   items old=1204  new=1203   matched=1203
  on old, missing on new: 1
     2023-03-14 15:02:11|kick-off: warehouse refit
  only on new: 0
  matched items with different values: 3
     Status                         2 difference(s)
     Budget                         1 difference(s)

----- Documents -----
  columns on old, missing on new: Review Date (ReviewDate)
  type: library   items old=5310  new=5310   matched=5310
  on old, missing on new: 0
  only on new: 0
  matched items with different values: 0

----- Old Announcements -----
  MISSING ON THE NEW SITE (58 items on old)

##### OVERVIEW #####
  Project Tracker                        GAPS            old=1204   new=1203   missing=1     extra=0     different=3
  Documents                              GAPS            old=5310   new=5310   missing=0     extra=0     different=0
  Old Announcements                      MISSING ON NEW  old=       new=       missing=      extra=      different=

Done. Report: C:\Work\ListCompare-20261211-0930
```

## Good to know

- Items moved between folders in a library show as one missing and one extra.
- If two list items share the same Created time and Title, the summary counts them as duplicates; they may show as missing or extra.
- Lookups that are blank on the old site but filled on the new one are counted, not flagged. This happens when the linked item was deleted on the old site.

For a signed-off migration report covering a whole farm, see [TenantCraft](https://tenantcraft.ca).

---
MIT License. Provided as-is, without warranty. By [TenantCraft](https://tenantcraft.ca).
