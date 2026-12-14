# Compare SharePoint lists after a migration (PowerShell)

Script: `Compare-SharePointLists.ps1`

Checks that a migration lost nothing. Compares every list and library on the old site with its SharePoint Online copy, down to the item and column. The old site can be on-premises (2010 to Subscription Edition) or another SharePoint Online site. Read-only on both sites.

ShareGate and SPMT tell you what they copied. This script reads both sites afterwards and lists what's on the old site but missing from the new one, and what changed in between.

## What it checks

1. Every list and library exists on both sites, with item counts.
2. Columns on the old list that are missing on the new one.
3. Items missing on the new site, and items that only exist on the new site.
   - Lists are matched on Created (to the second) plus Title.
   - Libraries are matched on folder path plus file name.
4. Matched items whose values differ, column by column: text, multi-line text, number, choice, yes/no, date, lookup, person and link columns. A change in case counts as a difference.
5. Library files whose size differs.

An on-premises old site is read through the classic `Lists.asmx` web service, so nothing needs to be installed on the old farm. Works with SharePoint 2010, 2013, 2016, 2019 and Subscription Edition.

With `-SourceOnline`, the old site is a SharePoint Online site, read with PnP PowerShell: use it after a tenant-to-tenant move or a site move. For two tenants, your app registration must be multi-tenant and allowed on both. If lists were renamed on the way, pair them with `-ListMap` (this works with an on-premises old site too).

## Output

A folder (default `.\ListCompare-<date>-<time>`) holding:

| File | What's in it |
|---|---|
| `Summary.txt` | Per-list results and an overview table (MATCH, differences, GAPS, MISSING ON NEW) |
| `<list>-MissingOnNew.csv` | Items on the old site with no match on the new one |
| `<list>-OnlyOnNew.csv` | Items only on the new site |
| `<list>-ValueDifferences.csv` | One row per item and column that differs, old value and new value |

## Requirements

- [PnP.PowerShell](https://pnp.github.io/powershell/) 2.x on PowerShell 7.2 or later, or PnP.PowerShell 3.x on PowerShell 7.4 or later
- Your own Entra ID app registration for PnP PowerShell (see [one-time setup](../../../docs/setup.md))
- Read access on both sites. An on-premises old site uses your Windows account; you are prompted for it.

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

Old site on SharePoint Online, with a list that was renamed in the move:

```powershell
.\Compare-SharePointLists.ps1 -SourceOnline -SourceWebUrl https://contoso.sharepoint.com/sites/OldProjects `
    -TargetSiteUrl https://contoso.sharepoint.com/sites/Projects -ClientId <your-app-client-id> `
    -ListMap @{ 'Project Tracker' = 'Projects' }
```

On a server or over a remote session, add `-DeviceLogin` to sign in with a code instead of a browser pop-up. If you are already connected to a site with `Connect-PnPOnline`, the script reuses that connection and does not close it.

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
| `-SourceWebUrl` | Yes | Old site (on-premises, or SharePoint Online with `-SourceOnline`) |
| `-TargetSiteUrl` | Yes | New SharePoint Online site |
| `-ClientId` | Yes | Your PnP app registration's client ID |
| `-SourceCredential` | | On-premises: account for the old site; prompted if left out |
| `-AllowHttp` | | On-premises: allow an `http://` old site. Off by default because your password would cross the network unencrypted |
| `-SourceOnline` | | The old site is on SharePoint Online too |
| `-ListTitle` | | Only compare these lists (old or new title) |
| `-ListMap` | | Renamed lists, as `@{ 'old title' = 'new title' }` |
| `-OutputFolder` | | Report folder |
| `-DeviceLogin` | | Sign in to SharePoint Online with a device code |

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
- If two list items share the same Created time and Title, they are paired in ID order and the summary counts them. If one of them was not copied, it shows as missing.
- Lookups that are blank on the old site but filled on the new one are counted in the summary but left out of the CSV. This happens when the linked item was deleted on the old site.
- Managed metadata, calculated and other read-only columns are not compared, and a missing column of those types is not reported.
- A list you cannot read on the old site is not listed by SharePoint, so it shows as "only on the NEW site". An error while reading one list shows as FAILED, and the others still run.

## Tested

SharePoint Online, PnP.PowerShell 3.4.1, PowerShell 7.7.1, with `-SourceOnline` and `-ListMap` on a test site. Two lists and two libraries were seeded with known differences, and the report caught each one and nothing else: a missing column, a missing item, one of two items sharing a match key not copied, an item only on the new list, one changed number, a change in case only, and one file with a different size. Each list compared with itself gives MATCH. The `-DeviceLogin` sign-in gave the same report. The on-premises (`Lists.asmx`) reading was not re-tested in this round, because no on-premises farm was available.

For a signed-off migration report covering a whole farm, see [TenantCraft](https://tenantcraft.ca).

---
MIT License. Provided as-is, without warranty. By [TenantCraft](https://tenantcraft.ca).
