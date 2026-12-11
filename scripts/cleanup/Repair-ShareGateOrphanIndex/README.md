# Remove leftover ShareGate indexes from a large SharePoint list (PowerShell)

Script: `Repair-ShareGateOrphanIndex.ps1`

Lists the indexed columns on a SharePoint Online list or library and removes leftover indexes a migration tool could not drop.

## The problem

Migration tools such as ShareGate add temporary column indexes while copying large lists. When the list holds more than 5,000 items, the tool may fail to remove them afterwards:

> Unable to remove the index on the field 'Modified' because the list exceeds the list view threshold

The leftover indexes count toward SharePoint Online's limit of 20 indexed columns per list, and you can't easily tell them apart from indexes your views rely on.

## What it does

1. Shows the list's item count and warns if it is over 5,000.
2. Lists every indexed column (internal name, title, type) and how many of the 20 are used.
3. If you name columns with `-RemoveIndexOn`, shows the planned change.
4. Only with `-Execute`, and only after you type `APPLY`, removes those indexes.

By default it only reports. Nothing changes unless you name the columns, add `-Execute` and type `APPLY`.

## Requirements

- PowerShell 7.2 or later
- [PnP.PowerShell](https://pnp.github.io/powershell/) 2.x or later
- Your own Entra ID app registration for PnP PowerShell (see [one-time setup](../../../docs/setup.md))
- Site Owner (Full Control) on the site

## Usage

Report:

```powershell
.\Repair-ShareGateOrphanIndex.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Projects `
    -ListTitle Documents -ClientId <your-app-client-id>
```

Preview a removal (changes nothing):

```powershell
.\Repair-ShareGateOrphanIndex.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Projects `
    -ListTitle Documents -ClientId <your-app-client-id> -RemoveIndexOn Modified
```

Remove it:

```powershell
.\Repair-ShareGateOrphanIndex.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Projects `
    -ListTitle Documents -ClientId <your-app-client-id> -RemoveIndexOn Modified -Execute
```

| Parameter | Required | What it does |
|---|---|---|
| `-SiteUrl` | Yes | Site that holds the list |
| `-ListTitle` | Yes | List or library title, URL or ID |
| `-ClientId` | Yes | Your PnP app registration's client ID |
| `-RemoveIndexOn` | | Columns (internal name or title) whose index to remove |
| `-Execute` | | Apply the change after you type `APPLY` |

## Sample run (made-up data)

```text
Connecting to https://contoso.sharepoint.com/sites/Projects ...

List        : Documents
Item count  : 48210
            ^ over the 5,000 list view threshold - the server may refuse to remove an index

Indexed columns (4 of 20 max):

InternalName  Title         TypeAsString
------------  -----         ------------
Modified      Modified      DateTime
Editor        Modified By   User
ProjectCode   Project Code  Text
_UIVersion    Version       Integer

PLANNED CHANGES:
  Remove index on: Modified  (Modified)

Type APPLY to remove the index(es) listed above: APPLY
  OK   : index removed on Modified

Done.
```

## Before you remove an index

- Check that no view filters or sorts on that column. On lists over 5,000 items, such a view stops working without the index.
- If SharePoint refuses with the list view threshold error, leave the index in place. It does no harm beyond using one of the 20 slots.

Not affiliated with ShareGate. More migration clean-up help: [TenantCraft](https://tenantcraft.ca).

---
MIT License. Provided as-is, without warranty. By [TenantCraft](https://tenantcraft.ca).
