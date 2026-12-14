# Convert a classic SharePoint calendar to a modern list (PowerShell)

Script: `Convert-CalendarToModernList.ps1`

Turns a classic SharePoint Online calendar (an Events list) into a modern custom list with modern calendar views.

Classic calendars never get the modern list experience, and migration tools copy them across as classic calendars. This script builds a new modern list beside the old calendar, so you can switch users over and retire the old one later.

## What it does

1. Creates a custom list named `<calendar title> - Modern`.
2. Recreates the columns, keeping the same internal names.
3. Recreates every public view. Calendar views become modern calendar views and keep their own filters.
4. Copies the form layout: column order, hidden and required settings, and the header/body/footer JSON.
5. Copies events in a date window (default: the last 12 months), with attachments and the original Created, Modified, Created By and Modified By values.

The script only reads the old calendar. It never edits or deletes anything in it.

The script is safe to run again. It skips the list, columns, views and items it already created; a hidden `SourceItemID` column tracks copied items.

## Limits

- Recurring series are not copied. Custom lists have no recurrence, so the script prints each series for you to re-create by hand.
- Managed metadata and a few calendar-only column types (Recurrence, Free/Busy, Facilities) are skipped and listed.

## Requirements

- PowerShell 7.4 or later for PnP.PowerShell 3.x (7.2 is enough for 2.x)
- [PnP.PowerShell](https://pnp.github.io/powershell/) 2.x or later (tested on 3.4.1): `Install-Module PnP.PowerShell -Scope CurrentUser`
- Your own Entra ID app registration for PnP PowerShell (see [one-time setup](../../../docs/setup.md))
- Site Owner on the site. Keeping Created By and Modified By needs Site Collection Admin.

## Usage

Preview first. `-WhatIf` lists the columns and views it would create and changes nothing:

```powershell
.\Convert-CalendarToModernList.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Operations `
    -SourceList "Team Calendar" -ClientId <your-app-client-id> -WhatIf
```

Then run it:

```powershell
.\Convert-CalendarToModernList.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Operations `
    -SourceList "Team Calendar" -ClientId <your-app-client-id> -FromDate 2025-01-01
```

| Parameter | Required | Default | What it does |
|---|---|---|---|
| `-SiteUrl` | Yes | | Site that holds the calendar |
| `-SourceList` | Yes | | Calendar title, URL or ID |
| `-ClientId` | Yes | | Your PnP app registration's client ID |
| `-NewListTitle` | | `<title> - Modern` | Title of the new list |
| `-FromDate` / `-ToDate` | | last 12 months | Date window of events to copy |
| `-SkipItems` | | off | Build list, views and form only |
| `-SkipAttachments` | | off | Copy items without attachments |
| `-TimeZoneId` | | the site's own | Override the time zone used to keep all-day events on the right day |
| `-DeviceLogin` | | off | Sign in with a code at login.microsoft.com/device, for remote machines |
| `-WhatIf` | | off | Show what would happen, change nothing |

## Sample run (made-up data)

```text
=== 1. Source list ===
Source : Team Calendar  (template 106, 412 items)

=== 2. Create custom list ===
Created: Team Calendar - Modern  (Lists/TeamCalendarModern)

=== 3. Columns ===
Added  : Location [Text]
Added  : Start Time [DateTime]
Added  : End Time [DateTime]
Added  : All Day Event [AllDayEvent]
Added  : Category [Choice]
Added  : Organizer [User]
Skip   : Recurrence [Recurrence] - type not supported in a custom list

=== 4. Views ===
Added  : Calendar  (modern calendar)
Added  : Training Calendar  (modern calendar)
Added  : All Events
Added  : Current Events
Default: Calendar

=== 5. Form (column order, hidden fields, form JSON) ===
Column order + hidden/required settings copied
No form JSON on the source form

=== 6. Items  (2025-01-01 to 2026-12-11) ===
Copied : #301  Quarterly planning
Copied : #302  Fire drill
...
Copied: 187   Already there: 0   Failed: 0

Recurring series NOT copied (custom lists have no recurrence) - re-create by hand:
 ID Title              Start
 -- -----              -----
 97 Weekly stand-up    2025-01-06 9:00:00 AM

=== Summary ===
New list: https://contoso.sharepoint.com/sites/Operations/Lists/TeamCalendarModern
No warnings.
```

## Tips

- Run it on a test copy of the site first.
- Point users at the new list, then set the old calendar to read-only before you delete it.
- Recurring series and cutover-night delta syncs are harder. [TenantCraft](https://tenantcraft.ca) handles those as a paid service.

---
MIT License. Provided as-is, without warranty. By [TenantCraft](https://tenantcraft.ca).
