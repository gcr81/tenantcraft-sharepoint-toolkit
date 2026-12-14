# Changelog

## 2026-12-13

- Compare-SharePointLists: new `-SourceOnline` mode compares two SharePoint Online sites (tenant-to-tenant or site moves), and `-ListMap` pairs lists that were renamed in the move.
- Compare-SharePointLists: new `-DeviceLogin` switch, and the script reuses an open PnP connection to the same site and leaves it open.
- Compare-SharePointLists: the overview table stays aligned for long list names, and PowerShell 7 no longer prints an obsolete-parameter warning for each CSV.
- Compare-SharePointLists: items that share a match key are now counted, so one that was not copied shows as missing instead of being hidden; a change in case counts as a difference; a failed SharePoint Online sign-in stops the script instead of falling back to another connection; `-ListTitle` matches old or new titles.
- Compare-SharePointLists: tested on SharePoint Online with PnP.PowerShell 3.4.1 and PowerShell 7.7, against lists and libraries seeded with known differences.
- Convert-CalendarToModernList: all-day events now use the site's own time zone, read from SharePoint. Before, the script used the time zone of the computer running it, so an all-day event could land on the wrong day when the two differed. `-TimeZoneId` is now an optional override.
- Convert-CalendarToModernList: new `-DeviceLogin` switch for remote machines, and the script reuses an open PnP connection to the same site instead of signing in again.
- Convert-CalendarToModernList: all-day events stay on the right day on the dates the clocks change, keep their 23:59 end time, and a bad `-TimeZoneId` now stops the script before anything is created.
- Convert-CalendarToModernList: tested end to end on SharePoint Online with PnP.PowerShell 3.4.1 and PowerShell 7.7.
- Setup guide: removed `-Interactive` from `Register-PnPEntraIDAppForInteractiveLogin`; PnP.PowerShell 3.x no longer has that switch.

## 2026-12-10

First four scripts:

- `Convert-CalendarToModernList` (calendars)
- `Compare-SharePointLists` (migration checks)
- `Get-LibraryPermissionReport` (permissions)
- `Repair-ShareGateOrphanIndex` (clean-up)
