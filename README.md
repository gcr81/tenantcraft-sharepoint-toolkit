# SharePoint migration and clean-up scripts (PowerShell)

Free PowerShell scripts for SharePoint Online and SharePoint migrations. I wrote the originals while moving a public-sector organization from on-premises SharePoint to SharePoint Online, then rewrote them so anyone can run them.

Every script signs in as you (delegated, interactive sign-in with PnP PowerShell). No passwords, certificates or tenant details are stored in the code.

## Scripts by task

### Calendars

| Script | What it does | Changes your site? |
|---|---|---|
| [Convert-CalendarToModernList](scripts/calendars/Convert-CalendarToModernList/) | Converts a classic SharePoint calendar (Events list) to a modern list with modern calendar views. Keeps items, attachments and the original authors | Creates a new list. The old calendar is only read. `-WhatIf` previews |

### Migration checks

| Script | What it does | Changes your site? |
|---|---|---|
| [Compare-SharePointLists](scripts/migration-checks/Compare-SharePointLists/) | Compares every list and library on the old site (on-premises or SharePoint Online) with its SharePoint Online copy: missing items, missing columns, changed values, file sizes | No |

### Permissions

| Script | What it does | Changes your site? |
|---|---|---|
| [Get-LibraryPermissionReport](scripts/permissions/Get-LibraryPermissionReport/) | Lists who can open a document library, through which groups and sharing links. Flags "anyone with the link" links. Useful before a Microsoft 365 Copilot rollout | No |

### Clean-up

| Script | What it does | Changes your site? |
|---|---|---|
| [Repair-ShareGateOrphanIndex](scripts/cleanup/Repair-ShareGateOrphanIndex/) | Lists indexed columns and removes leftover indexes a migration tool could not drop on a list over 5,000 items | Only with `-Execute` and a typed confirmation |

More scripts are added over time. See the [changelog](CHANGELOG.md).

## Before you run anything

1. Do the [one-time setup](docs/setup.md): install PnP PowerShell and register your own sign-in app (about 10 minutes).
2. Read the script's README. Each one has a sample run on made-up data.
3. Try it on a test site first.

## How the scripts are written

- One folder per script, grouped by task. Each folder holds the script and a README.
- Every script starts with a help block, so `Get-Help .\<script>.ps1 -Full` works.
- The code is split into numbered steps that match the README, with comments that explain the reasoning behind each step.
- Scripts that change things preview first, with `-WhatIf` or report-only by default.

Want to add one? Start from the [script template](templates/New-Script/).

## Paid help

I use these scripts in [TenantCraft](https://tenantcraft.ca) migration checks, permission reviews and calendar conversions. If you'd rather have someone do it for you, with a written report, that's the paid version.

## License

[MIT](LICENSE). Provided as is, without warranty.
