# TenantCraft SharePoint Toolkit

PowerShell scripts for SharePoint migrations and clean-up. I wrote the originals while moving a public-sector organization from on-premises SharePoint to SharePoint Online, then rewrote them so anyone can run them.

Every script uses your own sign-in (delegated, interactive). No secrets, certificates or tenant details live in the code.

## Scripts

| Script | What it does | Changes anything? |
|---|---|---|
| [Convert-CalendarToModernList](scripts/Convert-CalendarToModernList/) | Turns a classic calendar into a modern list with modern calendar views, keeping items, attachments and authors | Creates a new list. Old calendar untouched. Supports `-WhatIf` |
| [Compare-SharePointLists](scripts/Compare-SharePointLists/) | Compares every list and library on an on-premises site with its SharePoint Online copy: missing items, missing columns, changed values | No, read-only |
| [Get-LibraryPermissionReport](scripts/Get-LibraryPermissionReport/) | Shows who can open a library, through which groups and sharing links. Flags anyone links | No, read-only |
| [Repair-ShareGateOrphanIndex](scripts/Repair-ShareGateOrphanIndex/) | Lists indexed columns and removes leftover migration indexes | Only with `-Execute` and typed confirmation |

## One-time setup

1. Install PowerShell 7.2 or later.
2. Install PnP PowerShell:

   ```powershell
   Install-Module PnP.PowerShell -Scope CurrentUser
   ```

3. Register an Entra ID app for interactive sign-in (needs a Global Administrator or Application Administrator once). Since September 2024, PnP PowerShell needs your own app registration:

   ```powershell
   Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP PowerShell" -Tenant contoso.onmicrosoft.com -Interactive
   ```

4. Copy the **Client ID** it prints. Pass it to every script as `-ClientId`.

Each script signs in as you, so it can only see and change what your account can.

## Safety

- Test on a non-production site first.
- Read-only scripts say so in their header. Scripts that change things support a preview (`-WhatIf`, or report-only by default).
- Reports can contain names and permissions from your tenant. `.gitignore` keeps CSV output out of the repo; keep it out of email and tickets too.

## Hiring help

I use these scripts in [TenantCraft](https://tenantcraft.ca) migration checks, permission reviews and calendar conversions. If you'd rather have it done for you, with a written report, that's the paid version.

## License

[MIT](LICENSE). Provided as-is, without warranty.
