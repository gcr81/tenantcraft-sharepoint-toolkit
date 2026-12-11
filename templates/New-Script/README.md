# Title as people would search it (PowerShell)

Script: `New-Script.ps1` · Folder: `scripts/<task>/New-Script/`

One or two sentences: the problem, in the words someone would type into Google.

## What it does

1. Step one, matching "Step 1" in the script.
2. Step two.

Say plainly whether it is read-only.

## Requirements

- PowerShell 7.2 or later and PnP.PowerShell 2.x. See [one-time setup](../../docs/setup.md).
- The minimum role needed.

## Usage

```powershell
.\New-Script.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Projects -ClientId <your-client-id> -WhatIf
```

| Parameter | Required | What it does |
|---|---|---|
| `-SiteUrl` | Yes | ... |

## Sample run (made-up data)

```text
Paste real output here after replacing every name, URL and ID with contoso / made-up values.
```

## Checklist before you publish

- Scan the folder for URLs, GUIDs, emails, names and the words password, secret, thumbprint.
- Sentence-case headings, no bold labels at the start of list items, no em dashes.
- Add the script to the table in the main README and to CHANGELOG.md.
- Update the setup link: from `scripts/<task>/<name>/` it is `../../../docs/setup.md`.

---
MIT License. By [TenantCraft](https://tenantcraft.ca).
