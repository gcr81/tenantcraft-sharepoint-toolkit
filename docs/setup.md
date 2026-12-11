# One-time setup for the SharePoint PowerShell scripts

Every script in this repo uses PnP PowerShell with interactive sign-in. You do this setup once per computer and tenant, in about 10 minutes.

## 1. Install PowerShell 7

Windows PowerShell 5.1 is not enough. Get PowerShell 7.2 or later from the [Microsoft install page](https://learn.microsoft.com/powershell/scripting/install/installing-powershell-on-windows), then open "PowerShell 7" (`pwsh`).

## 2. Install PnP PowerShell

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser
```

## 3. Register your sign-in app

Since September 2024, PnP PowerShell no longer ships a shared sign-in app. Each tenant registers its own. A Global Administrator or Application Administrator runs this once:

```powershell
Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP PowerShell" -Tenant contoso.onmicrosoft.com -Interactive
```

Replace `contoso` with your tenant name. The command prints a Client ID. Save it.

## 4. Pass the Client ID to every script

```powershell
.\Get-LibraryPermissionReport.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Finance -Library Documents -ClientId <your-client-id>
```

A browser window opens and you sign in as yourself. The script can only see and change what your account can.

## Troubleshooting

| Message | Cause | Fix |
|---|---|---|
| `The term 'Connect-PnPOnline' is not recognized` | PnP PowerShell is not installed in this PowerShell | Run step 2 inside `pwsh`, not Windows PowerShell |
| `AADSTS700016: Application ... was not found` | Wrong Client ID, or the app is in another tenant | Copy the Client ID again from step 3 |
| `Access denied` | Your account lacks rights on that site | Ask for Site Owner on the site, or run as a SharePoint admin |
