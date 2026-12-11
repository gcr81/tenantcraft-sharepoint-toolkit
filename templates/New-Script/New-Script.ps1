<#
.SYNOPSIS
    One sentence: what the script does and whether it changes anything.

.DESCRIPTION
    What problem it solves, in two or three plain sentences.

    Steps (match the numbered sections below and the README):
      1. ...
      2. ...

    Say whether it is read-only. If it changes things, say how to preview (-WhatIf).

.PARAMETER SiteUrl
    Site to work on, e.g. https://contoso.sharepoint.com/sites/Projects

.PARAMETER ClientId
    Client ID of your PnP PowerShell sign-in app. See docs/setup.md.

.EXAMPLE
    .\New-Script.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Projects -ClientId <your-client-id> -WhatIf

.NOTES
    Author  : TenantCraft (https://tenantcraft.ca)
    License : MIT
    Requires: PowerShell 7.2+, PnP.PowerShell 2.x or later
    Rights  : the minimum role needed, e.g. Site Owner
#>
[CmdletBinding(SupportsShouldProcess)]   # gives you -WhatIf and -Confirm for free
param(
    [Parameter(Mandatory)][string]$SiteUrl,
    [Parameter(Mandatory)][string]$ClientId
)

#Requires -Modules PnP.PowerShell

# Rules for scripts in this repo:
#   - No tenant names, URLs, IDs, people's names, passwords or certificates in the code.
#   - Everything site-specific is a parameter.
#   - Anything that writes goes through $PSCmdlet.ShouldProcess(...) so -WhatIf works.

# =====================================================================================
# Helpers
# =====================================================================================
# Small functions used by the steps below. Keep them short and say why they exist.

# =====================================================================================
# Connect
# =====================================================================================
Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Interactive

# =====================================================================================
# Step 1. ...
# =====================================================================================
if ($PSCmdlet.ShouldProcess($SiteUrl, 'Describe the change')) {
    # change goes here
}

Disconnect-PnPOnline
