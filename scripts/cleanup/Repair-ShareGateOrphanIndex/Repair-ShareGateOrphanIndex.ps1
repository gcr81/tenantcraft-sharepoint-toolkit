<#
.SYNOPSIS
    Lists the indexed columns on a SharePoint Online list or library and, if you ask,
    removes leftover indexes such as the temporary ones a migration tool could not drop.

.DESCRIPTION
    Migration tools (ShareGate and others) add temporary column indexes while they copy
    large lists. When the list is over the 5,000-item view threshold, the tool may fail to
    remove them afterwards ("Unable to remove the index on the field 'Modified' because the
    list exceeds the list view threshold"). Left behind, they count toward the 20-index limit.

    Report only by default. Nothing changes unless you name the indexes with -RemoveIndexOn,
    add -Execute, AND type APPLY at the prompt.

.PARAMETER SiteUrl
    Site that holds the list, e.g. https://contoso.sharepoint.com/sites/Projects

.PARAMETER ListTitle
    List or library title, URL or ID.

.PARAMETER ClientId
    Application (client) ID of YOUR Entra ID app registration for PnP PowerShell
    (delegated permissions, interactive sign-in). See the main README.

.PARAMETER RemoveIndexOn
    Internal names or titles of the columns whose index should be removed.

.PARAMETER Execute
    Actually remove the indexes (after you type APPLY). Without it the script only previews.

.EXAMPLE
    # Report only: list every indexed column and the item count
    .\Repair-ShareGateOrphanIndex.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Projects `
        -ListTitle Documents -ClientId 00000000-0000-0000-0000-000000000000

.EXAMPLE
    # Remove the index on Modified
    .\Repair-ShareGateOrphanIndex.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Projects `
        -ListTitle Documents -ClientId 00000000-0000-0000-0000-000000000000 -RemoveIndexOn Modified -Execute

.NOTES
    Author  : TenantCraft (https://tenantcraft.ca)
    License : MIT
    Requires: PowerShell 7.2+, PnP.PowerShell 2.x or later
    Rights  : Site Owner (Full Control) on the site.
    SharePoint Online allows at most 20 indexed columns per list.
    Not affiliated with ShareGate. Provided as-is, without warranty.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SiteUrl,
    [Parameter(Mandatory)][string]$ListTitle,
    [Parameter(Mandatory)][string]$ClientId,
    [string[]]$RemoveIndexOn = @(),
    [switch]$Execute
)

#Requires -Modules PnP.PowerShell
$ErrorActionPreference = 'Stop'   # stop on the first error instead of carrying on half-done

# How this script is laid out
#   Report    - item count and every indexed column (always runs)
#   Validate  - checks each name in -RemoveIndexOn is really indexed
#   Preview   - stops here unless -Execute is given
#   Confirm   - stops unless you type APPLY (case-sensitive)
#   Apply     - removes each index; a failure on one does not stop the others

Write-Host "`nConnecting to $SiteUrl ..." -ForegroundColor Cyan
Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Interactive

# --- Report --------------------------------------------------------------------
$list = Get-PnPList -Identity $ListTitle -Includes ItemCount -ErrorAction SilentlyContinue
if (-not $list) { Disconnect-PnPOnline; throw "List '$ListTitle' not found at $SiteUrl" }

Write-Host "`nList        : $($list.Title)"
Write-Host "Item count  : $($list.ItemCount)"
if ($list.ItemCount -gt 5000) {
    Write-Host "            ^ over the 5,000 list view threshold - the server may refuse to remove an index" -ForegroundColor Yellow
}

$indexed = @(Get-PnPField -List $list | Where-Object { $_.Indexed -eq $true })

Write-Host "`nIndexed columns ($($indexed.Count) of 20 max):" -ForegroundColor Cyan
if ($indexed.Count -eq 0) {
    Write-Host "  (none)"
} else {
    $indexed | Select-Object InternalName, Title, TypeAsString | Format-Table -AutoSize | Out-String | Write-Host
}

if ($RemoveIndexOn.Count -eq 0) {
    Write-Host "No -RemoveIndexOn given. Report only - nothing changed.`n" -ForegroundColor Green
    Disconnect-PnPOnline
    return
}

# --- Validate targets ----------------------------------------------------------
$targets = @()
foreach ($name in $RemoveIndexOn) {
    $f = $indexed | Where-Object { $_.InternalName -eq $name -or $_.Title -eq $name }
    if (-not $f) { Write-Host "  SKIP: '$name' is not indexed on this list." -ForegroundColor Yellow; continue }
    $targets += $f
}

if ($targets.Count -eq 0) {
    Write-Host "`nNothing to do.`n" -ForegroundColor Green
    Disconnect-PnPOnline
    return
}

Write-Host "`nPLANNED CHANGES:" -ForegroundColor Yellow
$targets | ForEach-Object { Write-Host "  Remove index on: $($_.InternalName)  ($($_.Title))" }

if (-not $Execute) {
    Write-Host "`nPREVIEW ONLY. Run again with -Execute to apply.`n" -ForegroundColor Green
    Disconnect-PnPOnline
    return
}

# --- Confirm -------------------------------------------------------------------
$confirm = Read-Host "`nType APPLY to remove the index(es) listed above"
if ($confirm -cne 'APPLY') {
    Write-Host "Not confirmed. Nothing changed.`n" -ForegroundColor Red
    Disconnect-PnPOnline
    return
}

# --- Apply ---------------------------------------------------------------------
foreach ($f in $targets) {
    try {
        $field = Get-PnPField -List $list -Identity $f.InternalName
        $field.Indexed = $false
        $field.Update()
        Invoke-PnPQuery
        Write-Host "  OK   : index removed on $($f.InternalName)" -ForegroundColor Green
    }
    catch {
        Write-Host "  FAIL : $($f.InternalName) - $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "         If this is the list view threshold error, leave the index in place." -ForegroundColor DarkYellow
    }
}

Write-Host "`nDone.`n"
Disconnect-PnPOnline
