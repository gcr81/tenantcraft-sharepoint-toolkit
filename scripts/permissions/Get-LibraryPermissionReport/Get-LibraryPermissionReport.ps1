<#
.SYNOPSIS
    Read-only permissions report for one SharePoint Online document library:
    who has access at site, library and folder level, which groups they come through,
    and how many sharing links exist. Read-only.

.DESCRIPTION
    Answers "who can actually see this library?", the question to settle before turning on
    Microsoft 365 Copilot or after a migration. The script reports:

      1. Library settings: item count, whether it has its own (unique) permissions.
      2. Role assignments at site and library level (one REST call each).
      3. Members of every SharePoint group that grants access.
      4. Top-level folders: which have unique permissions, and who has access to them.
      5. Sharing links, counted by type (anyone / organization / specific people,
         view / edit). Anyone links are flagged.
      6. Optional (-ScanItems): every file and folder with unique permissions.

    Results are written to CSV files you can filter in Excel.

.PARAMETER SiteUrl
    Site that holds the library, e.g. https://contoso.sharepoint.com/sites/Finance

.PARAMETER Library
    Library title, URL or ID, e.g. "Documents".

.PARAMETER ClientId
    Application (client) ID of YOUR Entra ID app registration for PnP PowerShell
    (delegated permissions, interactive sign-in). See the main README.

.PARAMETER ScanItems
    Also check every item for unique permissions. One request per item: slow on big libraries.

.PARAMETER ExpandSharingLinks
    Also list who each sharing link was given to (specific-people links).

.PARAMETER OutputFolder
    Where to write the CSV files. Default: the current folder.

.EXAMPLE
    .\Get-LibraryPermissionReport.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Finance `
        -Library Documents -ClientId 00000000-0000-0000-0000-000000000000

.EXAMPLE
    .\Get-LibraryPermissionReport.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Finance `
        -Library Documents -ClientId 00000000-0000-0000-0000-000000000000 -ScanItems -ExpandSharingLinks

.NOTES
    Author  : TenantCraft (https://tenantcraft.ca)
    License : MIT
    Requires: PowerShell 7.2+, PnP.PowerShell 2.x or later
    Rights  : Site Owner (Full Control) on the site.
    Entra ID security groups are listed but not expanded: check their members in Entra.
    Provided as-is, without warranty.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SiteUrl,
    [Parameter(Mandatory)][string]$Library,
    [Parameter(Mandatory)][string]$ClientId,
    [switch]$ScanItems,
    [switch]$ExpandSharingLinks,
    [string]$OutputFolder = (Get-Location).Path
)

#Requires -Modules PnP.PowerShell

# How this script is laid out
#   Helpers  - Get-RoleRows reads who has access to one site, library, folder or item
#   Step 1   - library settings
#   Step 2   - who has access at site and library level
#   Step 3   - members of the SharePoint groups found in step 2
#   Step 4   - top-level folders with their own permissions
#   Step 5   - optional: every item with its own permissions (-ScanItems)
#   Step 6   - sharing links, counted by type
#   Export   - CSV files
#
# Sharing links: each link SharePoint creates is stored as a hidden group named
#   SharingLinks.<item id>.<link type>.<link id>
# e.g. SharingLinks.1a2b...OrganizationView.9f8e...  The third part is the link type:
#   AnonymousView / AnonymousEdit       anyone with the link, no sign-in
#   OrganizationView / OrganizationEdit anyone in your organization
#   Flexible                            specific people
# The script counts these groups instead of listing them as normal permissions.

$Stamp = Get-Date -Format "yyyyMMdd-HHmmss"
New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null

Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Interactive
Write-Host "Connected to $SiteUrl" -ForegroundColor Green

$PrincipalTypeMap = @{ 1 = "User"; 2 = "DistributionList"; 4 = "SecurityGroup"; 8 = "SharePointGroup" }
$linkRows = [System.Collections.Generic.List[object]]::new()

# Sharing-link groups are named SharingLinks.<item id>.<Kind><Role>.<link id>
function Get-LinkType([string]$login) {
    $parts = $login -split '\.'
    if ($parts.Count -ge 3) { return $parts[2] }
    return 'Unknown'
}

# Role assignments for one securable, in ONE REST call
function Get-RoleRows {
    param([string]$RestBase, [string]$Scope)
    $resp = Invoke-PnPSPRestMethod -Url "$RestBase/roleassignments?`$expand=Member,RoleDefinitionBindings&`$top=5000"
    $rows = @()
    foreach ($ra in $resp.value) {
        $name  = $ra.Member.Title
        $login = $ra.Member.LoginName
        if ($login -like "SharingLinks.*" -or $name -like "SharingLinks.*") {
            $linkRows.Add([pscustomobject]@{ Scope = $Scope; LinkType = (Get-LinkType $login); Group = $login })
            continue
        }
        $roles = ($ra.RoleDefinitionBindings | Where-Object { $_.Name -ne "Limited Access" } |
                  Select-Object -ExpandProperty Name) -join ", "
        $rows += [pscustomobject]@{
            Scope         = $Scope
            Principal     = $name
            LoginName     = $login
            PrincipalType = $PrincipalTypeMap[[int]$ra.Member.PrincipalType]
            Roles         = if ([string]::IsNullOrEmpty($roles)) { "(Limited Access only)" } else { $roles }
        }
    }
    return $rows
}

# =====================================================================================
Write-Host "`n=== 1. LIBRARY SETTINGS ===" -ForegroundColor Cyan
# =====================================================================================
$list = Get-PnPList -Identity $Library -Includes HasUniqueRoleAssignments, ItemCount, RootFolder -ErrorAction SilentlyContinue
if (-not $list) { Write-Host "Library '$Library' not found." -ForegroundColor Red; Disconnect-PnPOnline; return }
$ListId = $list.Id
[pscustomobject]@{
    Title                = $list.Title
    ItemCount            = $list.ItemCount
    HasUniquePermissions = $list.HasUniqueRoleAssignments
    RootFolderUrl        = $list.RootFolder.ServerRelativeUrl
} | Format-List

# =====================================================================================
Write-Host "=== 2. ROLE ASSIGNMENTS ===" -ForegroundColor Cyan
# =====================================================================================
$allRoleRows = @()
$allRoleRows += Get-RoleRows -RestBase "/_api/web" -Scope "Site"
$allRoleRows += Get-RoleRows -RestBase "/_api/web/lists(guid'$ListId')" -Scope "Library"

Write-Host "`n--- SITE level ---" -ForegroundColor Yellow
$allRoleRows | Where-Object Scope -eq "Site" | Format-Table Principal, PrincipalType, Roles -AutoSize
Write-Host "--- LIBRARY level ---" -ForegroundColor Yellow
if ($list.HasUniqueRoleAssignments) {
    Write-Host "(library has its own permissions: this list is what counts)" -ForegroundColor DarkGray
} else {
    Write-Host "(library inherits from the site: same as above)" -ForegroundColor DarkGray
}
$allRoleRows | Where-Object Scope -eq "Library" | Format-Table Principal, PrincipalType, Roles -AutoSize

# =====================================================================================
Write-Host "=== 3. SHAREPOINT GROUP MEMBERS ===" -ForegroundColor Cyan
# =====================================================================================
$memberRows = @()
$spGroups = $allRoleRows |
    Where-Object { $_.PrincipalType -eq "SharePointGroup" -and $_.Roles -ne "(Limited Access only)" } |
    Sort-Object @{ e = { $_.Scope -ne "Library" } } |
    Select-Object -ExpandProperty Principal -Unique
foreach ($g in $spGroups) {
    try {
        $members = Get-PnPGroupMember -Group $g
        if (-not $members) { Write-Host "  [$g] : (empty)" -ForegroundColor DarkGray }
        foreach ($m in $members) {
            $memberRows += [pscustomobject]@{ Group = $g; Member = $m.Title; Login = $m.LoginName; Type = $m.PrincipalType }
        }
    } catch {
        Write-Host "  [$g] : could not list members ($($_.Exception.Message))" -ForegroundColor DarkYellow
    }
}
$memberRows | Format-Table Group, Member, Type -AutoSize
Write-Host "NOTE: Entra ID security groups (Type = SecurityGroup) are not expanded here. Check their members in Entra." -ForegroundColor Yellow

# =====================================================================================
Write-Host "`n=== 4. TOP-LEVEL FOLDERS ===" -ForegroundColor Cyan
# =====================================================================================
$folderRows = @()
$web = Get-PnPWeb
$rootRel = $list.RootFolder.ServerRelativeUrl
$siteRel = ($rootRel -replace ('^' + [regex]::Escape($web.ServerRelativeUrl.TrimEnd('/'))), '').TrimStart('/')
$topFolders = Get-PnPFolderItem -FolderSiteRelativeUrl $siteRel -ItemType Folder | Where-Object { $_.Name -ne "Forms" }

foreach ($f in $topFolders) {
    $folderObj = Get-PnPFolder -Url $f.ServerRelativeUrl -Includes ListItemAllFields.HasUniqueRoleAssignments, ListItemAllFields.Id
    $item   = $folderObj.ListItemAllFields
    $unique = $item.HasUniqueRoleAssignments
    $folderRows += [pscustomobject]@{ Folder = $f.Name; Url = $f.ServerRelativeUrl; ItemId = $item.Id; UniquePermissions = $unique }
    Write-Host ("  {0,-45} UniquePerms: {1}" -f $f.Name, $unique) -ForegroundColor $(if ($unique) { "Green" } else { "Gray" })
    if ($unique) {
        $fRows = Get-RoleRows -RestBase "/_api/web/lists(guid'$ListId')/items($($item.Id))" -Scope "Folder: $($f.Name)"
        $allRoleRows += $fRows
        $fRows | Format-Table Principal, PrincipalType, Roles -AutoSize
    }
}

# =====================================================================================
$uniqueItemRows = @()
if ($ScanItems) {
    Write-Host "`n=== 5. ITEM SCAN ===" -ForegroundColor Cyan
    $counter = 0
    Get-PnPListItem -List $ListId -PageSize 1000 -Fields "ID","FileLeafRef","FileRef","FSObjType" | ForEach-Object {
        $counter++
        if ($counter % 2000 -eq 0) { Write-Host "  scanned $counter / $($list.ItemCount)..." -ForegroundColor DarkGray }
        $u = Get-PnPProperty -ClientObject $_ -Property HasUniqueRoleAssignments
        if ($u) {
            $uniqueItemRows += [pscustomobject]@{
                Id   = $_.Id
                Name = $_.FieldValues.FileLeafRef
                Path = $_.FieldValues.FileRef
                Type = if ($_.FieldValues.FSObjType -eq 1) { "Folder" } else { "File" }
            }
            # sharing links on this item
            $null = Get-RoleRows -RestBase "/_api/web/lists(guid'$ListId')/items($($_.Id))" -Scope "Item: $($_.FieldValues.FileRef)"
        }
    }
    Write-Host "  $($uniqueItemRows.Count) of $counter items have unique permissions." -ForegroundColor Yellow
}

# =====================================================================================
Write-Host "`n=== 6. SHARING LINKS ===" -ForegroundColor Cyan
# =====================================================================================
if ($linkRows.Count -eq 0) {
    Write-Host "  None found$(if (-not $ScanItems) { ' at site, library or top-folder level (add -ScanItems to check every file)' })." -ForegroundColor Green
} else {
    foreach ($g in ($linkRows | Group-Object LinkType | Sort-Object Count -Descending)) {
        $col = if ($g.Name -like 'Anonymous*') { "Red" } else { "Gray" }
        Write-Host ("  {0,-22} {1}" -f $g.Name, $g.Count) -ForegroundColor $col
    }
    if ($linkRows | Where-Object LinkType -like 'Anonymous*') {
        Write-Host "  'Anonymous' = anyone with the link, no sign-in needed. Review these first." -ForegroundColor Red
    }
}
$linkMemberRows = @()
if ($ExpandSharingLinks) {
    foreach ($l in ($linkRows | Where-Object LinkType -like 'Flexible*')) {
        try {
            foreach ($m in (Get-PnPGroupMember -Group $l.Group)) {
                $linkMemberRows += [pscustomobject]@{ Scope = $l.Scope; LinkType = $l.LinkType; Member = $m.Title; Login = $m.LoginName }
            }
        } catch { Write-Host "  could not list members of $($l.Group)" -ForegroundColor DarkYellow }
    }
    $linkMemberRows | Format-Table Scope, Member, LinkType -AutoSize
}

# =====================================================================================
# Export
# =====================================================================================
$prefix = Join-Path $OutputFolder ("LibraryPermissions-" + ($list.Title -replace '[\\/:*?"<>| ]', '_') + "-$Stamp")
$allRoleRows | Export-Csv "$prefix-RoleAssignments.csv" -NoTypeInformation -Encoding UTF8
$memberRows  | Export-Csv "$prefix-GroupMembers.csv"    -NoTypeInformation -Encoding UTF8
$folderRows  | Export-Csv "$prefix-Folders.csv"         -NoTypeInformation -Encoding UTF8
if ($linkRows.Count)       { $linkRows       | Export-Csv "$prefix-SharingLinks.csv"       -NoTypeInformation -Encoding UTF8 }
if ($linkMemberRows.Count) { $linkMemberRows | Export-Csv "$prefix-SharingLinkMembers.csv" -NoTypeInformation -Encoding UTF8 }
if ($uniqueItemRows.Count) { $uniqueItemRows | Export-Csv "$prefix-UniqueItems.csv"        -NoTypeInformation -Encoding UTF8 }
Write-Host "`nExported to $OutputFolder ($prefix-*.csv)" -ForegroundColor Cyan

Disconnect-PnPOnline
