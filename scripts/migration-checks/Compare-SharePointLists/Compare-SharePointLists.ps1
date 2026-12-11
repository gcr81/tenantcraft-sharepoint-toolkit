<#
.SYNOPSIS
    Proves a SharePoint migration lost nothing: compares every list and library on an
    on-premises SharePoint site with its SharePoint Online copy. Read-only.

.DESCRIPTION
    For each list and document library found on either site, the script reports:

      1. Whether it exists on both sites, and the item counts.
      2. Columns on the old list that are missing on the new one.
      3. Items on the old site that are missing on the new one, and items only on the new one.
           Lists:     matched on Created (to the second) + Title
           Libraries: matched on folder path + file name
      4. Matched items whose values differ, column by column
         (text, note, number, choice, yes/no, date, lookup, person, link).
      5. Libraries: files whose size differs.

    The old site is read through the classic Lists.asmx web service, so it works against
    SharePoint 2010, 2013, 2016, 2019 and Subscription Edition with no module installed there.
    The new site is read with PnP PowerShell. Nothing is changed on either site.

    Output: a Summary.txt with an overview table, plus CSV files per list with the
    item-level detail (MissingOnNew, OnlyOnNew, ValueDifferences).

.PARAMETER SourceWebUrl
    URL of the old on-premises site, e.g. https://sharepoint.contoso.local/sites/Projects

.PARAMETER TargetSiteUrl
    URL of the new SharePoint Online site, e.g. https://contoso.sharepoint.com/sites/Projects

.PARAMETER ClientId
    Application (client) ID of YOUR Entra ID app registration for PnP PowerShell
    (delegated permissions, interactive sign-in). See the main README.

.PARAMETER SourceCredential
    Windows account that can read the old site. If left out, you are prompted.

.PARAMETER ListTitle
    Only compare these lists/libraries (titles). Default: all of them.

.PARAMETER OutputFolder
    Where to write the report. Default: .\ListCompare-<yyyyMMdd-HHmm>

.PARAMETER AllowHttp
    Allow an http:// source URL. Without it the script refuses, because your Windows
    password would cross the network unencrypted.

.EXAMPLE
    .\Compare-SharePointLists.ps1 -SourceWebUrl https://sharepoint.contoso.local/sites/Projects `
        -TargetSiteUrl https://contoso.sharepoint.com/sites/Projects -ClientId 00000000-0000-0000-0000-000000000000

.NOTES
    Author  : TenantCraft (https://tenantcraft.ca)
    License : MIT
    Requires: PowerShell 7.2+, PnP.PowerShell 2.x or later
    Rights  : Read on both sites.
    Provided as-is, without warranty.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SourceWebUrl,
    [Parameter(Mandatory)][string]$TargetSiteUrl,
    [Parameter(Mandatory)][string]$ClientId,
    [pscredential]$SourceCredential,
    [string[]]$ListTitle,
    [string]$OutputFolder = (Join-Path (Get-Location) ("ListCompare-" + (Get-Date -Format 'yyyyMMdd-HHmm'))),
    [switch]$AllowHttp
)

#Requires -Version 7.2
#Requires -Modules PnP.PowerShell

# How this script is laid out
#   Settings      - columns and list types that are never compared
#   Credentials   - signs in to the old site once and tests it
#   Helpers       - read the old site (SOAP), build match keys, normalise values
#   Main loop     - for each list: columns, items, values, then write the report
#   Overview      - one line per list at the end of Summary.txt
#
# Why two ways of reading: the old site is read through Lists.asmx (SOAP), which every
# on-premises version since 2010 has, so nothing needs installing there. The new site
# is read with PnP PowerShell. The helpers turn both into the same plain text so a
# value on the old site and the same value on the new site compare as equal.
#
# How items are matched (there are no shared IDs after a migration):
#   lists     -> Created date, to the second, plus Title
#   libraries -> folder path plus file name

$SourceWebUrl = $SourceWebUrl.TrimEnd('/')
$isHttp = $SourceWebUrl -like 'http://*'
if ($isHttp -and -not $AllowHttp) {
    Write-Host "Source URL uses http://. Your password would be sent unencrypted. Use https://, or add -AllowHttp if you accept that risk." -ForegroundColor Red
    return
}

New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
$OutFile = Join-Path $OutputFolder "Summary.txt"

# Columns never compared (system columns, or expected to change during a migration)
$SkipFields = "ID","Modified","Editor","_UIVersionString","_ModerationStatus","Attachments","ContentType",
              "FileLeafRef","FileRef","FileDirRef","File_x0020_Size","FSObjType","Created","Author",
              "_ComplianceTag","_ComplianceFlags","_ComplianceTagUserId","_ComplianceTagWrittenTime","_IsRecord",
              "AppAuthor","AppEditor","ComplianceAssetId","_ColorTag","CheckoutUser","_CheckinComment","Order"
$CompareTypes = "Text","Note","Number","Currency","Integer","Choice","MultiChoice","Boolean","DateTime",
                "Lookup","LookupMulti","User","UserMulti","URL"
# Galleries and system libraries
$SkipTemplates = 109,110,111,112,113,114,116,117,119,121,122,123,124,130,140,175,544,550,3100

# =====================================================================================
# Old-site credentials (tested straight away)
# =====================================================================================
if (-not $SourceCredential) {
    $SourceCredential = Get-Credential -Message "Account that can read $SourceWebUrl (DOMAIN\user)"
}
$webArgs = @{ Credential = $SourceCredential; UseBasicParsing = $true; ErrorAction = 'Stop' }
if ($isHttp) { $webArgs.AllowUnencryptedAuthentication = $true }
try {
    Invoke-WebRequest -Uri "$SourceWebUrl/_vti_bin/Lists.asmx" @webArgs | Out-Null
    Write-Host "Old-site login OK" -ForegroundColor Green
}
catch { Write-Host "Old-site login FAILED: $($_.Exception.Message)" -ForegroundColor Red; return }

# =====================================================================================
# Helpers
# =====================================================================================
function Out-Both($text, $colour = "Gray") { Write-Host $text -ForegroundColor $colour; $text | Add-Content $OutFile }

function Invoke-OldSoap($web, $action, $inner) {
    $ns   = "http://schemas.microsoft.com/sharepoint/soap/"
    $body = "<?xml version=`"1.0`" encoding=`"utf-8`"?><soap:Envelope xmlns:soap=`"http://schemas.xmlsoap.org/soap/envelope/`"><soap:Body><$action xmlns=`"$ns`">$inner</$action></soap:Body></soap:Envelope>"
    $r = Invoke-WebRequest -Uri "$web/_vti_bin/Lists.asmx" -Method Post @webArgs `
            -ContentType "text/xml; charset=utf-8" -Headers @{ SOAPAction = "$ns$action" } -Body $body
    [xml]$r.Content
}
function Get-OldItems($web, $listId, $fields) {
    $vf = (($fields + "ID","Created","Title","FileRef","FSObjType","File_x0020_Size" | Sort-Object -Unique) |
           ForEach-Object { "<FieldRef Name=`"$_`" />" }) -join ""
    $rows = @(); $next = ""
    do {
        $paging = ""
        if ($next) { $paging = "<Paging ListItemCollectionPositionNext=`"$([System.Security.SecurityElement]::Escape($next))`" />" }
        $x = Invoke-OldSoap $web "GetListItems" ("<listName>$listId</listName>" +
             "<query><Query><OrderBy><FieldRef Name=`"ID`" /></OrderBy></Query></query>" +
             "<viewFields><ViewFields>$vf</ViewFields></viewFields><rowLimit>2000</rowLimit>" +
             "<queryOptions><QueryOptions><DateInUtc>TRUE</DateInUtc><ViewAttributes Scope=`"RecursiveAll`" />" +
             "<IncludeMandatoryColumns>FALSE</IncludeMandatoryColumns>$paging</QueryOptions></queryOptions>")
        $rows += @($x.GetElementsByTagName("z:row"))
        $next  = ($x.GetElementsByTagName("rs:data") | Select-Object -First 1).ListItemCollectionPositionNext
    } while ($next)
    $rows
}
function Remove-IdPrefix($v) { if ("$v" -match "^\d+;#") { ("$v" -split ";#", 2)[1] } else { "$v" } }
function Get-Utc($v) { if ("$v" -eq "") { $null } else { [datetime]::Parse("$v", [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AdjustToUniversal) } }
function Get-RelPath($fileRef, $root) {
    $p = "/" + (Remove-IdPrefix $fileRef).TrimStart("/")
    $r = "/" + "$root".TrimStart("/")
    if ($p.StartsWith($r, [StringComparison]::OrdinalIgnoreCase)) { $p = $p.Substring($r.Length) }
    $p.TrimStart("/").ToLower()
}
function Get-ListKey($created, $title) { "{0:yyyy-MM-dd HH:mm:ss}|{1}" -f $created, "$title".Trim().ToLower() }
function ConvertTo-PlainNote($text) {
    $t = [regex]::Replace("$text", "<[^>]+>", " ")
    $t = [System.Net.WebUtility]::HtmlDecode($t)
    $t = [regex]::Replace($t, "\s+", " ")
    return $t.Trim()
}
# Normalise values so old (SOAP text) and new (CSOM object) compare fairly
function ConvertFrom-OldValue($v, $type) {
    $s = "$v"
    switch ($type) {
        { $_ -in "Number","Currency","Integer" } { if ($s -eq "") { return "" }; return [math]::Round([double]::Parse(($s -replace "^float;#",""), [cultureinfo]::InvariantCulture), 4).ToString([cultureinfo]::InvariantCulture) }
        "Boolean"     { return [string]($s -in "1","True","TRUE","-1") }
        "DateTime"    { $d = Get-Utc $s; if ($d) { return $d.ToString("yyyy-MM-dd HH:mm") }; return "" }
        { $_ -in "Lookup","User" }           { return (Remove-IdPrefix $s).Trim() }
        { $_ -in "LookupMulti","UserMulti" } { $parts = $s -split ";#"; $out = for ($i = 1; $i -lt $parts.Count; $i += 2) { $parts[$i].Trim() }; return (($out | Where-Object { $_ } | Sort-Object) -join "; ") }
        "MultiChoice" { return ((($s -split ";#") | Where-Object { $_ } | ForEach-Object { $_.Trim() } | Sort-Object) -join "; ") }
        "URL"         { return ($s -split ", ", 2)[0].Trim() }
        "Note"        { return ConvertTo-PlainNote $s }
        default       { return $s.Trim() }
    }
}
function ConvertFrom-NewValue($v, $type) {
    if ($null -eq $v) { return "" }
    switch ($type) {
        { $_ -in "Number","Currency","Integer" } { return [math]::Round([double]$v, 4).ToString([cultureinfo]::InvariantCulture) }
        "Boolean"     { return [string]([bool]$v) }
        "DateTime"    { return ([datetime]$v).ToUniversalTime().ToString("yyyy-MM-dd HH:mm") }
        { $_ -in "Lookup","User" }           { return "$($v.LookupValue)".Trim() }
        { $_ -in "LookupMulti","UserMulti" } { return ((@($v) | ForEach-Object { "$($_.LookupValue)".Trim() } | Where-Object { $_ } | Sort-Object) -join "; ") }
        "MultiChoice" { return ((@($v) | Where-Object { $_ } | ForEach-Object { "$_".Trim() } | Sort-Object) -join "; ") }
        "URL"         { return "$($v.Url)".Trim() }
        "Note"        { return ConvertTo-PlainNote "$v" }
        default       { return "$v".Trim() }
    }
}
function Get-SafeName($s) { ($s -replace '[\\/:*?"<>|]', '_') }

# =====================================================================================
# Main
# =====================================================================================
"Every list and library, old vs new - $(Get-Date)" | Set-Content $OutFile
Out-Both "OLD: $SourceWebUrl"
Out-Both "NEW: $TargetSiteUrl"

$oldLists = @((Invoke-OldSoap $SourceWebUrl "GetListCollection" "").GetElementsByTagName("List") |
    Where-Object { $_.Hidden -ne "True" -and [int]$_.ServerTemplate -notin $SkipTemplates })
Connect-PnPOnline -Url $TargetSiteUrl -ClientId $ClientId -Interactive
$newLists = @(Get-PnPList -Includes RootFolder | Where-Object { -not $_.Hidden -and [int]$_.BaseTemplate -notin $SkipTemplates })

$overview = @()
$titles = @($oldLists.Title) + @($newLists.Title) | Sort-Object -Unique
if ($ListTitle) { $titles = $titles | Where-Object { $_ -in $ListTitle } }

foreach ($t in $titles) {
    $o = $oldLists | Where-Object { $_.Title -eq $t } | Select-Object -First 1
    $n = $newLists | Where-Object { $_.Title -eq $t } | Select-Object -First 1
    Out-Both "`n----- $t -----" "Yellow"

    if (-not $o) { Out-Both ("  only on the NEW site ({0} items) - not compared" -f $n.ItemCount) "DarkGray"; $overview += [pscustomobject]@{ List = $t; Result = "new site only" }; continue }
    if (-not $n) { Out-Both ("  MISSING ON THE NEW SITE ({0} items on old)" -f $o.ItemCount) "Red";        $overview += [pscustomobject]@{ List = $t; Result = "MISSING ON NEW" }; continue }

    try {
        $isLib = ([int]$o.BaseType -eq 1)

        # ---- columns ----
        $oldDef    = (Invoke-OldSoap $SourceWebUrl "GetList" "<listName>$($o.ID)</listName>").GetElementsByTagName("List") | Select-Object -First 1
        $oldRoot   = $oldDef.RootFolder
        $oldFields = @($oldDef.GetElementsByTagName("Field") | Where-Object { $_.Name -and $_.Hidden -ne "TRUE" -and $_.ReadOnly -ne "TRUE" -and $_.Type -in $CompareTypes -and $_.Name -notin $SkipFields })
        $newFields = @(Get-PnPField -List $n | Where-Object { -not $_.Hidden })
        $newByName = @{}; foreach ($f in $newFields) { $newByName[$f.InternalName] = $f }

        $missingCols = @($oldFields | Where-Object { -not $newByName.ContainsKey($_.Name) })
        $cmpFields   = @($oldFields | Where-Object { $newByName.ContainsKey($_.Name) })
        if ($missingCols.Count) { Out-Both ("  columns on old, missing on new: {0}" -f (($missingCols | ForEach-Object { "$($_.DisplayName) ($($_.Name))" }) -join ", ")) "Red" }

        # ---- items ----
        $oldRows  = @(Get-OldItems $SourceWebUrl $o.ID @($cmpFields.Name) | Where-Object { "$($_.ows_FSObjType)" -notmatch "1$" })
        $newItems = @(Get-PnPListItem -List $n -PageSize 2000 | Where-Object { "$($_.FieldValues['FSObjType'])" -ne "1" })
        $newRoot  = $n.RootFolder.ServerRelativeUrl

        $keyOld = { param($r) if ($isLib) { Get-RelPath $r.ows_FileRef $oldRoot } else { Get-ListKey (Get-Utc $r.ows_Created) $r.ows_Title } }
        $keyNew = { param($i) if ($isLib) { Get-RelPath $i["FileRef"] $newRoot } else { Get-ListKey ([datetime]$i["Created"]).ToUniversalTime() $i["Title"] } }

        $newMap = @{}; $dupNew = 0
        foreach ($i in $newItems) { $k = & $keyNew $i; if ($newMap.ContainsKey($k)) { $dupNew++ } else { $newMap[$k] = $i } }
        $oldMap = @{}; $dupOld = 0
        foreach ($r in $oldRows)  { $k = & $keyOld $r; if ($oldMap.ContainsKey($k)) { $dupOld++ } else { $oldMap[$k] = $r } }

        $missing = @($oldMap.Keys | Where-Object { -not $newMap.ContainsKey($_) })
        $extra   = @($newMap.Keys | Where-Object { -not $oldMap.ContainsKey($_) })

        # ---- values ----
        $diffs = [System.Collections.Generic.List[object]]::new()
        $diffItems = @{}; $lookupGone = 0
        foreach ($k in $oldMap.Keys) {
            if (-not $newMap.ContainsKey($k)) { continue }
            $r = $oldMap[$k]; $i = $newMap[$k]
            foreach ($f in $cmpFields) {
                $type = $f.Type
                $ov = ConvertFrom-OldValue ($r.GetAttribute("ows_$($f.Name)")) $type
                $nv = ConvertFrom-NewValue ($i[$f.Name]) $type
                if ($ov -eq $nv) { continue }
                if ($type -in "Lookup","LookupMulti" -and $ov -eq "" -and $nv -ne "") { $lookupGone++; continue }   # linked item removed on old
                $diffItems[$k] = $true
                $diffs.Add([pscustomobject]@{ Key = $k; OldId = $r.ows_ID; NewId = $i.Id; Column = $f.DisplayName; Old = $ov; New = $nv })
            }
            if ($isLib) {
                $os = [long]("0" + ($r.ows_File_x0020_Size -replace "^\d+;#", "" -replace "\D", ""))
                $ns = [long]("0" + ("$($i['File_x0020_Size'])" -replace "\D", ""))
                if ($os -ne $ns) { $diffItems[$k] = $true; $diffs.Add([pscustomobject]@{ Key = $k; OldId = $r.ows_ID; NewId = $i.Id; Column = "(file size)"; Old = $os; New = $ns }) }
            }
        }

        # ---- report ----
        $matchedCount = $oldMap.Count - $missing.Count
        Out-Both ("  type: {0}   items old={1}  new={2}   matched={3}" -f $(if ($isLib) { "library" } else { "list" }), $oldRows.Count, $newItems.Count, $matchedCount)
        Out-Both ("  on old, missing on new: {0}" -f $missing.Count) $(if ($missing.Count) { "Red" } else { "Green" })
        foreach ($k in ($missing | Sort-Object | Select-Object -First 10)) { Out-Both "     $k" "Red" }
        Out-Both ("  only on new: {0}" -f $extra.Count) $(if ($extra.Count) { "Yellow" } else { "Green" })
        foreach ($k in ($extra | Sort-Object | Select-Object -First 10)) { Out-Both "     $k" "Yellow" }
        Out-Both ("  matched items with different values: {0}" -f $diffItems.Count) $(if ($diffItems.Count) { "Yellow" } else { "Green" })
        foreach ($g in ($diffs | Group-Object Column | Sort-Object Count -Descending)) { Out-Both ("     {0,-30} {1} difference(s)" -f $g.Name, $g.Count) }
        if ($lookupGone) { Out-Both ("  lookups blank on old but filled on new (linked item removed on old - not a problem): {0}" -f $lookupGone) "DarkGray" }
        if ($dupOld -or $dupNew) { Out-Both ("  items sharing the same match key - old: {0}  new: {1} (these may show as missing/extra)" -f $dupOld, $dupNew) "DarkGray" }

        $base = Join-Path $OutputFolder (Get-SafeName $t)
        if ($missing.Count) { $missing | ForEach-Object { [pscustomobject]@{ Key = $_; OldId = $oldMap[$_].ows_ID } } | Export-Csv "$base-MissingOnNew.csv" -NoTypeInformation -Encoding UTF8 }
        if ($extra.Count)   { $extra   | ForEach-Object { [pscustomobject]@{ Key = $_; NewId = $newMap[$_].Id } }      | Export-Csv "$base-OnlyOnNew.csv"    -NoTypeInformation -Encoding UTF8 }
        if ($diffs.Count)   { $diffs | Export-Csv "$base-ValueDifferences.csv" -NoTypeInformation -Encoding UTF8 }

        $result = if ($missing.Count -or $missingCols.Count) { "GAPS" } elseif ($diffItems.Count -or $extra.Count) { "differences" } else { "MATCH" }
        $overview += [pscustomobject]@{ List = $t; Result = $result; Old = $oldRows.Count; New = $newItems.Count; Missing = $missing.Count; Extra = $extra.Count; Different = $diffItems.Count }
    }
    catch {
        Out-Both "  FAILED: $($_.Exception.Message)" "Red"
        $overview += [pscustomobject]@{ List = $t; Result = "FAILED" }
    }
}
Disconnect-PnPOnline

# ---- overview ----
Out-Both "`n##### OVERVIEW #####" "Cyan"
foreach ($row in $overview) {
    $col = switch ($row.Result) { "MATCH" { "Green" } "differences" { "Yellow" } "new site only" { "DarkGray" } default { "Red" } }
    Out-Both ("  {0,-38} {1,-15} old={2,-6} new={3,-6} missing={4,-5} extra={5,-5} different={6}" -f $row.List, $row.Result, $row.Old, $row.New, $row.Missing, $row.Extra, $row.Different) $col
}

Write-Host "`nDone. Report: $OutputFolder" -ForegroundColor Green
