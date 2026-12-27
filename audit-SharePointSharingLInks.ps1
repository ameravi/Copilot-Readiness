#Requires -Version 7.0
#Requires -Modules PnP.PowerShell
<#
Read-only inventory of Anyone and organization links on explicitly listed SharePoint webs.
Scans file and folder items in visible document libraries (base type DocumentLibrary).
Hidden libraries, library roots, lists and webs not in the allowlist are out of scope.
The report omits sharing URLs. Validate results against a known link in Manage access.
#>
[CmdletBinding()]
param([string]$LibraryTitle)

# Administrator configuration. No private key or secret is stored here.
$Tenant = '<CUSTOMER DOMAIN>'
$ClientId = '<APP ID APP REGISTRATION>'
$Thumbprint = '<CERTIFICATE THUMBPRINT>'
$AllowedHost = '<ROOT SHAREPOINT DOMAIN>'
$SiteList = 'C:\Bizco\PowerShell\Reports\SharingLinks\SharePointSites.txt'
$OutputFolder = 'C:\Bizco\PowerShell\Reports\SharingLinks\SharePoint'

$ErrorActionPreference = 'Stop'
function Normalize-Site([string]$Value) {
    $u = [uri]$Value.Trim()
    if (!$u.IsAbsoluteUri -or $u.Scheme -ne 'https' -or $u.Host -ne $AllowedHost -or
        !$u.IsDefaultPort -or $u.UserInfo -or $u.Query -or $u.Fragment -or
        $u.AbsolutePath -match '^/(personal|_layouts)(/|$)') {
        throw "Invalid or out-of-scope SharePoint web URL: $Value"
    }
    $u.GetLeftPart([System.UriPartial]::Path).TrimEnd('/')
}
function Get-ApprovedSites {
    $sites = @(Get-Content -LiteralPath $SiteList | ForEach-Object { $_.Trim() } |
        Where-Object { $_ -and !$_.StartsWith('#') } |
        ForEach-Object { Normalize-Site $_ } | Sort-Object -Unique)
    if (!$sites.Count) { throw 'The site allowlist is empty.' }
    $sites
}
function Open-Site([string]$Url) {
    $c = Connect-PnPOnline -Url $Url -Tenant $Tenant -ClientId $ClientId -Thumbprint $Thumbprint -ReturnConnection
    $web = Get-PnPWeb -Includes Url -Connection $c
    if ((Normalize-Site $web.Url) -ne $Url) { throw "Connected web does not match $Url" }
    $c
}
function Get-ItemLinks($Connection, [string]$Path, [string]$Kind) {
    if ($Kind -eq 'Folder') { Get-PnPFolderSharingLink -Folder $Path -Connection $Connection }
    elseif ($Kind -eq 'File') { Get-PnPFileSharingLink -Identity $Path -Connection $Connection }
    else { throw "Unsupported item kind: $Kind" }
}
function Get-LinkAudience($Permission) {
    ([string]$Permission.Link.Scope).ToLowerInvariant()
}
function Get-LinkType($Permission) {
    ([string]$Permission.Link.Type).ToLowerInvariant()
}

$sites = @(Get-ApprovedSites)
$null = New-Item -ItemType Directory -Path $OutputFolder -Force
$run = '{0}-{1}' -f (Get-Date -Format 'yyyyMMdd-HHmmss'), ([guid]::NewGuid().ToString('N').Substring(0,8))
$linksCsv = Join-Path $OutputFolder "$run-Links.csv"
$coverageCsv = Join-Path $OutputFolder "$run-Coverage.csv"
$errorsCsv = Join-Path $OutputFolder "$run-Errors.csv"
'SiteUrl,ListId,ItemId,ItemPath,ItemKind,LinkId,Scope,LinkType,ApprovedForRemoval' | Set-Content -LiteralPath $linksCsv -Encoding utf8
'SiteUrl,ListId,Library,Status,ItemsSeen,ItemsChecked,LinkRows,Errors' | Set-Content -LiteralPath $coverageCsv -Encoding utf8
'SiteUrl,ListId,ItemId,Stage,ErrorType' | Set-Content -LiteralPath $errorsCsv -Encoding utf8
function Write-AuditError($Site, $List, $Item, $Stage, $Record) {
    [pscustomobject]@{SiteUrl=$Site;ListId=$List;ItemId=$Item;Stage=$Stage;ErrorType=$Record.Exception.GetType().Name} |
        Export-Csv -LiteralPath $errorsCsv -Append -NoTypeInformation
    Write-Warning "$Stage failed: site=$Site list=$List item=$Item. Inspect the audit coverage."
}
function Write-Coverage($Site, $List, $Title, $Status, $Seen, $Checked, $Links, $Failures) {
    [pscustomobject]@{SiteUrl=$Site;ListId=$List;Library=$Title;Status=$Status;ItemsSeen=$Seen;ItemsChecked=$Checked;LinkRows=$Links;Errors=$Failures} |
        Export-Csv -LiteralPath $coverageCsv -Append -NoTypeInformation
}
$incomplete = 0
foreach ($site in $sites) {
    Write-Host "Scanning $site"
    try {
        $c = Open-Site $site
        $libs = @(Get-PnPList -Includes Hidden,BaseType -Connection $c | Where-Object {
            !$_.Hidden -and $_.BaseType -eq 'DocumentLibrary' -and (!$LibraryTitle -or $_.Title -eq $LibraryTitle)
        })
    } catch {
        Write-AuditError $site '' '' 'ConnectOrList' $_
        Write-Coverage $site '' '' 'Failed' 0 0 0 1
        $incomplete++
        continue
    }
    if (!$libs.Count) {
        Write-Coverage $site '' '' 'NoMatchingLibraries' 0 0 0 0
        $incomplete++
    }
    foreach ($lib in $libs) {
        $seen = $checked = $found = $failed = 0
        Write-Host "  Library: $($lib.Title)"
        try {
            Get-PnPListItem -List $lib.Id -PageSize 500 -Fields 'FileRef','FSObjType' -Connection $c | ForEach-Object {
                $item = $_
                $seen++
                $path = [string]$item['FileRef']
                try {
                    if (!$path.StartsWith('/') -or $null -eq $item['FSObjType']) { throw 'Missing item metadata.' }
                    $kind = if ([int]$item['FSObjType'] -eq 1) { 'Folder' } else { 'File' }
                    $live = @(Get-ItemLinks $c $path $kind)
                    foreach ($p in $live) {
                        $scope = Get-LinkAudience $p
                        $type = Get-LinkType $p
                        if ($p -and (!$scope -or !$type)) { throw 'Sharing link has no readable scope or type.' }
                        if ($scope -notin 'anonymous','organization') { continue }
                        if ([string]::IsNullOrWhiteSpace([string]$p.Id)) { throw 'Sharing link has no ID.' }
                        [pscustomobject]@{SiteUrl=$site;ListId=$lib.Id;ItemId=$item.Id;ItemPath=$path;ItemKind=$kind;LinkId=[string]$p.Id;Scope=$scope;LinkType=$type;ApprovedForRemoval='FALSE'} |
                            Export-Csv -LiteralPath $linksCsv -Append -NoTypeInformation
                        $found++
                    }
                    $checked++
                } catch { $failed++; Write-AuditError $site $lib.Id $item.Id 'ReadItemLinks' $_ }
                if ($seen % 100 -eq 0) { Write-Host "    Seen $seen; checked $checked; link rows $found; errors $failed" }
            }
        } catch { $failed++; Write-AuditError $site $lib.Id '' 'EnumerateItems' $_ }
        $status = 'Complete'
        if ($failed) { $status = 'Incomplete'; $incomplete++ }
        elseif (!$seen -and $lib.ItemCount -gt 0) { $status = 'UnexpectedEmpty'; $incomplete++ }
        Write-Coverage $site $lib.Id $lib.Title $status $seen $checked $found $failed
    }
}
Write-Host "Links: $linksCsv"
Write-Host "Coverage: $coverageCsv"
Write-Host "Errors: $errorsCsv"
if ($incomplete) { throw 'Audit coverage is incomplete or requires review. A zero-link result is not a clean bill of health.' }
