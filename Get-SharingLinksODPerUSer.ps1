#Requires -Modules PnP.PowerShell

<#
.SYNOPSIS
    Audits OneDrive sharing links.

.DESCRIPTION
    Enumerates all files and folders within a OneDrive Documents
    library and retrieves existing sharing links.

    Exports all sharing links, anonymous sharing links,
    and failed item checks to separate CSV reports.

    This script is read-only and does not remove sharing links.

.EXAMPLE
    .\Audit-SharingLinks.ps1
#>

# ============================================================
# Authentication and Configuration
# ============================================================

$Tenant = "<CUSTOMER DOMAIN>"
$ClientId = "<CUSTOMER APP REGISTRATION ID>"
$Thumbprint = "<CERTIFICATE THUMBPRINT>"

$SiteUrl = "<USER ONEDRIVE URL>"

$UserName = "<USER FIRSTNAME-LASTNAME>"

$OutputFolder = "C:\Bizco\PowerShell\Reports\JonathanReyes_SharingLinks"

$Timestamp = Get-Date -Format "yyyyMMdd-HHmmss"

$AllLinksCsv = Join-Path $OutputFolder "$UserName-AllLinks-$Timestamp.csv"
$AnonymousCsv = Join-Path $OutputFolder "$UserName-AnonymousLinks-$Timestamp.csv"
$ErrorsCsv = Join-Path $OutputFolder "$UserName-Errors-$Timestamp.csv"

$ErrorActionPreference = "Stop"

# ============================================================
# Initialization
# ============================================================

Import-Module PnP.PowerShell

$Results = [System.Collections.Generic.List[object]]::new()
$FailedItems = [System.Collections.Generic.List[object]]::new()

$Checked = 0
$Successful = 0
$AnonymousCount = 0
$TotalItems = 0
$StartTime = Get-Date
$Connected = $false
$ScanCompleted = $false

New-Item `
    -Path $OutputFolder `
    -ItemType Directory `
    -Force | Out-Null

# ============================================================
# Connect to OneDrive
# ============================================================

try {

    Write-Host "`nConnecting to OneDrive..." -ForegroundColor Cyan

    Connect-PnPOnline `
        -Url $SiteUrl `
        -Tenant $Tenant `
        -ClientId $ClientId `
        -Thumbprint $Thumbprint

    $Connected = $true

    $Web = Get-PnPWeb

    Write-Host "Connected successfully: $($Web.Title)" `
        -ForegroundColor Green

    # ========================================================
    # Retrieve Documents Library
    # ========================================================

    Write-Host "`nRetrieving Documents library..." `
        -ForegroundColor Cyan

    $Library = Get-PnPList -Identity "Documents"

    Write-Host "Retrieving all files and folders..." `
        -ForegroundColor Cyan

    $Items = @(Get-PnPListItem `
        -List $Library.Id `
        -PageSize 500 `
        -Fields "FileLeafRef", "FileRef", "FSObjType")

    $Files = @($Items | Where-Object {
        $_["FSObjType"] -eq 0
    })

    $Folders = @($Items | Where-Object {
        $_["FSObjType"] -eq 1
    })

    $TotalItems = $Items.Count

    Write-Host "`nLibrary Inventory" -ForegroundColor Cyan
    Write-Host "----------------------------------------"
    Write-Host "Total items:   $TotalItems"
    Write-Host "Total files:   $($Files.Count)"
    Write-Host "Total folders: $($Folders.Count)"

    # ========================================================
    # Scan All Files and Folders
    # ========================================================

    Write-Host "`nBeginning full sharing-link audit..." `
        -ForegroundColor Cyan

    foreach ($Item in $Items) {

        $Checked++

        $ItemPath = $Item["FileRef"]
        $ItemName = $Item["FileLeafRef"]
        $IsFolder = $Item["FSObjType"] -eq 1

        $ItemType = if ($IsFolder) {
            "Folder"
        }
        else {
            "File"
        }

        $PercentComplete = [math]::Round(
            ($Checked / $TotalItems) * 100, 2
        )

        Write-Progress `
            -Activity "Auditing OneDrive sharing links" `
            -Status "$Checked of $TotalItems | Links: $($Results.Count) | Anonymous: $AnonymousCount | Errors: $($FailedItems.Count)" `
            -CurrentOperation $ItemPath `
            -PercentComplete $PercentComplete

        Write-Host "[$Checked/$TotalItems] [$ItemType] $ItemPath" `
            -ForegroundColor Gray

        try {

            # Retrieve folder or file sharing links
            if ($IsFolder) {

                $Links = @(Get-PnPFolderSharingLink `
                    -Folder $ItemPath `
                    -ErrorAction Stop)

            }
            else {

                $Links = @(Get-PnPFileSharingLink `
                    -Identity $ItemPath `
                    -ErrorAction Stop)

            }

            foreach ($Link in $Links) {

                if ($null -eq $Link) {
                    continue
                }

                # Extract individual properties rather than
                # serializing the entire PnP object.

                $LinkScope = [string]$Link.Link.Scope
                $LinkType = [string]$Link.Link.Type
                $Permission = $Link.Roles -join ", "

                $IsAnonymous = $LinkScope -eq "Anonymous"

                $Results.Add([PSCustomObject]@{
                    UserName      = $UserName
                    SiteUrl       = $SiteUrl
                    Library       = $Library.Title
                    ListItemId    = $Item.Id
                    ItemName      = $ItemName
                    ItemType      = $ItemType
                    ItemPath      = $ItemPath
                    LinkId        = $Link.Id
                    LinkType      = $LinkType
                    LinkScope     = $LinkScope
                    Permission    = $Permission
                    Expiration    = $Link.ExpirationDateTime
                    IsAnonymous   = $IsAnonymous
                    AuditDate     = Get-Date
                })

                if ($IsAnonymous) {

                    $AnonymousCount++

                    Write-Host "  ANONYMOUS LINK FOUND - $Permission" `
                        -ForegroundColor Yellow

                }
                else {

                    Write-Host "  Sharing link found - $LinkScope / $Permission" `
                        -ForegroundColor Green

                }
            }

            $Successful++

        }
        catch {

            $ErrorMessage = $_.Exception.Message

            Write-Warning "Failed: $ItemPath"
            Write-Warning $ErrorMessage

            $FailedItems.Add([PSCustomObject]@{
                UserName   = $UserName
                SiteUrl    = $SiteUrl
                ListItemId = $Item.Id
                ItemName   = $ItemName
                ItemType   = $ItemType
                ItemPath   = $ItemPath
                Error      = $ErrorMessage
                AuditDate  = Get-Date
            })
        }
    }

    $ScanCompleted = $true

}
catch {

    Write-Host "`nFatal error:" -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red

}
finally {

    Write-Progress `
        -Activity "Auditing OneDrive sharing links" `
        -Completed

    # ========================================================
    # Export Reports
    # ========================================================

    Write-Host "`nExporting audit reports..." -ForegroundColor Cyan

    $AnonymousLinks = @($Results | Where-Object {
        $_.IsAnonymous -eq $true
    })

    try {

        $Results | Export-Csv `
            -Path $AllLinksCsv `
            -NoTypeInformation `
            -Encoding UTF8

        $AnonymousLinks | Export-Csv `
            -Path $AnonymousCsv `
            -NoTypeInformation `
            -Encoding UTF8

        $FailedItems | Export-Csv `
            -Path $ErrorsCsv `
            -NoTypeInformation `
            -Encoding UTF8

        Write-Host "Reports exported successfully." `
            -ForegroundColor Green

    }
    catch {

        Write-Warning "Report export failed: $($_.Exception.Message)"

    }

    # ========================================================
    # Display Summary
    # ========================================================

    $EndTime = Get-Date
    $Duration = $EndTime - $StartTime

    Write-Host "`n==================================================" `
        -ForegroundColor Cyan

    Write-Host "           ONEDRIVE SHARING LINK SUMMARY" `
        -ForegroundColor Cyan

    Write-Host "==================================================" `
        -ForegroundColor Cyan

    Write-Host "User:                  $UserName"
    Write-Host "Scan completed:        $ScanCompleted"
    Write-Host "Total library items:   $TotalItems"
    Write-Host "Items checked:         $Checked"
    Write-Host "Successful checks:     $Successful"
    Write-Host "Items with errors:     $($FailedItems.Count)"
    Write-Host "Total sharing links:   $($Results.Count)"

    Write-Host "Anonymous links:       $($AnonymousLinks.Count)" `
        -ForegroundColor Yellow

    Write-Host "Anonymous edit links:  $(@($AnonymousLinks | Where-Object { $_.LinkType -eq 'Edit' }).Count)" `
        -ForegroundColor Yellow

    Write-Host "Anonymous view links:  $(@($AnonymousLinks | Where-Object { $_.LinkType -eq 'View' }).Count)"

    Write-Host "Duration:              $($Duration.ToString('hh\:mm\:ss'))"

    if (-not $ScanCompleted -or $FailedItems.Count -gt 0) {

        Write-Warning "Audit coverage is incomplete. Review errors before remediation."

    }

    Write-Host "`nReports:" -ForegroundColor Cyan
    Write-Host "All links:       $AllLinksCsv"
    Write-Host "Anonymous links: $AnonymousCsv"
    Write-Host "Failed items:    $ErrorsCsv"

    # ========================================================
    # Disconnect
    # ========================================================

    if ($Connected) {

        Disconnect-PnPOnline -ErrorAction SilentlyContinue

        Write-Host "`nDisconnected from SharePoint." `
            -ForegroundColor Cyan

    }
}
