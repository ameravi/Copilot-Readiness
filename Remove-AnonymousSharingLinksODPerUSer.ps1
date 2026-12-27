#Requires -Modules PnP.PowerShell

<#
.SYNOPSIS
    Removes approved anonymous OneDrive sharing links.

.DESCRIPTION
    Imports an administrator-specified CSV containing anonymous
    sharing links identified by the sharing link audit script.

    Validates each link before removal, confirms that the link
    scope is Anonymous, removes the specific link, and verifies
    that the link is no longer returned.

    Defaults to dry-run mode.

.EXAMPLE
    .\Remove-AnonymousSharingLinks.ps1

    Performs a dry run without removing any links.

.EXAMPLE
    .\Remove-AnonymousSharingLinks.ps1 -MaxLinks 5

    Performs a dry run against five links.

.EXAMPLE
    .\Remove-AnonymousSharingLinks.ps1 -Execute -MaxLinks 1

    Removes one anonymous link for testing.

.EXAMPLE
    .\Remove-AnonymousSharingLinks.ps1 -Execute

    Removes all validated anonymous links in the configured CSV.
#>

param(
    [switch]$Execute,

    [ValidateRange(1, 2147483647)]
    [int]$MaxLinks = 2147483647
)

# ============================================================
# ADMINISTRATOR CONFIGURATION
# ============================================================

# Authentication

$Tenant = '<TENANT>'
$ClientId = '<Application ID in App Registration>'
$Thumbprint = '<Certificate Thumbprint>'

# Target OneDrive

$SiteUrl = '<USER ONEDRIVE SITE URL'
$AllowedPath = '/personal/<USER ONEDRIVE>/Documents/'
$UserName = '<First Name LastName of user>'

# Input CSV - Update with the reviewed audit report filename

$InputCsv = 'C:\Bizco\PowerShell\Reports\SharingLinks\Tiffany-Melton-AnonymousLinks-YYYYMMDD-HHMMSS.csv'

# Output directory

$OutputFolder = '<PATH TO REPORT DIRECTORY>'

# ============================================================
# END ADMINISTRATOR CONFIGURATION
# ============================================================

$ErrorActionPreference = 'Stop'

# ============================================================
# INITIALIZATION
# ============================================================

Import-Module PnP.PowerShell

$Timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'

if ($Execute) {
    $Mode = 'Execute'
}
else {
    $Mode = 'DryRun'
}

$LogFileName = '{0}-Remediation-{1}-{2}.csv' -f $UserName, $Mode, $Timestamp
$LogCsv = Join-Path -Path $OutputFolder -ChildPath $LogFileName

$Results = @()

$Connected = $false
$Checked = 0
$Total = 0
$RemovedCount = 0
$FailedCount = 0
$SkippedCount = 0
$AbsentCount = 0
$WouldRemoveCount = 0
$StartTime = Get-Date

# ============================================================
# FUNCTION: RETRIEVE CURRENT SHARING LINKS
# ============================================================

function Get-CurrentSharingLinks {

    param(
        [string]$ItemPath,
        [string]$ItemType
    )

    if ($ItemType -eq 'Folder') {

        $Parameters = @{
            Folder      = $ItemPath
            ErrorAction = 'Stop'
        }

        Get-PnPFolderSharingLink @Parameters

    }
    elseif ($ItemType -eq 'File') {

        $Parameters = @{
            Identity    = $ItemPath
            ErrorAction = 'Stop'
        }

        Get-PnPFileSharingLink @Parameters

    }
    else {

        throw ('Unsupported item type: {0}' -f $ItemType)

    }
}

# ============================================================
# MAIN SCRIPT
# ============================================================

try {

    # ========================================================
    # VALIDATE ADMINISTRATOR CONFIGURATION
    # ========================================================

    Write-Host ''
    Write-Host 'Validating administrator configuration...' -ForegroundColor Cyan

    if ([string]::IsNullOrWhiteSpace($InputCsv)) {

        throw 'Input CSV has not been configured.'

    }

    if (-not (Test-Path -LiteralPath $InputCsv -PathType Leaf)) {

        throw ('Input CSV not found: {0}' -f $InputCsv)

    }

    $DirectoryParameters = @{
        Path     = $OutputFolder
        ItemType = 'Directory'
        Force    = $true
    }

    New-Item @DirectoryParameters | Out-Null

    Write-Host 'Configuration validated.' -ForegroundColor Green

    # ========================================================
    # IMPORT CSV
    # ========================================================

    Write-Host ''
    Write-Host 'Importing anonymous sharing links...' -ForegroundColor Cyan
    Write-Host $InputCsv

    $Rows = @(Import-Csv -LiteralPath $InputCsv)

    if ($Rows.Count -eq 0) {

        Write-Host 'The CSV contains no sharing links.' -ForegroundColor Green
        return

    }

    # ========================================================
    # VALIDATE CSV COLUMNS
    # ========================================================

    $RequiredColumns = @(
        'SiteUrl'
        'ItemName'
        'ItemPath'
        'ItemType'
        'LinkId'
        'LinkScope'
        'LinkType'
        'Permission'
    )

    foreach ($Column in $RequiredColumns) {

        if ($Column -notin $Rows[0].PSObject.Properties.Name) {

            throw ('Required CSV column missing: {0}' -f $Column)

        }
    }

    # ========================================================
    # FILTER ANONYMOUS LINKS
    # ========================================================

    $Links = @(
        $Rows |
        Where-Object {
            $_.LinkScope -eq 'Anonymous'
        } |
        Sort-Object ItemPath, LinkId -Unique |
        Select-Object -First $MaxLinks
    )

    $Total = $Links.Count

    if ($Total -eq 0) {

        Write-Host 'No anonymous sharing links were found in the CSV.' -ForegroundColor Green
        return

    }

    # ========================================================
    # DISPLAY EXECUTION CONFIGURATION
    # ========================================================

    Write-Host ''
    Write-Host '==================================================' -ForegroundColor Cyan
    Write-Host '       ANONYMOUS SHARING LINK REMEDIATION' -ForegroundColor Cyan
    Write-Host '==================================================' -ForegroundColor Cyan

    Write-Host ('User:              {0}' -f $UserName)
    Write-Host ('Site:              {0}' -f $SiteUrl)
    Write-Host ('Mode:              {0}' -f $Mode)
    Write-Host ('CSV records:       {0}' -f $Rows.Count)
    Write-Host ('Links selected:    {0}' -f $Total)
    Write-Host ('Input CSV:         {0}' -f $InputCsv)
    Write-Host ('Remediation log:   {0}' -f $LogCsv)

    if (-not $Execute) {

        Write-Host ''
        Write-Host 'DRY RUN - No sharing links will be removed.' -ForegroundColor Yellow

    }
    else {

        Write-Host ''
        Write-Host 'LIVE MODE - Anonymous sharing links will be removed.' -ForegroundColor Red
        Write-Host 'Only validated anonymous sharing links will be targeted.' -ForegroundColor Yellow

        $Confirmation = Read-Host 'Type REMOVE to continue'

        if ($Confirmation -cne 'REMOVE') {

            Write-Warning 'Removal cancelled.'
            return

        }
    }

    # ========================================================
    # CONNECT TO ONEDRIVE
    # ========================================================

    Write-Host ''
    Write-Host 'Connecting to OneDrive...' -ForegroundColor Cyan

    $ConnectionParameters = @{
        Url         = $SiteUrl
        Tenant      = $Tenant
        ClientId    = $ClientId
        Thumbprint  = $Thumbprint
        ErrorAction = 'Stop'
    }

    Connect-PnPOnline @ConnectionParameters

    $Connected = $true

    $Web = Get-PnPWeb -ErrorAction Stop

    if ($Web.Url.TrimEnd('/') -ne $SiteUrl.TrimEnd('/')) {

        throw 'Connected site does not match the configured target site.'

    }

    Write-Host ('Connected successfully: {0}' -f $Web.Title) -ForegroundColor Green

    # ========================================================
    # PROCESS ANONYMOUS SHARING LINKS
    # ========================================================

    foreach ($Row in $Links) {

        $Checked++

        $ItemPath = [string]$Row.ItemPath
        $ItemType = [string]$Row.ItemType
        $LinkId = [string]$Row.LinkId

        $Status = 'Pending'
        $Message = ''
        $CurrentScope = ''
        $RemovalAttempted = $false

        $PercentComplete = [math]::Round(
            ($Checked / $Total) * 100, 2
        )

        $ProgressStatus = '{0} of {1} | Removed: {2} | Failed: {3} | Absent: {4} | Would Remove: {5}' -f $Checked, $Total, $RemovedCount, $FailedCount, $AbsentCount, $WouldRemoveCount

        $ProgressParameters = @{
            Activity         = 'Processing anonymous sharing links'
            Status           = $ProgressStatus
            CurrentOperation = $ItemPath
            PercentComplete  = $PercentComplete
        }

        Write-Progress @ProgressParameters

        Write-Host ''
        Write-Host ('[{0}/{1}] [{2}] {3}' -f $Checked, $Total, $ItemType, $ItemPath) -ForegroundColor Cyan

        try {

            # =================================================
            # VALIDATE TARGET SITE
            # =================================================

            if ([string]::IsNullOrWhiteSpace($Row.SiteUrl)) {

                throw 'Site URL is missing from CSV record.'

            }

            if ($Row.SiteUrl.TrimEnd('/') -ne $SiteUrl.TrimEnd('/')) {

                throw 'CSV record references a different site.'

            }

            # =================================================
            # VALIDATE TARGET ITEM
            # =================================================

            if ([string]::IsNullOrWhiteSpace($ItemPath)) {

                throw 'Item path is missing.'

            }

            if (-not $ItemPath.StartsWith(
                $AllowedPath,
                [System.StringComparison]::OrdinalIgnoreCase
            )) {

                throw 'Item path is outside the permitted OneDrive library.'

            }

            if ($ItemPath -match '(^|/)\.\.?(/|$)') {

                throw 'Item path contains an invalid relative path segment.'

            }

            if ($ItemType -notin @('File', 'Folder')) {

                throw ('Unsupported item type: {0}' -f $ItemType)

            }

            # =================================================
            # VALIDATE SHARING LINK ID
            # =================================================

            if ([string]::IsNullOrWhiteSpace($LinkId)) {

                throw 'Sharing link ID is missing.'

            }

            # =================================================
            # RETRIEVE CURRENT SHARING LINKS
            # =================================================

            Write-Host '  Retrieving current sharing links...' -ForegroundColor Gray

            $CurrentLinks = @(
                Get-CurrentSharingLinks -ItemPath $ItemPath -ItemType $ItemType
            )

            $MatchingLinks = @(
                $CurrentLinks |
                Where-Object {
                    [string]$_.Id -ceq $LinkId
                }
            )

            # =================================================
            # CONFIRM LINK EXISTS
            # =================================================

            if ($MatchingLinks.Count -eq 0) {

                $Status = 'AlreadyAbsent'
                $Message = 'Link was not returned by current retrieval.'

                $AbsentCount++

                Write-Host '  Link already absent from retrieval results.' -ForegroundColor DarkGray

            }
            elseif ($MatchingLinks.Count -ne 1) {

                throw 'Unable to uniquely identify the sharing link.'

            }
            else {

                $CurrentLink = $MatchingLinks[0]
                $CurrentScope = [string]$CurrentLink.Link.Scope

                # =============================================
                # VALIDATE ANONYMOUS SCOPE
                # =============================================

                if ($CurrentScope -ne 'Anonymous') {

                    $Status = 'Skipped'
                    $Message = 'Current link scope is not Anonymous.'

                    $SkippedCount++

                    Write-Warning 'Skipping non-anonymous sharing link.'

                }
                elseif (-not $Execute) {

                    # =========================================
                    # DRY RUN
                    # =========================================

                    $Status = 'WouldRemove'
                    $Message = 'Anonymous sharing link validated.'

                    $WouldRemoveCount++

                    Write-Host ('  WOULD REMOVE: {0}' -f $LinkId) -ForegroundColor Yellow

                }
                else {

                    # =========================================
                    # REMOVE ANONYMOUS SHARING LINK
                    # =========================================

                    $RemovalAttempted = $true

                    Write-Host '  Removing anonymous sharing link...' -ForegroundColor Yellow

                    if ($ItemType -eq 'Folder') {

                        $RemoveParameters = @{
                            Folder      = $ItemPath
                            Identity    = $LinkId
                            Force       = $true
                            ErrorAction = 'Stop'
                        }

                        Remove-PnPFolderSharingLink @RemoveParameters

                    }
                    else {

                        $RemoveParameters = @{
                            FileUrl     = $ItemPath
                            Identity    = $LinkId
                            Force       = $true
                            ErrorAction = 'Stop'
                        }

                        Remove-PnPFileSharingLink @RemoveParameters

                    }

                    # =========================================
                    # VERIFY REMOVAL
                    # =========================================

                    Write-Host '  Verifying removal...' -ForegroundColor Gray

                    $RemainingLinks = @(
                        Get-CurrentSharingLinks -ItemPath $ItemPath -ItemType $ItemType
                    )

                    $StillExists = @(
                        $RemainingLinks |
                        Where-Object {
                            [string]$_.Id -ceq $LinkId
                        }
                    )

                    if ($StillExists.Count -eq 0) {

                        $Status = 'Removed'
                        $Message = 'Removal verified by PnP sharing-link retrieval.'

                        $RemovedCount++

                        Write-Host '  REMOVED AND VERIFIED' -ForegroundColor Green

                    }
                    else {

                        $Status = 'VerificationFailed'
                        $Message = 'Sharing link still returned after removal.'

                        $FailedCount++

                        Write-Warning $Message

                    }
                }
            }
        }
        catch {

            if ($RemovalAttempted) {

                $Status = 'RemovalUnverified'

            }
            else {

                $Status = 'Failed'

            }

            $Message = $_.Exception.Message

            $FailedCount++

            Write-Warning $Message

        }
        finally {

            # =================================================
            # RECORD REMEDIATION RESULT
            # =================================================

            $Result = [PSCustomObject]@{
                UserName         = $UserName
                SiteUrl          = $SiteUrl
                ItemName         = $Row.ItemName
                ItemPath         = $ItemPath
                ItemType         = $ItemType
                LinkId           = $LinkId
                OriginalScope    = $Row.LinkScope
                CurrentScope     = $CurrentScope
                LinkType         = $Row.LinkType
                Permission       = $Row.Permission
                Mode             = $Mode
                RemovalAttempted = $RemovalAttempted
                Status           = $Status
                Message          = $Message
                ProcessedDate    = Get-Date
            }

            $Results += $Result

            # Save each result immediately.

            $ExportParameters = @{
                Path              = $LogCsv
                Append            = $true
                NoTypeInformation = $true
                Encoding          = 'UTF8'
                ErrorAction       = 'Stop'
            }

            $Result | Export-Csv @ExportParameters

        }
    }
}
catch {

    Write-Host ''
    Write-Host 'FATAL ERROR' -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red

    throw

}
finally {

    # ========================================================
    # COMPLETE PROGRESS INDICATOR
    # ========================================================

    Write-Progress -Activity 'Processing anonymous sharing links' -Completed

    # ========================================================
    # DISCONNECT FROM ONEDRIVE
    # ========================================================

    if ($Connected) {

        Disconnect-PnPOnline -ErrorAction SilentlyContinue

        Write-Host ''
        Write-Host 'Disconnected from SharePoint.' -ForegroundColor Cyan

    }

    # ========================================================
    # DISPLAY FINAL SUMMARY
    # ========================================================

    $Duration = (Get-Date) - $StartTime

    Write-Host ''
    Write-Host '==================================================' -ForegroundColor Cyan
    Write-Host '              REMEDIATION SUMMARY' -ForegroundColor Cyan
    Write-Host '==================================================' -ForegroundColor Cyan

    Write-Host ('User:                  {0}' -f $UserName)
    Write-Host ('Mode:                  {0}' -f $Mode)
    Write-Host ('Links selected:        {0}' -f $Total)
    Write-Host ('Links processed:       {0}' -f $Checked)
    Write-Host ('Results recorded:      {0}' -f $Results.Count)

    Write-Host ('Successfully removed:  {0}' -f $RemovedCount) -ForegroundColor Green

    Write-Host ('Already absent:        {0}' -f $AbsentCount)

    Write-Host ('Skipped:               {0}' -f $SkippedCount)

    Write-Host ('Would remove:          {0}' -f $WouldRemoveCount) -ForegroundColor Yellow

    Write-Host ('Failed or unverified:  {0}' -f $FailedCount) -ForegroundColor Red

    Write-Host ('Duration:              {0}' -f $Duration.ToString('hh\:mm\:ss'))

    if ($Results.Count -gt 0) {

        Write-Host ''
        Write-Host 'Results by status:' -ForegroundColor Cyan

        $Results |
            Group-Object Status |
            Select-Object Name, Count |
            Format-Table -AutoSize

    }

    if (Test-Path -LiteralPath $LogCsv) {

        Write-Host ''
        Write-Host 'Remediation log:' -ForegroundColor Cyan
        Write-Host $LogCsv

    }

    if ($Results.Count -lt $Total) {

        Write-Warning 'Not all selected links were processed.'

    }

    if ($FailedCount -gt 0) {

        Write-Warning 'Some removals failed or could not be verified. Review the remediation log.'

    }

    if (-not $Execute) {

        Write-Host ''
        Write-Host 'DRY RUN ENDED - No sharing links were removed.' -ForegroundColor Yellow

    }
}
