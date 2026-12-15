#Requires -Version 7.4
<#
.SYNOPSIS
Removes the PageMigrator source-page link and publishes modern pages.
.DESCRIPTION
Plan is the default. Use SiteUrl (alias dstSiteURLs) for an explicit array,
SiteListPath for a CSV with a SiteUrl column, HubSiteUrl for hub discovery,
or Connection for one existing PnP connection. Supply exactly one selector.
DryRun and WhatIf always prevent SharePoint writes. Reports are still written.
PersistLogin opts in to PnP's local token cache for sign-in reuse across sessions.
The source web-part inventory is preserved. Reports default to the current
user's local application-data folder, so shared scripts need only read access.
Templates, classic pages, locked/checked-out pages, approval libraries,
checkout-required libraries and scheduled pages are reported without changes.
.EXAMPLE
.\Publish-FhPages.ps1 -SiteUrl $dstSiteURLs -DryRun
.EXAMPLE
.\Publish-FhPages.ps1 -SiteUrl $dstSiteURLs -Mode Publish
.EXAMPLE
.\Publish-FhPages.ps1 -Connection $conn -PageName 'privacy_Default.aspx' -Mode Plan
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
param(
    [Alias('dstSiteURLs')][string[]]$SiteUrl,
    [string]$SiteListPath,
    [string]$HubSiteUrl,
    [switch]$IncludeHubSite,
    [string[]]$ExcludeSiteUrl,
    $Connection,
    [guid]$ClientId='ec318d33-5d9e-5cc5-931d-0962596087e7',
    [ValidateSet('Interactive','DeviceLogin')][string]$Authentication='Interactive',
    [switch]$PersistLogin,
    [ValidateSet('Plan','Publish')][string]$Mode='Plan',
    [switch]$DryRun,
    [string[]]$PageName,
    [string]$ReportDirectory=(Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'PulsePagePublishing\Reports'),
    [switch]$PassThru
)
$ErrorActionPreference='Stop'
Import-Module PnP.PowerShell -MinimumVersion 3.2.0 -ErrorAction Stop
Import-Module (Join-Path $PSScriptRoot 'PagePublishing.psm1') -Force -ErrorAction Stop
$options=@{}
foreach ($name in $PSBoundParameters.Keys) { if ($name -ne 'PassThru') { $options[$name]=$PSBoundParameters[$name] } }
$summary=Invoke-FhPagePublishing @options
Write-Host "`n$($summary.Mode): $($summary.PageCount) pages; $($summary.WouldPublish) would publish; $($summary.Published) published; $($summary.AlreadyPublished) already published; $($summary.SkippedTemplates) templates skipped; $($summary.Blocked) blocked; $($summary.Failures) failures."
Write-Host "Reports: $($summary.ReportDirectory)"
if ($PassThru) { $summary }
if ($summary.Failures -gt 0 -or $summary.Blocked -gt 0) { throw "Run finished with $($summary.Blocked) blocked pages and $($summary.Failures) failures. Reasons are shown above and in $($summary.ReportDirectory)." }
