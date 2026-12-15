#Requires -Version 7.4
<#
.SYNOPSIS
Preview or publish all modern pages on the sites in the array below.
.DESCRIPTION
Edit dstSiteURLs, then run this file. Plan is the default. Use -Mode Publish
after reviewing the preview. The tenant selects the configured client ID.
Persisted sign-in is enabled by default; use -PersistLogin:$false to opt out
of creating a new persisted login (this does not clear an existing PnP cache).
SiteUrl can also supply an array from a calling script instead of editing this file.
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
param(
    [ValidateSet('Plan','Publish')][string]$Mode='Plan',
    [Alias('dstSiteURLs')][string[]]$SiteUrl,
    [switch]$DryRun,
    [switch]$PersistLogin=$true,
    [string]$ReportDirectory=(Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'PulsePagePublishing\Reports'),
    [switch]$PassThru
)

# EDIT THIS ARRAY: include the sites whose pages are ready for publication.
# The test site is supplied for the current demonstration.
$dstSiteURLs=@(
    'https://example.sharepoint.com/sites/sample-d414004d'
    # 'https://example.sharepoint.com/sites/sample-63c65f5e'
)

$ErrorActionPreference='Stop'
Set-StrictMode -Version Latest
if ($PSBoundParameters.ContainsKey('SiteUrl')) { $dstSiteURLs=$SiteUrl }
if (-not $dstSiteURLs -or $dstSiteURLs.Count -eq 0) { throw 'Add at least one site URL to dstSiteURLs.' }

# Application IDs from the existing migration and batch configuration scripts.
$tenantClientIds=@{
    'legacy-d430274b.example.org'='9bc3ab49-b65d-410a-85ad-de819febfddc'
    'legacy-af7ad366.example.org'='8d03328a-0763-4912-a3c8-e0e110015be0'
}
$tenantHost=$null
foreach ($value in $dstSiteURLs) {
    $uri=$null
    if (-not [uri]::TryCreate($value, [UriKind]::Absolute, [ref]$uri) -or $uri.Scheme -ne 'https' -or
        -not $uri.IsDefaultPort -or $uri.UserInfo -or $uri.Query -or $uri.Fragment -or
        $uri.AbsolutePath -match '(?i)/SitePages(?:/|$)|\.aspx$') {
        throw "Supply a full HTTPS site URL, such as https://example.sharepoint.com/sites/sample-5f303303 '$value'."
    }
    if (-not $tenantClientIds.ContainsKey($uri.Host)) {
        throw "No client ID is configured for '$($uri.Host)'. Use Publish-FhPages.ps1 with an explicit ClientId for another tenant."
    }
    if ($tenantHost -and $uri.Host -ne $tenantHost) { throw 'Run test and production site arrays separately; the array contains different tenants.' }
    $tenantHost=$uri.Host
}

$options=@{
    SiteUrl=$dstSiteURLs
    ClientId=$tenantClientIds[$tenantHost]
    Mode=$Mode
    DryRun=[bool]$DryRun
    PersistLogin=[bool]$PersistLogin
    ReportDirectory=$ReportDirectory
    PassThru=[bool]$PassThru
}
if ($WhatIfPreference) { $options.WhatIf=$true }
if ($PSBoundParameters.ContainsKey('Confirm')) { $options.Confirm=$PSBoundParameters['Confirm'] }
Write-Host "Tenant: $tenantHost | Sites: $($dstSiteURLs.Count) | Scope: all modern pages"
& (Join-Path $PSScriptRoot 'Publish-FhPages.ps1') @options
