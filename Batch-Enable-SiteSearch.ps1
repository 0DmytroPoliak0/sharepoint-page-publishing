#Requires -Version 7.4
<#
.SYNOPSIS
Allows the supplied SharePoint sites to appear in search results.
.EXAMPLE
.\Batch-Enable-SiteSearch.ps1 -SiteUrl $sites
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [Alias('dstSiteURLs')]
    [string[]]$SiteUrl,

    [switch]$PersistLogin = $true,

    [string]$ReportDirectory = (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'PulsePagePublishing\Reports')
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

# Use the same migration app registrations as Batch-Publish-Pages.ps1.
$tenantClientIds = @{
    'legacy-d430274b.example.org' = '9bc3ab49-b65d-410a-85ad-de819febfddc'
    'legacy-af7ad366.example.org' = '8d03328a-0763-4912-a3c8-e0e110015be0'
}

$tenantHost = $null
$seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$sites = @(foreach ($value in $SiteUrl) {
    $uri = $null
    if (-not [uri]::TryCreate($value, [UriKind]::Absolute, [ref]$uri) -or $uri.Scheme -ne 'https' -or
        -not $uri.IsDefaultPort -or $uri.UserInfo -or $uri.Query -or $uri.Fragment -or
        $uri.AbsolutePath -match '(?i)/SitePages(?:/|$)|\.aspx$' -or -not $tenantClientIds.ContainsKey($uri.Host)) {
        throw "Supply a full HTTPS HealthBC or FH TEST SharePoint site URL: '$value'."
    }
    if ($tenantHost -and $uri.Host -ne $tenantHost) {
        throw 'Run TEST and production site arrays separately.'
    }
    $tenantHost = $uri.Host
    $url = $uri.AbsoluteUri.TrimEnd('/')
    if ($seen.Add($url)) { $url }
})

Import-Module PnP.PowerShell -MinimumVersion 3.2.0

$runId = 'Search-{0}-{1}' -f (Get-Date -Format 'yyyyMMdd-HHmmss'), [guid]::NewGuid().ToString('N').Substring(0, 8)
$runPath = Join-Path ([IO.Path]::GetFullPath($ReportDirectory)) $runId
$null = New-Item -ItemType Directory -Path $runPath -Force
$reportPath = Join-Path $runPath 'SearchSites.csv'
Write-Host "Tenant: $tenantHost | Sites: $($sites.Count) | Report: $reportPath"

$failures = 0
foreach ($site in $sites) {
    $result = [pscustomobject]@{
        SiteUrl = $site
        Status = 'AlreadyEnabled'
        NoCrawlBefore = $null
        NoCrawlAfter = $null
        Message = ''
    }
    try {
        $connection = Connect-PnPOnline -Url $site -ClientId $tenantClientIds[$tenantHost] -Interactive `
            -ReturnConnection -PersistLogin:$PersistLogin
        $web = Get-PnPWeb -Includes Url, NoCrawl -Connection $connection
        if (([uri]$web.Url).AbsoluteUri.TrimEnd('/') -ne $site) {
            throw "SharePoint returned a different site URL: '$($web.Url)'."
        }

        $result.NoCrawlBefore = $web.NoCrawl
        if ($web.NoCrawl) {
            Set-PnPWeb -NoCrawl:$false -Connection $connection
            $web = Get-PnPWeb -Includes NoCrawl -Connection $connection
            $result.Status = 'Enabled'
        }
        $result.NoCrawlAfter = $web.NoCrawl
        if ($result.NoCrawlAfter -ne $false) {
            throw 'SharePoint did not confirm that indexing is enabled.'
        }
    } catch {
        $result.Status = 'Failed'
        $result.Message = $_.Exception.Message
        $failures++
    }

    $result | Export-Csv -LiteralPath $reportPath -Append
    Write-Host "$($result.Status) $site"
    if ($result.Message) { Write-Warning $result.Message }
}

if ($failures -gt 0) {
    throw "$failures site(s) failed. See $reportPath. Rerun the affected URLs after reviewing the errors."
}
