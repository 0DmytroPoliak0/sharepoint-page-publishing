Set-StrictMode -Version Latest

function Get-FhProperty {
    param($Object, [string]$Name, $Default = $null)
    if ($Object -is [Collections.IDictionary]) { if ($Object.Contains($Name)) { return $Object[$Name] }; return $Default }
    if ($null -ne $Object -and $null -ne $Object.PSObject.Properties[$Name]) { return $Object.$Name }
    return $Default
}

function ConvertTo-FhSiteUrl {
    param([string]$Value, [string]$RequiredHost)
    $uri = $null
    if (-not [uri]::TryCreate($Value.Trim(), [UriKind]::Absolute, [ref]$uri) -or
        $uri.Scheme -ne 'https' -or -not $uri.IsDefaultPort -or $uri.UserInfo -or $uri.Query -or $uri.Fragment -or
        $uri.Host -notmatch '^[a-z0-9-]+\.sharepoint\.com$' -or $uri.Host -match '-admin\.sharepoint\.com$' -or
        $uri.AbsolutePath -match '(?i)/SitePages(?:/|$)|\.aspx$') {
        throw "Expected a SharePoint Online site URL: '$Value'."
    }
    if ($RequiredHost -and $uri.Host -ne $RequiredHost) { throw "Mixed tenant hosts are not supported: '$Value'." }
    return $uri.AbsoluteUri.TrimEnd('/')
}

function ConvertTo-FhVisibleText {
    param([string]$Html)
    $text = [regex]::Replace($Html, '(?s)<!--.*?-->', '')
    $text = [regex]::Replace($text, '<[^>]+>', ' ')
    return ([regex]::Replace([System.Net.WebUtility]::HtmlDecode($text), '\s+', ' ')).Trim()
}

function Get-FhMigrationTextKind {
    param([string]$Html)
    $visible = ConvertTo-FhVisibleText $Html
    $hasMarker = $visible -match '(?i)View original page\s*\(source\)'
    if (-not $hasMarker) {
        # Inventories and ordinary source citations are retained, regardless of formatting.
        # They must not block publication merely because they contain tables or links.
        if ($visible -match '(?i)^Source page web parts(?:\s|$)') { return 'SourceInventory' }
        return 'Content'
    }
    # Only recognize standalone migration text. Extra content makes the page a review item.
    if ($Html -match '(?i)<\s*(img|iframe|video|audio|script|style|table|svg|object|embed)\b') { return 'Ambiguous' }
    if ($visible -ceq 'View original page (source)') {
        $links = [regex]::Matches($Html, '(?is)<a\b[^>]*\bhref\s*=\s*(?:"(?<url>[^"]*)"|''(?<url>[^'']*)'')[^>]*>(?<body>.*?)</a\s*>')
        if ($links.Count -eq 1 -and (ConvertTo-FhVisibleText $links[0].Groups['body'].Value) -ceq $visible) {
            $uri = $null
            $href = [System.Net.WebUtility]::HtmlDecode($links[0].Groups['url'].Value)
            if ([uri]::TryCreate($href, [UriKind]::Absolute, [ref]$uri) -and $uri.Scheme -in @('http','https') -and -not $uri.UserInfo) { return 'SourceLink' }
        }
    }
    return 'Ambiguous'
}

function Get-FhControlInventory {
    param($Page)
    foreach ($control in @($Page.Controls)) {
        $textProperty = $control.PSObject.Properties['Text']
        $html = if ($null -ne $textProperty) { [string]$control.Text } else { '' }
        [pscustomobject]@{
            InstanceId = [string]$control.InstanceId
            Kind = if ($null -ne $textProperty) { Get-FhMigrationTextKind $html } else { 'WebPart' }
            Text = $html
            WebPartId = [string](Get-FhProperty $control 'WebPartId' '')
            PropertiesJson = [string](Get-FhProperty $control 'PropertiesJson' '')
        }
    }
}

function Get-FhPageFingerprint {
    param($Item)
    $data = [ordered]@{Id=$Item.Id}
    foreach ($name in @('UniqueId','FileRef','Modified','_UIVersionString','CanvasContent1','LayoutWebpartsContent','Title','ContentTypeId','PromotedState','CheckoutUser')) {
        $data[$name] = [string]$Item.FieldValues[$name]
    }
    $bytes = [Text.Encoding]::UTF8.GetBytes(($data | ConvertTo-Json -Compress -Depth 5))
    return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
}

function Read-FhRestJson {
    param([string]$Url,$Connection)
    # Preserve JSON nulls and response wrappers instead of depending on PnP's object projection.
    $raw=Invoke-PnPSPRestMethod -Url $Url -Accept 'application/json;odata=nometadata' -Raw -Connection $Connection -ErrorAction Stop
    if ([string]::IsNullOrWhiteSpace([string]$raw)) { return $null }
    return ConvertFrom-Json -InputObject $raw -AsHashtable -NoEnumerate -Depth 40 -ErrorAction Stop
}

function Get-FhEditorLockState {
    param($Data)
    $value=Get-FhProperty $Data 'd' $Data
    if ($value -is [Collections.IDictionary]) {
        if ($value.Contains('LockedByUser')) { $value=$value['LockedByUser'] }
        elseif ((Get-FhProperty $value 'odata.null' $false) -eq $true -or (Get-FhProperty $value '@odata.null' $false) -eq $true) { $value=$null }
        elseif ($value.Contains('value') -and $null -eq $value['value']) { $value=$null }
    }
    if ($null -eq $value) { return [pscustomobject]@{Locked=$false;LockedBy=''} }
    $id=0
    if (-not [int]::TryParse([string](Get-FhProperty $value 'Id' ''),[ref]$id) -or $id -le 0) {
        throw 'Editor-lock lookup returned an unresolved user; lock state could not be established.'
    }
    return [pscustomobject]@{Locked=$true;LockedBy=[string](Get-FhProperty $value 'LoginName' '')}
}

function Get-FhFileState {
    param([string]$Url, $Connection)
    # Read current server state directly instead of reusing previously loaded CSOM properties.
    $path=[uri]::EscapeDataString($Url.Replace("'","''"))
    $fileApi="/_api/web/GetFileByServerRelativePath(decodedUrl='$path')"
    $api=$fileApi + '?' +
        '$select=Level,CheckOutType,MajorVersion,MinorVersion,UIVersionLabel,LockedByUser/Id,LockedByUser/LoginName&$expand=LockedByUser'
    $response=Read-FhRestJson $api $Connection
    $file=Get-FhProperty $response 'd' $response
    foreach ($name in @('Level','CheckOutType','MajorVersion','MinorVersion','UIVersionLabel')) {
        if ($file -isnot [Collections.IDictionary] -or -not $file.Contains($name)) { throw "File-state response is missing '$name'." }
    }
    if ($file.Contains('LockedByUser')) {
        $lockState=Get-FhEditorLockState $file['LockedByUser']
    } else {
        # A missing optional expansion is not evidence of either a lock or no lock.
        # Resolve the navigation property explicitly; failed/unknown lookups still fail closed.
        $lockResponse=Read-FhRestJson ($fileApi + '/LockedByUser?$select=Id,LoginName') $Connection
        $lockState=Get-FhEditorLockState $lockResponse
    }
    [pscustomobject]@{
        Level = [string][Microsoft.SharePoint.Client.FileLevel]([int]$file.Level)
        CheckOutType = [string][Microsoft.SharePoint.Client.CheckOutType]([int]$file.CheckOutType)
        Locked = $lockState.Locked
        LockedBy = $lockState.LockedBy
        MajorVersion = [int]$file.MajorVersion
        MinorVersion = [int]$file.MinorVersion
        Version = [string]$file.UIVersionLabel
    }
}

function ConvertTo-FhCanonicalJsonValue {
    param($Value)
    if ($null -eq $Value) { return 'null' }
    if ($Value -is [Collections.IDictionary]) {
        $keys=[string[]]@($Value.Keys)
        [Array]::Sort($keys,[StringComparer]::Ordinal)
        $parts=@(foreach ($key in $keys) { (ConvertTo-Json -InputObject $key -Compress) + ':' + (ConvertTo-FhCanonicalJsonValue $Value[$key]) })
        return '{' + ($parts -join ',') + '}'
    }
    if ($Value -is [Collections.IEnumerable] -and $Value -isnot [string]) {
        return '[' + (@(foreach ($entry in $Value) { ConvertTo-FhCanonicalJsonValue $entry }) -join ',') + ']'
    }
    return ConvertTo-Json -InputObject $Value -Compress -Depth 100
}

function Test-FhJsonEqual {
    param([string]$Left,[string]$Right)
    if ($Left -ceq $Right) { return $true }
    try {
        $leftValue=ConvertFrom-Json -InputObject $Left -AsHashtable -NoEnumerate -Depth 100 -ErrorAction Stop
        $rightValue=ConvertFrom-Json -InputObject $Right -AsHashtable -NoEnumerate -Depth 100 -ErrorAction Stop
        return (ConvertTo-FhCanonicalJsonValue $leftValue) -ceq (ConvertTo-FhCanonicalJsonValue $rightValue)
    } catch { return $false }
}

function Wait-FhPublication {
    param([string]$PageName,[string]$FileRef,$ListId,[int]$ItemId,$BeforeItem,[object[]]$BeforeControls,
        [string[]]$RemovedIds,$Connection,[string]$JournalPath)
    $version='';$message='';$observed=$null
    for ($attempt=1;$attempt -le 4;$attempt++) {
        try {
            $observed=Get-FhFileState $FileRef $Connection
            $afterItem=Get-PnPListItem -List $ListId -Id $ItemId -Connection $Connection -ErrorAction Stop
            $version=[string](Get-FhProperty $observed 'Version' $afterItem.FieldValues['_UIVersionString'])
            if ($observed.Level -ne 'Published' -or $observed.CheckOutType -ne 'None' -or $observed.MinorVersion -ne 0 -or $observed.MajorVersion -lt 1) {
                throw "Published major version not observed: Level=$($observed.Level), Checkout=$($observed.CheckOutType), Version=$version."
            }
            $verified=Get-PnPPage -Identity $PageName -Connection $Connection -ErrorAction Stop
            $afterControls=@(Get-FhControlInventory $verified)
            if (@($afterControls | Where-Object Kind -In @('SourceLink','Ambiguous')).Count) { throw 'A source-page link or ambiguous source-link control remains after publication.' }
            # Publishing without edits may hydrate default controls in the page model.
            # Identical persisted canvas/header content proves that publication preserved the body.
            $rawBodyUnchanged=$RemovedIds.Count -eq 0 -and $BeforeItem.FieldValues.ContainsKey('CanvasContent1') -and $afterItem.FieldValues.ContainsKey('CanvasContent1')
            if ($rawBodyUnchanged) {
                foreach ($field in @('CanvasContent1','LayoutWebpartsContent')) {
                    if ([string]$BeforeItem.FieldValues[$field] -cne [string]$afterItem.FieldValues[$field]) { $rawBodyUnchanged=$false }
                }
            }
            if (-not $rawBodyUnchanged) {
                $kept=@($BeforeControls | Where-Object InstanceId -NotIn $RemovedIds)
                if ($afterControls.Count -ne $kept.Count) { throw "Unexpected control count: expected $($kept.Count), observed $($afterControls.Count)." }
                foreach ($beforeControl in $kept) {
                    $after=@($afterControls | Where-Object InstanceId -EQ $beforeControl.InstanceId)
                    if ($after.Count -ne 1 -or $after[0].Text -cne $beforeControl.Text -or $after[0].WebPartId -ne $beforeControl.WebPartId -or
                        -not (Test-FhJsonEqual $after[0].PropertiesJson $beforeControl.PropertiesJson)) {
                        throw "Unrelated control content changed: $($beforeControl.InstanceId). Review the backup before retrying."
                    }
                }
            }
            Write-FhJournal $JournalPath 'PublicationVerified' @{PageName=$PageName;Attempt=$attempt;Version=$version;FileState=$observed}
            return [pscustomobject]@{Verified=$true;AfterVersion=$version;Attempts=$attempt;Message=''}
        } catch {
            if ($_.Exception -is [IO.IOException]) { throw }
            $message=$_.Exception.Message
            Write-FhJournal $JournalPath 'VerificationReadFailed' @{PageName=$PageName;Attempt=$attempt;Version=$version;FileState=$observed;Message=$message}
            if ($attempt -lt 4) { Start-Sleep -Seconds 2 }
        }
    }
    return [pscustomobject]@{Verified=$false;AfterVersion=$version;Attempts=4;Message="Verification failed after 4 fresh reads: $message"}
}

function Open-FhPublishingConnection {
    param([string]$Url, [guid]$ClientId, [string]$Authentication, [switch]$Admin, [switch]$PersistLogin)
    $options = @{Url=$Url;ClientId=$ClientId;ReturnConnection=$true;ValidateConnection=(-not $Admin);ErrorAction='Stop'}
    if ($Authentication -eq 'DeviceLogin') { $options.DeviceLogin = $true } else { $options.Interactive = $true }
    if ($PersistLogin) { $options.PersistLogin = $true }
    return Connect-PnPOnline @options
}

function Write-FhJournal {
    param([string]$Path, [string]$Event, $Data)
    try {
        [pscustomobject]@{Utc=[datetime]::UtcNow.ToString('o');Event=$Event;Data=$Data} |
            ConvertTo-Json -Depth 10 -Compress | Add-Content -LiteralPath $Path -Encoding utf8 -WhatIf:$false -ErrorAction Stop
    } catch { throw [IO.IOException]::new("Cannot persist run journal '$Path'.", $_.Exception) }
}

function Write-FhBackup {
    param([string]$Path, $Data)
    try {
        $Data | ConvertTo-Json -Depth 40 | Set-Content -LiteralPath $Path -Encoding utf8 -WhatIf:$false -ErrorAction Stop
    } catch { throw [IO.IOException]::new("Cannot persist page backup '$Path'.", $_.Exception) }
}

function Invoke-FhPagePublishing {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact='Medium')]
    param(
        [Alias('dstSiteURLs')][string[]]$SiteUrl,
        [string]$SiteListPath,
        [string]$HubSiteUrl,
        [switch]$IncludeHubSite,
        [string[]]$ExcludeSiteUrl,
        $Connection,
        [guid]$ClientId = 'ec318d33-5d9e-5cc5-931d-0962596087e7',
        [ValidateSet('Interactive','DeviceLogin')][string]$Authentication='Interactive',
        [switch]$PersistLogin,
        [ValidateSet('Plan','Publish')][string]$Mode='Plan',
        [switch]$DryRun,
        [string[]]$PageName,
        [string]$ReportDirectory=(Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'PulsePagePublishing\Reports')
    )
    $ErrorActionPreference = 'Stop'
    $selectors = [int][bool]$SiteUrl + [int][bool]$SiteListPath + [int][bool]$HubSiteUrl + [int][bool]$Connection
    if ($selectors -ne 1) { throw 'Supply exactly one of SiteUrl, SiteListPath, HubSiteUrl, or Connection.' }
    if ($IncludeHubSite -and -not $HubSiteUrl) { throw 'IncludeHubSite requires HubSiteUrl.' }
    if ($PageName) {
        foreach ($name in $PageName) {
            if ($name -notmatch '(?i)\.aspx$' -or $name -match '(^/|\\|:|\?|#|%|(^|/)\.\.?(/|$))') { throw "PageName must be an exact Site Pages relative path: '$name'." }
        }
    }
    $planOnly = $Mode -eq 'Plan' -or $DryRun -or $WhatIfPreference
    $runMode = if ($planOnly) { 'Plan' } else { 'Publish' }
    $runId = '{0}-{1}-{2}' -f (Get-Date -Format 'yyyyMMdd-HHmmss'), $runMode, ([guid]::NewGuid().ToString('N').Substring(0,8))
    $runPath = Join-Path ([IO.Path]::GetFullPath($ReportDirectory)) $runId
    $null = [IO.Directory]::CreateDirectory((Join-Path $runPath 'Backups'))
    $journalPath = Join-Path $runPath 'Journal.jsonl'
    $resultsPath = Join-Path $runPath 'Pages.csv'
    $results = [Collections.Generic.List[object]]::new()
    $siteResults = [Collections.Generic.List[object]]::new()
    $targets = [Collections.Generic.List[string]]::new()
    $adminConnection = $null
    $hubId = $null
    try {
        if ($SiteListPath) {
            $rows = @(Import-Csv -LiteralPath $SiteListPath)
            if ($rows.Count -eq 0 -or $null -eq $rows[0].PSObject.Properties['SiteUrl']) { throw 'Site CSV requires at least one row and a SiteUrl column.' }
            $SiteUrl = @($rows | ForEach-Object { [string]$_.SiteUrl })
        }
        if ($Connection) { $SiteUrl = @([string]$Connection.Url) }
        if ($HubSiteUrl) {
            $HubSiteUrl = ConvertTo-FhSiteUrl $HubSiteUrl
            $hubUri = [uri]$HubSiteUrl
            $adminUrl = 'https://' + $hubUri.Host.Replace('.sharepoint.com','-admin.sharepoint.com')
            $adminConnection = Open-FhPublishingConnection $adminUrl $ClientId $Authentication -Admin -PersistLogin:$PersistLogin
            $hub = Get-PnPHubSite -Identity $HubSiteUrl -Connection $adminConnection -ErrorAction Stop
            $hubId = [guid]$hub.ID
            $SiteUrl = @(Get-PnPHubSiteChild -Identity $HubSiteUrl -Connection $adminConnection -ErrorAction Stop | ForEach-Object {
                if ($_ -is [string]) { $_ } else { [string]$_.SiteUrl }
            })
            if ($IncludeHubSite) { $SiteUrl += $HubSiteUrl }
        }
        $tenantHost = $null
        if ($HubSiteUrl) { $tenantHost = ([uri]$HubSiteUrl).Host }
        foreach ($value in $SiteUrl) {
            $url = ConvertTo-FhSiteUrl $value $tenantHost
            if (-not $tenantHost) { $tenantHost = ([uri]$url).Host }
            if ($url -notin $targets) { $targets.Add($url) }
        }
        $exclusions = @($ExcludeSiteUrl | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { ConvertTo-FhSiteUrl $_ $tenantHost })
        $selected = @($targets | Where-Object { $_ -notin $exclusions })
        if ($selected.Count -eq 0) { throw 'No sites selected after exclusions.' }
        [pscustomobject]@{RunId=$runId;Mode=$runMode;Sites=$selected;HubSiteUrl=$HubSiteUrl;IncludeHubSite=[bool]$IncludeHubSite;PageName=$PageName;Remove='SourceLink'} |
            ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $runPath 'Selection.json') -Encoding utf8 -WhatIf:$false
        [pscustomobject]@{
            CapturedUtc=[datetime]::UtcNow.ToString('o');Machine=[Environment]::MachineName;WindowsUser=[Environment]::UserName
            PowerShellVersion=[string]$PSVersionTable.PSVersion;PnPVersion=[string](Get-Module PnP.PowerShell | Select-Object -First 1).Version
        } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $runPath 'Environment.json') -Encoding utf8 -WhatIf:$false
        Write-FhJournal $journalPath 'RunStarted' @{Mode=$runMode;Sites=$selected}
        foreach ($url in $selected) {
            Write-Host "[$runMode] $url"
            $siteConnection = $null
            $ownsConnection = -not [bool]$Connection
            $siteResult = [pscustomobject]@{SiteUrl=$url;Account='';Status='Scanned';Message='';Pages=0}
            try {
                $siteConnection = if ($Connection) { $Connection } else { Open-FhPublishingConnection $url $ClientId $Authentication -PersistLogin:$PersistLogin }
                if ((ConvertTo-FhSiteUrl ([string]$siteConnection.Url)) -ne $url) { throw 'Returned connection does not match target site.' }
                if ($HubSiteUrl) {
                    $site = Get-PnPSite -Includes HubSiteId,IsHubSite,Id -Connection $siteConnection -ErrorAction Stop
                    if ($url -eq $HubSiteUrl) {
                        if (-not $site.IsHubSite -or [guid]$site.Id -ne $hubId) { throw 'Hub identity changed after discovery.' }
                    } elseif ([guid]$site.HubSiteId -ne $hubId) { throw 'Site is no longer directly associated with the selected hub.' }
                }
                $web = Get-PnPWeb -Includes EffectiveBasePermissions,CurrentUser -Connection $siteConnection -ErrorAction Stop
                $currentUser=Get-FhProperty $web 'CurrentUser'
                if ($null -ne $currentUser -and (Get-FhProperty $currentUser 'ServerObjectIsNull' $false) -ne $true) {
                    $null=Get-PnPProperty -ClientObject $currentUser -Property LoginName -Connection $siteConnection -ErrorAction Stop
                    $siteResult.Account=[string]$currentUser.LoginName
                    Write-Host "  Connected as: $($siteResult.Account)"
                }
                Write-FhJournal $journalPath 'SiteConnected' @{SiteUrl=$url;Account=$siteResult.Account}
                $canEdit = $web.EffectiveBasePermissions.Has([Microsoft.SharePoint.Client.PermissionKind]::EditListItems)
                $list = Get-PnPList -Identity 'SitePages' -Includes RootFolder,EnableModeration,ForceCheckout -Connection $siteConnection -ErrorAction Stop
                if ($null -eq $list) { throw 'Site Pages library was not found.' }
                $root = $list.RootFolder.ServerRelativeUrl.TrimEnd('/') + '/'
                $query = "<View Scope='RecursiveAll'><Query><Where><Eq><FieldRef Name='FSObjType'/><Value Type='Integer'>0</Value></Eq></Where></Query><RowLimit Paged='TRUE'>200</RowLimit></View>"
                $items = @(Get-PnPListItem -List $list.Id -Query $query -PageSize 200 -Connection $siteConnection -ErrorAction Stop)
                $foundNames = [Collections.Generic.List[string]]::new()
                foreach ($item in $items) {
                    $fileRef = [string]$item.FieldValues['FileRef']
                    if (-not $fileRef.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { throw 'Page item is outside the selected library.' }
                    $relativeName = $fileRef.Substring($root.Length)
                    if ($relativeName -notmatch '(?i)\.aspx$') { continue }
                    if ($PageName -and $relativeName -notin $PageName) { continue }
                    $foundNames.Add($relativeName)
                    $row = [pscustomobject][ordered]@{
                        SiteUrl=$url;PageName=$relativeName;PageUrl=([uri]::new([uri]$url,$fileRef).AbsoluteUri);ItemId=$item.Id
                        BeforeVersion=[string]$item.FieldValues['_UIVersionString'];AfterVersion='';SourceLinks=0;SourceInventories=0
                        ControlIds='';Action='';Status='';BackupPath='';VerificationAttempts=0;Message=''
                    }
                    $checkpoint = 'BeforeWrite'
                    try {
                        $contentType = [string]$item.FieldValues['ContentTypeId']
                        if ($relativeName -match '(?i)(^|/)Templates/' -or [string]$item.FieldValues['PromotedState'] -eq '3') {
                            $row.Status='SkippedTemplate'
                        } elseif ($contentType -notlike '0x0101009D1CB255DA76424F860D91F20E6C4118*') {
                            $row.Status='SkippedNonModern'
                        } else {
                            $page = Get-PnPPage -Identity $relativeName -Connection $siteConnection -ErrorAction Stop
                            $controls = @(Get-FhControlInventory $page)
                            $matches = @($controls | Where-Object Kind -EQ 'SourceLink')
                            $row.SourceLinks = @($matches | Where-Object Kind -EQ 'SourceLink').Count
                            $row.SourceInventories = @($matches | Where-Object Kind -EQ 'SourceInventory').Count
                            $matchIds = @($matches | ForEach-Object { $_.InstanceId })
                            $row.ControlIds = ($matchIds -join ';')
                            Write-FhJournal $journalPath 'ControlInspection' @{PageUrl=$row.PageUrl;Controls=@($controls | Where-Object Kind -In @('SourceLink','SourceInventory','Ambiguous'))}
                            $fileState = Get-FhFileState $fileRef $siteConnection
                            $row.Action = if ($matches.Count) { 'RemoveSourceAndPublish' } elseif ($fileState.Level -eq 'Published') { 'None' } else { 'Publish' }
                            $problem = if (@($controls | Where-Object Kind -EQ 'Ambiguous').Count) { 'Ambiguous migration marker or mixed text; review this page.' }
                                elseif ($fileState.CheckOutType -ne 'None' -or $null -ne $item.FieldValues['CheckoutUser']) { 'Page is checked out; check it in before running.' }
                                elseif ($fileState.Locked) { 'Page is locked by an editor. ' + [string](Get-FhProperty $fileState 'LockedBy' '') }
                                elseif ($null -ne $page.ScheduledPublishDate) { 'Page has a publishing schedule; resolve it before running.' }
                                elseif ($list.EnableModeration) { 'Library requires content approval; use its approval workflow before running.' }
                                elseif ($list.ForceCheckout) { 'Library requires checkout; this script does not change that policy.' }
                                elseif (-not $canEdit) { 'Current account does not have EditListItems permission on the web.' }
                                else { '' }
                            if ($problem) { $row.Status='Blocked';$row.Message=$problem }
                            elseif ($row.Action -eq 'None') { $row.Status='AlreadyPublished' }
                            elseif ($planOnly) { $row.Status='WouldPublish' }
                            elseif (-not $PSCmdlet.ShouldProcess($row.PageUrl, "Remove $($matches.Count) migration text controls and publish")) { $row.Status='Declined' }
                            else {
                                # Both reads bracket the page load. A final re-read detects edits up to the write boundary.
                                $current = Get-PnPListItem -List $list.Id -Id $item.Id -Connection $siteConnection -ErrorAction Stop
                                if ((Get-FhPageFingerprint $item) -ne (Get-FhPageFingerprint $current)) { throw 'Page changed during inspection. Run a new preview.' }
                                $latestState = Get-FhFileState $fileRef $siteConnection
                                if ($latestState.CheckOutType -ne 'None' -or $latestState.Locked) { throw 'Page was checked out or locked after inspection.' }
                                $row.BackupPath = Join-Path $runPath ('Backups/{0}-{1}.json' -f ([uri]$url).AbsolutePath.Trim('/').Replace('/','_'),$item.Id)
                                $backup = [pscustomobject]@{
                                    CapturedUtc=[datetime]::UtcNow.ToString('o');SiteUrl=$url;LibraryId=[string]$list.Id;ItemId=$item.Id
                                    PageName=$relativeName;Fields=$item.FieldValues;Controls=$controls;FileState=$fileState
                                    RemovedControls=$matches;Fingerprint=(Get-FhPageFingerprint $item)
                                }
                                Write-FhBackup $row.BackupPath $backup
                                # Journal/backup failures deliberately abort the entire run, before any further mutation.
                                Write-FhJournal $journalPath 'WriteStarting' $row
                                $checkpoint = 'WriteStarted'
                                if ($matches.Count) {
                                    foreach ($control in @($page.Controls)) {
                                        if ([string]$control.InstanceId -in $matchIds) { $control.Delete() }
                                    }
                                    $null = $page.Save()
                                    $checkpoint = 'SavedDraft'
                                }
                                $page.Publish('Migration source text removed; page ready for publication.')
                                $checkpoint = 'PublishSubmitted'
                                $verification=Wait-FhPublication -PageName $relativeName -FileRef $fileRef -ListId $list.Id -ItemId $item.Id `
                                    -BeforeItem $item -BeforeControls $controls -RemovedIds $matchIds -Connection $siteConnection -JournalPath $journalPath
                                $row.AfterVersion=$verification.AfterVersion
                                $row.VerificationAttempts=$verification.Attempts
                                if (-not $verification.Verified) { throw $verification.Message }
                                $row.Status='Published'
                            }
                        }
                    } catch {
                        # Local persistence errors are fatal: do not proceed to another page without an audit trail.
                        if ($_.Exception -is [IO.IOException] -or $_.Exception -is [UnauthorizedAccessException] -or
                            $_.FullyQualifiedErrorId -match 'ContentWriter|WriteContent|ExportCsv') { throw }
                        $row.Status = switch ($checkpoint) { 'WriteStarted' {'FailedDuringSave'} 'SavedDraft' {'FailedAfterSave'} 'PublishSubmitted' {'PublicationNotVerified'} default {'Failed'} }
                        $row.Message=$_.Exception.Message
                    }
                    Write-FhJournal $journalPath 'PageResult' $row
                    $row | Export-Csv -LiteralPath $resultsPath -NoTypeInformation -Append -Encoding utf8 -WhatIf:$false -ErrorAction Stop
                    $results.Add($row)
                    $siteResult.Pages++
                    # Expected template exclusions stay in the reports without cluttering the console.
                    if ($row.Status -ne 'SkippedTemplate') {
                        Write-Host "  $($row.Status): $relativeName (source controls: $($row.SourceLinks + $row.SourceInventories))"
                        if ($row.Message) { Write-Host "    Reason: $($row.Message)" -ForegroundColor Yellow }
                    }
                }
                foreach ($name in $PageName) { if ($name -notin $foundNames) { throw "Requested page '$name' was not found in this site." } }
            } catch {
                if ($_.Exception -is [IO.IOException] -or $_.Exception -is [UnauthorizedAccessException] -or
                    $_.FullyQualifiedErrorId -match 'ContentWriter|WriteContent|ExportCsv') { throw }
                $siteResult.Status='Failed';$siteResult.Message=$_.Exception.Message
                Write-Warning "Site failed: $url — $($siteResult.Message)"
            } finally {
                if ($ownsConnection -and $null -ne $siteConnection -and $siteConnection.Context -is [IDisposable]) { $siteConnection.Context.Dispose() }
            }
            $siteResults.Add($siteResult)
        }
        $siteResults | Export-Csv -LiteralPath (Join-Path $runPath 'Sites.csv') -NoTypeInformation -Encoding utf8 -WhatIf:$false
        $summary = [pscustomobject]@{
            RunId=$runId;Mode=$runMode;ReportDirectory=$runPath;SiteCount=$selected.Count;PageCount=$results.Count
            WouldPublish=@($results | Where-Object Status -EQ 'WouldPublish').Count
            Published=@($results | Where-Object Status -EQ 'Published').Count
            AlreadyPublished=@($results | Where-Object Status -EQ 'AlreadyPublished').Count
            SkippedTemplates=@($results | Where-Object Status -EQ 'SkippedTemplate').Count
            Blocked=@($results | Where-Object Status -EQ 'Blocked').Count
            Failures=@($results | Where-Object Status -Match '^Failed|PublicationNotVerified|Declined').Count + @($siteResults | Where-Object Status -EQ 'Failed').Count
        }
        $summary | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $runPath 'Summary.json') -Encoding utf8 -WhatIf:$false
        Write-FhJournal $journalPath 'RunCompleted' $summary
        return $summary
    } catch {
        Write-FhJournal $journalPath 'RunAborted' @{Message=$_.Exception.Message}
        throw
    } finally {
        if ($null -ne $adminConnection -and $adminConnection.Context -is [IDisposable]) { $adminConnection.Context.Dispose() }
    }
}

Export-ModuleMember -Function Invoke-FhPagePublishing
