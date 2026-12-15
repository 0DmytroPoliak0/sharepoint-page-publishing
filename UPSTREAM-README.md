# Publish migrated pages

Removes the **View original page (source)** link and publishes modern pages. The **Source page web parts** inventory stays.

Requires **PowerShell 7.4+** and **PnP.PowerShell 3.2+**. Keep the three publishing script files together.

## Publish and enable search for a batch

From the `PagePublishing` folder, pass the approved destination site URLs directly to the publisher.

```powershell
$sites = @(
    'https://example.sharepoint.com/sites/sample-9bed128f'
)
.\Batch-Publish-Pages.ps1 -SiteUrl $sites -Mode Publish
```

Review `Pages.csv` and `Sites.csv` in the printed report folder. If any site has a blocker or failure, remove it from `$sites` for the search step. Reuse the same array for the sites that passed. Sign in with an account that can manage site permissions.

```powershell
.\Batch-Enable-SiteSearch.ps1 -SiteUrl $sites
```

`SearchSites.csv` shows `Enabled`, `AlreadyEnabled`, or `Failed` for each site. Find it under `%LOCALAPPDATA%\PulsePagePublishing\Reports\Search-<run-id>`. Once SharePoint has indexed the content, search for a known page in Pulse as a reader.

Both scripts select the client ID automatically and use persisted sign-in by default. Run TEST and production batches separately. The publisher still supports `-Mode Plan` and uses the saved `$dstSiteURLs` array when `-SiteUrl` is omitted.

## Call from another script

Reuse the caller's site array:

```powershell
$publishScript=Join-Path $PSScriptRoot 'PagePublishing\Batch-Publish-Pages.ps1'
& $publishScript -SiteUrl $dstSiteURLs -Mode Publish -ErrorAction Stop
```

This assumes `PagePublishing` is a subfolder beside the calling script. Adjust the path if needed. Use `-Mode Plan` for a preview.

## Logs and backups

The terminal prints the run folder. Default location on each person's computer:

```text
%LOCALAPPDATA%\PulsePagePublishing\Reports\<run-id>\
```

- **Pages.csv / Sites.csv:** results and errors.
- **Journal.jsonl:** progress and write operations.
- **Sites.csv / Environment.json:** connected SharePoint account, computer, Windows user and module versions.
- **Backups:** original page snapshots saved before changes.

Use `-ReportDirectory 'C:\Temp\PagePublishingReports'` to choose another writable location. Logs and backups are created automatically, including when publishing directly.

## Notes and troubleshooting

- **AlreadyPublished:** the page is clean and published; it is skipped. Draft pages without a source link are still published. Templates and classic pages are skipped.
- Template-skip lines are hidden from the console and retained in the reports. Problem pages display their reason directly below the status.
- **Blocked:** check the reason for checkout, editor lock, schedule, approval requirements or a source link mixed with other content. Retained inventories and ordinary source citations do not block publication. Resolve real editing/approval blockers, then rerun.
- **FailedDuringSave / FailedAfterSave / PublicationNotVerified:** inspect the live page and its backup before retrying; the save or publication may already have happened.
- Verification makes up to four fresh read attempts without publishing again. Persistent verification failures include the observed version and reason in the report/journal. Keep editors out of the selected pages during publication.
- **Sign-in prompts again:** tenant policies may require reauthentication. Each person uses their own authorized account; cached sign-in is local to their computer.
- **PnP module missing:** the package was checked with 3.4.1. Install it if permitted:

  ```powershell
  Install-Module PnP.PowerShell -RequiredVersion 3.4.1 -Scope CurrentUser
  ```

For a publishing update, replace `PagePublishing.psm1`, `Publish-FhPages.ps1` and this guide. Keep your existing `Batch-Publish-Pages.ps1` so its site array is preserved. Copy `Batch-Enable-SiteSearch.ps1` into the same folder to add the search step.
