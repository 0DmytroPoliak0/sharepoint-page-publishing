# SharePoint Online Bulk Page Publishing with PnP PowerShell

PnP PowerShell scripts for batch-publishing modern SharePoint Online Site Pages, previewing changes, and setting site search visibility after a migration.

**Built with** PowerShell 7.4+, PnP.PowerShell 3.2+, SharePoint Online Site Pages.

## Start here

- Start with the [publishing guide](UPSTREAM-README.md) and use a development site to review the batch before publishing.
- [Batch-Publish-Pages.ps1](Batch-Publish-Pages.ps1) handles page publishing. [Batch-Enable-SiteSearch.ps1](Batch-Enable-SiteSearch.ps1) handles search visibility as a separate operation.

This source snapshot uses example environment settings. Supply the development tenant and app registration required by the project. Review deployment scripts in a test environment and use preview or inventory modes where available.

## Project documentation

- [Project build and usage notes](UPSTREAM-README.md)

## Related projects

- [SharePoint developer workstation](https://github.com/0DmytroPoliak0/sharepoint-dev-workstation)
