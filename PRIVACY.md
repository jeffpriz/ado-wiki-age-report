# Privacy Policy for Wiki Age Report

**Effective date:** December 31, 2026

This policy describes how the Wiki Age Report extension for Azure DevOps ("the extension"), published by OneLuckiDev ("the publisher", "we"), handles information.

## Summary

- We do not save or store your information on any systems of our own.
- No details about your internal wiki are ever sent to the publisher of this extension.
- The extension has no publisher-operated server, database, analytics, telemetry, or advertising.
- The extension runs in your web browser and exchanges data with Azure DevOps to build the report.

## Information the extension accesses

To produce the report, the extension uses the Azure DevOps APIs to access the following information in the project where you open it:

| Information | Purpose |
| --- | --- |
| Project ID and name | Identify the project being reported on |
| Teams, team area and iteration settings, backlog configuration, and work item types | Populate the selectors and place new work items in the chosen team's area and iteration |
| Wikis, wiki page paths, and page links | List the pages in the report and link to them |
| Wiki page content | Find a page owner identified by an `Owner:` line |
| Git history details for wiki pages, including the date and name of the last committer | Show when each page was last updated and by whom |

This information can include personal information, such as the names of page authors and owners.

## How information is used and retained

The information is used only to display the report and to create the work items you request. It is held in your browser's memory while the report is in use, and is discarded when you reload or close the page. The extension does not save it in cookies, browser storage, or Azure DevOps extension data storage. If an error occurs, details may be written to your browser's developer console.

## Work items you create

The extension creates a work item only when you select a create button. The work item is saved in your own Azure DevOps project and includes the wiki page path and link, the date of the last update, the name of the person who made it, and the page owner if one is listed. That work item is retained and controlled by your organization like any other work item.

## Sharing and disclosure

The extension does not send your information to the publisher or to any third-party service. We do not collect it, so we do not sell, rent, or share it.

## Permissions

Azure DevOps asks you to approve these permissions when the extension is installed. Some permissions allow more than the extension actually does.

| Permission scope | How the extension uses it |
| --- | --- |
| `vso.code` | Reads Git details for wiki pages |
| `vso.code_status` | Includes read access to code and commit status; the extension does not change commit statuses |
| `vso.wiki_write` | Reads wikis and wiki pages; the extension does not create, edit, or delete wiki content |
| `vso.project` | Reads project and team information |
| `vso.work_write` | Reads team settings and work item types, and creates the work items you request |

The extension acts in the context of the signed-in user. Access to your data is also subject to your organization's Azure DevOps security settings.

## Microsoft services

Azure DevOps and the Visual Studio Marketplace are operated by Microsoft. Their handling of information, including any information about extension installations or reviews that Microsoft makes available to publishers, is governed by the [Microsoft Privacy Statement](https://privacy.microsoft.com/privacystatement) and your organization's agreements with Microsoft.

## Support requests

Information you choose to give us in a support request or review is separate from the extension's operation. Support is provided through [GitHub issues](https://github.com/jeffpriz/ado-wiki-age-report/issues), which are public and subject to GitHub's privacy practices. Do not include confidential wiki content, personal information, or credentials in an issue or review.

## Your choices

You or your organization's administrator can remove the extension at any time from your Azure DevOps organization settings. Because we do not hold your wiki data, there is nothing for us to export or delete. Work items you created remain in your project until your organization removes them.

## Changes to this policy

Changes to this policy will be published in this document with an updated effective date. Its history is available in the [source repository](https://github.com/jeffpriz/ado-wiki-age-report).

## Contact

For questions about this policy, open an issue at <https://github.com/jeffpriz/ado-wiki-age-report/issues>.
