# ado-wiki-age-report
This is an Azure DevOps extension that will let you review the age of the documents in your Wiki, so that you can keep track of stale/out-of-date documentation in your project

## Development

Use Node.js 24 LTS. Run `npm ci` to install dependencies and `npm run build` to compile and package the extension.
Run `npm test` for the focused work item tests, or `npm run compile` to compile without packaging or changing the extension version.
Azure DevOps UI currently requires React 16, and the Azure DevOps API package requires SDK 4 or earlier; these versions are intentionally kept compatible.

[![Build Status](https://dev.azure.com/oneluckidev/OneLuckiDev/_apis/build/status/jeffpriz.ado-wiki-age-report?branchName=main)](https://dev.azure.com/oneluckidev/OneLuckiDev/_build/latest?definitionId=49&branchName=main)