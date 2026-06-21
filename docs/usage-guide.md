# Usage Guide

## 1. Choose the correct BitTitan migration guide

BitTitan requirements differ by migration source, destination, workload, and authentication approach. Confirm the exact app permission and service-account requirements for your migration project before you run this utility.

This repository implements only the permission pattern found in the original script:

- Exchange Online delegated: `EWS.AccessAsUser.All`
- Exchange Online application: `full_access_as_app`
- Exchange Online application: `Exchange.ManageAsApp`

Do not add Microsoft Graph, Exchange, SharePoint, Teams, or directory permissions simply because another migration scenario uses them.

## 2. Install PowerShell modules

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
Install-Module Microsoft.Graph.Applications -Scope CurrentUser
Install-Module Microsoft.Graph.Users -Scope CurrentUser
Install-Module Microsoft.Graph.Identity.DirectoryManagement -Scope CurrentUser
Install-Module Microsoft.Graph.Identity.SignIns -Scope CurrentUser
```

## 3. Preview before making changes

```powershell
./src/Initialize-BitTitanMigrationApp.ps1 `
  -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
  -WhatIf
```

`-WhatIf` does not create directory objects, permissions, grants, or secrets.

## 4. Run the interactive configuration

```powershell
./src/Initialize-BitTitanMigrationApp.ps1 `
  -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
  -OutputPath './output' `
  -Confirm `
  -Verbose
```

The command requests Microsoft Graph delegated consent for the setup operator, prompts for the service-account password if required, and prompts for confirmation of write actions.

## 5. Capture client-secret information safely

A client secret is available only when it is created. By default, this script prints it to the console once and writes no secret into logs or summary JSON.

Immediately place the secret in your organization-approved secret manager. Do not place it in a ticket, email, spreadsheet, repository, chat message, screenshot, or personal cloud storage.

For protected automation that needs a value in the pipeline, use `-PassThruSecret`. For legacy workflows that explicitly require a CSV, use `-ExportPlainTextSecretToCsv` and delete the file after secret storage.

## 6. Re-run safely after a partial failure

The script stops if a matching user or application already exists. This prevents accidental modification of an unrelated object with the same name.

After validating object IDs and ownership, use:

```powershell
./src/Initialize-BitTitanMigrationApp.ps1 `
  -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
  -ReuseExistingServiceAccount `
  -ReuseExistingApplication `
  -OutputPath './output' `
  -Confirm
```

## 7. Review output and tenant configuration

Review the summary JSON and operational log. Then complete migration-specific BitTitan configuration outside this script, including any licenses, service-account access, project setup, Exchange scoping, roles, or Conditional Access decisions required by your organization and migration scenario.
