# BitTitan MigrationWiz App Bootstrap

A production-oriented PowerShell utility for creating and configuring a single-tenant Microsoft Entra application, service principal, optional migration service account, Office 365 Exchange Online permissions, delegated admin consent, and an optional client secret for BitTitan MigrationWiz.

> **High-impact configuration utility:** This project creates Microsoft Entra directory objects, tenant-wide API permissions, delegated admin consent, and potentially a plaintext client-secret file. Review the BitTitan guide that matches your specific migration type before use.

## Purpose

The original script was intended to create a BitTitan MigrationWiz app registration and service account, assign Exchange Online permissions, enable public-client flows, create a client secret, and export the identifiers required for migration configuration. This refactor preserves that purpose while adding idempotency controls, validation, high-impact confirmation support, logging, error handling, and safer secret handling.

## Features

- Creates a single-tenant Microsoft Entra application registration.
- Creates or reuses the matching service principal.
- Creates an optional Entra service account with an interactively supplied `SecureString` password.
- Resolves and configures these Office 365 Exchange Online permissions dynamically:
  - `EWS.AccessAsUser.All` — delegated
  - `full_access_as_app` — application
  - `Exchange.ManageAsApp` — application
- Grants missing application permissions directly to the service principal.
- Optionally grants tenant-wide delegated admin consent for `EWS.AccessAsUser.All`.
- Enables public-client flows by default to preserve the original script's intent; this can be disabled explicitly.
- Creates a time-bound client secret.
- Writes a non-secret configuration summary JSON and a timestamped operational log.
- Supports `-WhatIf`, `-Confirm`, retry handling for transient Graph errors, and explicit reuse controls.
- Includes Pester tests and usage examples.

## Prerequisites

- PowerShell **7.2 or later**.
- Microsoft Graph PowerShell modules:
  - `Microsoft.Graph.Authentication`
  - `Microsoft.Graph.Applications`
  - `Microsoft.Graph.Users`
  - `Microsoft.Graph.Identity.DirectoryManagement`
  - `Microsoft.Graph.Identity.SignIns`
- An administrator account with enough Microsoft Entra privileges to create users, apps, service principals, application permission grants, delegated grants, and client secrets. A Global Administrator can perform the full workflow; use least privilege where your tenant role model permits it.
- A verified tenant domain for the service account, such as `<tenant>.onmicrosoft.com`.

Install the required modules:

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
Install-Module Microsoft.Graph.Applications -Scope CurrentUser
Install-Module Microsoft.Graph.Users -Scope CurrentUser
Install-Module Microsoft.Graph.Identity.DirectoryManagement -Scope CurrentUser
Install-Module Microsoft.Graph.Identity.SignIns -Scope CurrentUser
```

## Required Microsoft Graph delegated scopes for the setup operator

The script requests the following delegated scopes while the administrator configures the tenant:

| Scope | Why the setup script needs it |
|---|---|
| `Application.ReadWrite.All` | Create/update app registrations and client secrets. |
| `AppRoleAssignment.ReadWrite.All` | Grant Exchange Online application permissions. |
| `DelegatedPermissionGrant.ReadWrite.All` | Grant or update tenant-wide delegated consent. |
| `Domain.Read.All` | Validate the selected service-account domain. |
| `Organization.Read.All` | Read the connected tenant ID. |
| `User.ReadWrite.All` | Create or locate the optional service account. |

These are setup-time permissions for the administrator's Microsoft Graph PowerShell session. They are not automatically assigned to the BitTitan application itself.

## Important BitTitan configuration note

Authentication and permission requirements vary by migration workload and migration direction. Confirm your exact BitTitan MigrationWiz guide before running this script. The project configures only the Exchange permissions present in the source script; it does **not** assign licenses, add Exchange roles, configure Conditional Access, exclude MFA, configure mailbox scoping, create an Application Access Policy, configure Exchange Application RBAC, or configure a MigrationWiz project.

## Installation

Clone the repository or download it as a ZIP file:

```powershell
git clone https://github.com/<GitHubUser>/BitTitanMigrationAppBootstrap.git
cd BitTitanMigrationAppBootstrap
```

## Usage

### Preview planned changes

```powershell
./src/Initialize-BitTitanMigrationApp.ps1 `
  -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
  -WhatIf
```

### Standard interactive setup

The command prompts for the service-account password without echoing it. It displays a generated client secret once and does not save it to the summary JSON or log.

```powershell
./src/Initialize-BitTitanMigrationApp.ps1 `
  -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
  -OutputPath './output' `
  -Confirm
```

### Re-run after a partial configuration

Use reuse switches only after validating that the existing objects are the intended BitTitan objects.

```powershell
./src/Initialize-BitTitanMigrationApp.ps1 `
  -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
  -ReuseExistingServiceAccount `
  -ReuseExistingApplication `
  -OutputPath './output' `
  -Confirm
```

### Skip service-account creation

```powershell
./src/Initialize-BitTitanMigrationApp.ps1 `
  -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
  -SkipServiceAccount `
  -OutputPath './output' `
  -Confirm
```

### Explicit plaintext-secret export — use only when required

```powershell
./src/Initialize-BitTitanMigrationApp.ps1 `
  -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
  -ExportPlainTextSecretToCsv `
  -SecretExportPath '<SecureOutputPath>/BitTitanMigrationApp-Secret.csv' `
  -OutputPath './output' `
  -Confirm
```

Store the secret in an approved secret manager and delete the CSV immediately. Never commit it to GitHub.

## Parameters

| Parameter | Description |
|---|---|
| `ServiceAccountDomain` | Required verified tenant domain used to build `<alias>@<domain>`. |
| `ServiceAccountAlias` | UPN alias for the optional service account. Default: `S-BitTitanMig`. |
| `ServiceAccountPassword` | SecureString service-account password. Prompted if omitted and a service account is being created. |
| `SkipServiceAccount` | Skips service-account lookup and creation. |
| `ReuseExistingServiceAccount` | Allows an existing matching UPN to be reused. |
| `ApplicationDisplayName` | App-registration display name. Default: `BitTitan-Migration`. |
| `ReuseExistingApplication` | Allows an existing matching display name to be reused after validation. |
| `EnablePublicClientFlows` | Defaults to `$true` to preserve original behavior. Set to `$false` only after confirming BitTitan requirements. |
| `GrantDelegatedAdminConsent` | Defaults to `$true`; grants tenant-wide consent for the delegated EWS scope. |
| `SkipClientSecret` | Skips creation of a client secret. |
| `ClientSecretValidityMonths` | Client-secret lifetime. Allowed range: 1–24 months. Default: 12. |
| `ExportPlainTextSecretToCsv` | Explicitly permits CSV export of the plaintext client secret. Disabled by default. |
| `SecretExportPath` | Optional secure location for plaintext-secret CSV export. |
| `PassThruSecret` | Adds the plaintext client secret to pipeline output. Use only in a protected automation workflow. |
| `OutputPath` | Local directory for non-secret JSON summaries and logs. Default: `./output`. |
| `KeepGraphConnection` | Leaves the Microsoft Graph session connected after script completion. |

## Expected output

The script writes these files to `OutputPath`:

```text
output/
├── BitTitanMigrationApp-<timestamp>.log
└── BitTitanMigrationApp-ConfigurationSummary-<timestamp>.json
```

The JSON summary contains tenant ID, application ID, service-principal ID, service-account UPN, secret expiry, and whether existing objects were reused. It does **not** contain the client secret.

## Logging

The script writes timestamped `INFO`, `WARN`, and `ERROR` entries to a local `.log` file. It intentionally avoids recording passwords and client-secret values.

Avoid using PowerShell transcripts during a run that displays a client secret, because transcripts can capture console output.

## Security considerations

- Review the requested app permissions against the migration guide for your exact BitTitan workload.
- `full_access_as_app` can enable broad EWS access, depending on Exchange configuration and scoping.
- Tenant-wide delegated consent takes effect immediately when granted programmatically.
- Use the shortest practical secret lifetime and rotate it before expiry.
- Prefer an approved secrets-management solution rather than plaintext CSV export.
- Keep output folders, logs, JSON summaries, and secrets outside Git repositories.
- Review existing app-registration owners and service-account ownership before using reuse switches.
- Consider Exchange Application RBAC or supported scope controls where compatible with the selected BitTitan migration scenario.

## Limitations

- This tool configures the permission set found in the original script only.
- It cannot prove that Exchange Online modern authentication is enabled; user authentication-method registration is not a valid tenant-wide modern-authentication test.
- It does not assign service-account licenses, directory roles, Exchange RBAC roles, or Conditional Access policies.
- It does not create BitTitan projects or validate migration connectivity.
- Existing application lookup uses the display name; duplicate app names intentionally stop execution.

## Testing

Install Pester 5+ and run:

```powershell
Install-Module Pester -Scope CurrentUser -Force
Invoke-Pester -Path ./tests/Initialize-BitTitanMigrationApp.Tests.ps1 -Output Detailed
```

## Contributing

1. Create a branch from `main`.
2. Keep scripts free of tenant data, secrets, customer domains, IDs, and credentials.
3. Add or update Pester tests when changing helper behavior.
4. Run Pester before opening a pull request.
5. Describe security and permission impacts in the pull request.

## Disclaimer

This tool is provided as-is for experienced Microsoft 365 and migration administrators. Validate it in a non-production tenant and confirm BitTitan's current migration guidance before use. You are responsible for approvals, consent, secret storage, and the impact of permissions granted in your tenant.
