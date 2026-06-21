<#+
.SYNOPSIS
Example execution commands for Initialize-BitTitanMigrationApp.ps1.

.NOTES
Replace all angle-bracket placeholders before use. Do not commit tenant-specific values,
client-secret files, or output folders to source control.
#>

$scriptPath = Join-Path -Path $PSScriptRoot -ChildPath '../src/Initialize-BitTitanMigrationApp.ps1'
$outputPath = Join-Path -Path $PSScriptRoot -ChildPath '../output'

# Preview the intended configuration without making tenant changes.
& $scriptPath `
    -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
    -OutputPath $outputPath `
    -WhatIf

# Interactive configuration. The password is prompted securely and the new client secret is shown once.
& $scriptPath `
    -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
    -OutputPath $outputPath `
    -Confirm `
    -Verbose

# Example only: rerun after you have verified the matching existing app and service account.
# & $scriptPath `
#     -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
#     -ReuseExistingServiceAccount `
#     -ReuseExistingApplication `
#     -OutputPath $outputPath `
#     -Confirm

# Example only: explicit plaintext CSV export. Avoid this unless a protected legacy process requires it.
# & $scriptPath `
#     -ServiceAccountDomain '<tenant>.onmicrosoft.com' `
#     -ExportPlainTextSecretToCsv `
#     -SecretExportPath '<SecureOutputPath>/BitTitanMigrationApp-Secret.csv' `
#     -OutputPath $outputPath `
#     -Confirm
