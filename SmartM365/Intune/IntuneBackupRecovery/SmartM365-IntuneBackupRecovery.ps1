#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - command line entry point.

.DESCRIPTION
    Actions available in this version (L1-B):
      Backup          Backs up the selected Intune types of a tenant (read only).
      Verify          Checks the integrity of a backup folder (manifest, SHA256, schema version).
      ListTypes       Lists the catalog types with their target and validated support levels.
      ValidateCatalog Validates the catalog and the adapters without connecting to Graph.

    Restore, Compare and Rollback arrive in later lots. Nothing in this version writes to a tenant.

    -ValidateOnly loads the configuration, the tenant profile and the catalog and stops
    before any Graph connection.

    Exit codes: 0 success (Complete or CompletedWithWarnings), 2 backup Incomplete or
    verification failed, 1 error.

.VERSION
    0.1.0

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant test

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant test -Domain Scripts,Compliance

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Verify -BackupPath 'D:\Backups\<tenant>\20261218-100000'

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    [ValidateSet('Backup', 'Verify', 'ListTypes', 'ValidateCatalog')][string]$Action = 'Backup',
    [string]$Tenant = 'test',
    [string[]]$Type = @(),
    [string[]]$Domain = @(),
    [string]$BackupRoot = '',
    [string]$BackupPath = '',
    [string]$ConfigPath = '',
    [switch]$UseDeviceCode,
    [switch]$ValidateOnly
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$appRoot = $PSScriptRoot
$exitCode = 0

try {
    Import-Module (Join-Path $appRoot 'SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $appRoot 'SmartM365.IntuneBackupRecovery.Catalog.psm1') -Force
    Import-Module (Join-Path $appRoot 'SmartM365.IntuneBackupRecovery.Graph.psm1') -Force
    Import-Module (Join-Path $appRoot 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Force
    Import-Module (Join-Path $appRoot 'SmartM365.IntuneBackupRecovery.Backup.psm1') -Force

    $tool = Get-IbrToolInfo
    if (-not $ConfigPath) { $ConfigPath = Join-Path $appRoot 'SmartM365-IntuneBackupRecovery.config.json' }
    $config = Import-IbrConfiguration -ConfigPath $ConfigPath -TemplatePath (Join-Path $appRoot 'SmartM365-IntuneBackupRecovery.config.json.template')
    $logDirectory = Resolve-IbrPath -Path ([string]$config.Paths.LogDirectory) -BaseDirectory $appRoot
    $logPath = Initialize-IbrLog -Directory $logDirectory -MaxFiles ([int]$config.Logging.MaxLogFiles)
    Write-IbrLog ("{0} {1} - Action={2}; Log={3}" -f $tool.ToolName, $tool.ToolVersion, $Action, $logPath)

    $catalog = Import-IbrCatalog -Path (Join-Path $appRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
    $missingAdapters = @($catalog.types | Where-Object { $_.adapter -notin (Get-IbrAdapterName) })
    if ($missingAdapters.Count -gt 0) { throw ('Adapters not registered: ' + (($missingAdapters | ForEach-Object adapter) -join ', ')) }
    Write-IbrLog ("Catalog {0}: {1} types, {2} adapters." -f $catalog.catalogVersion, @($catalog.types).Count, @(Get-IbrAdapterName).Count)

    switch ($Action) {
        'ValidateCatalog' {
            Write-IbrLog 'Catalog and adapters are valid.'
        }
        'ListTypes' {
            foreach ($entry in @($catalog.types | Sort-Object matrixId)) {
                Write-IbrLog ("{0,2} {1,-34} {2,-17} target={3,-10} validated={4}" -f $entry.matrixId, $entry.key, $entry.domain, $entry.supportTarget, $entry.supportValidated)
            }
        }
        'Verify' {
            if (-not $BackupPath) { throw '-BackupPath is required for -Action Verify.' }
            $check = Test-IbrBackupIntegrity -Path $BackupPath
            foreach ($message in $check.Warnings) { Write-IbrLog $message -Level WARN }
            foreach ($message in $check.Errors) { Write-IbrLog $message -Level ERROR }
            if ($check.Valid) { Write-IbrLog ("Backup is valid: {0}" -f $BackupPath) }
            else { Write-IbrLog ("Backup is NOT valid: {0}" -f $BackupPath) -Level ERROR; $exitCode = 2 }
        }
        'Backup' {
            $tenantProfile = Get-IbrTenantProfile -Config $config -Tenant $Tenant
            $types = @(Select-IbrCatalogType -Catalog $catalog -Key $Type -Domain $Domain)
            $root = if ($BackupRoot) { Resolve-IbrPath -Path $BackupRoot -BaseDirectory (Get-Location).Path } else { Resolve-IbrPath -Path ([string]$config.Paths.BackupRoot) -BaseDirectory $appRoot }
            if (-not $root) { throw 'Configuration error: Paths.BackupRoot is empty.' }
            # Backups contain the tenant configuration: never inside the tool folder (which can be a Git checkout).
            if (Test-IbrPathInside -Path $root -Parent $appRoot) { throw "BackupRoot '$root' is inside the application folder. Choose a folder outside it." }
            $scopes = Get-IbrRequiredReadPermission -Types $types
            Write-IbrLog ("Tenant profile={0}; Environment={1}; Types={2}; BackupRoot={3}" -f $tenantProfile.Name, $tenantProfile.Environment, (($types | ForEach-Object key) -join ', '), $root)
            Write-IbrLog ("Read permissions: {0}" -f ($scopes -join ', '))
            if ($ValidateOnly) {
                Write-IbrLog 'ValidateOnly: configuration, tenant profile and catalog are valid. No Graph connection.'
                break
            }

            Set-IbrGraphSettings -BaseUri ([string]$config.Graph.BaseUri) -V1BaseUri ([string]$config.Graph.V1BaseUri) -MaxRetries ([int]$config.Graph.MaxRetries)
            $connection = Connect-IbrGraph -TenantProfile $tenantProfile -Scopes $scopes -UseDeviceCode:$UseDeviceCode
            try {
                $tenantName = ''
                try {
                    $organization = Invoke-IbrGraphRequest -Method GET -Uri '/organization?$select=id,displayName' -Api 'v1.0' -Step 'Organization'
                    $tenantName = [string](@($organization.value)[0].displayName)
                }
                catch { Write-IbrLog ('Tenant display name not read: ' + $_.Exception.Message) -Level WARN }
                $result = Invoke-IbrBackup -Catalog $catalog -Types $types -BackupRoot $root -TenantId $connection.TenantId -TenantDisplayName $tenantName -Identity $connection.Identity -MaxFileNameLength ([int]$config.Backup.MaxFileNameLength) -WriteContentFiles ([bool]$config.Backup.WriteContentFiles)
            }
            finally { Disconnect-IbrGraph }
            $check = Test-IbrBackupIntegrity -Path $result.Path
            if (-not $check.Valid) { foreach ($message in $check.Errors) { Write-IbrLog $message -Level ERROR } }
            Write-IbrLog ("Backup status: {0}; integrity: {1}; folder: {2}" -f $result.Status, $(if ($check.Valid) { 'valid' } else { 'INVALID' }), $result.Path)
            if ($result.Status -eq 'Incomplete' -or -not $check.Valid) { $exitCode = 2 }
        }
    }
}
catch {
    $message = $_.Exception.Message
    try { Write-IbrLog $message -Level ERROR; Write-IbrLog ($_.ScriptStackTrace) -Level ERROR -FileOnly }
    catch { Write-Error $message -ErrorAction Continue }
    $exitCode = 1
}
exit $exitCode
