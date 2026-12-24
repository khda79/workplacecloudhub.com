#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - command line entry point.

.DESCRIPTION
    Actions:
      Backup          Backs up the selected Intune types of a tenant (read only). With
                      Backup.Encryption (or -Encryption) Password or Certificate, the backup is one
                      AES-256-GCM archive (.ibrenc); -IncludeSecrets also stores the secret values
                      that Graph returns (encrypted OMA-URI values), only in an encrypted backup.
                      Backup.Retention removes the old backups of the tenant after a usable backup.
      Verify          Checks the integrity of a backup folder or archive (authentication of every
                      archive chunk, manifest, SHA256, schema version).
      Compare         Compares a backup with another backup (-CompareWith) or with the live
                      tenant (read only) and writes compare.json and compare.html.
      ListTypes       Lists the catalog types with their target and validated support levels.
      ValidateCatalog Validates the catalog and the adapters without connecting to Graph.
      Plan            Builds a restore plan and a mapping file for the target tenant (read only).
      Restore         Runs a restore plan (writes to the tenant; delegated sign-in only).
      Rollback        Rolls back a restore run from its journal (asks for each object unless -Force).
                      With -DryRun: read only, lists what the rollback would change and the
                      Graph writes it would send. Each rolled back operation is verified after.

    Restore safety: -ConfirmTenant must give the id of the target tenant; a profile with
    Environment=Production also needs -ConfirmProductionTenant with the same id. Types whose
    restore was not validated on a real tenant are written only with -AllowUnvalidatedTypes
    on a profile with Environment=Test. -ResumeRunFolder continues an interrupted run.

    Plan and Restore read each object to update or to assign first (GET only) and list the
    properties and assignments that differ; an object already up to date is not written, and
    during the run the Graph engine accepts only the writes found needed.

    -ValidateOnly loads the configuration, the tenant profile, the catalog and the inputs and
    stops before any Graph connection.

    Scheduled backups: a tenant profile with AuthMode=Certificate signs in as the application,
    which is read only (the request layer refuses any write) and cannot run Restore or Rollback.
    The certificate is checked before sign-in (present, private key, validity; warning within
    CertificateExpiryWarningDays). Use Backup.Encryption=Certificate: no password is stored.
    An interactive run can use Password encryption: the password is asked twice.

    Source tenants: a tenant profile with Usage=BackupOnly is never written. Its Graph session
    is read only whatever the sign-in mode, write permissions are never requested, and Plan,
    Restore and Rollback refuse it.

    Encryption: backups of a profile with Environment=Production (or RequireEncryption=true)
    are always encrypted; -Encryption None is refused for them. Other profiles use
    -Encryption, else their BackupEncryption, else Backup.Encryption (None by default, so a
    test tenant can be backed up without a password). Passwords are never stored.

    Exit codes: 0 success (Complete or CompletedWithWarnings), 2 backup Incomplete, verification
    failed, differences found by Compare, or restore/rollback with errors, 3 sign-in or
    certificate failure, 4 encrypted archive failure (wrong password or certificate, damaged
    archive), 1 any other error.

.VERSION
    0.4.0

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant test

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant test -Domain Scripts,Compliance

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant test -IntuneServiceRelease 2611
    Records the Intune service release read on the Tenant status page (no Graph API returns it).

.EXAMPLE
    pwsh -NoProfile -NonInteractive -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant scheduled -Encryption Certificate -EncryptionCertificateThumbprint <thumbprint>

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Compare -Tenant test -BackupPath 'D:\Backups\<tenant>\20261218-100000.ibrenc'

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Verify -BackupPath 'D:\Backups\<tenant>\20261218-100000'

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Plan -Tenant test -BackupPath 'D:\Backups\<tenant>\20261218-100000' -Mode MissingOnly

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Restore -Tenant test -BackupPath 'D:\Backups\<tenant>\20261218-100000' -ConfirmTenant <target tenant id> -AllowUnvalidatedTypes

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Rollback -Tenant test -RunFolder 'D:\Runs\<tenant>\20261218-110000-a1b2c3' -ConfirmTenant <target tenant id>

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Rollback -DryRun -Tenant test -RunFolder 'D:\Runs\<tenant>\20261218-110000-a1b2c3' -ConfirmTenant <target tenant id>

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    [ValidateSet('Backup', 'Verify', 'ListTypes', 'ValidateCatalog', 'Plan', 'Restore', 'Rollback', 'Compare')][string]$Action = 'Backup',
    [string]$Tenant = 'test',
    [string[]]$Type = @(),
    [string[]]$Domain = @(),
    [string]$BackupRoot = '',
    [string]$BackupPath = '',
    [string]$ConfigPath = '',
    [ValidateSet('', 'MissingOnly', 'MissingAndUpdate', 'Copy', 'AssignmentsOnly')][string]$Mode = '',
    [ValidateSet('', 'Merge', 'Replace')][string]$AssignmentMode = '',
    [string]$CopySuffix = '',
    [string]$MappingFile = '',
    [string]$RunRoot = '',
    [string]$RunFolder = '',
    [string]$ResumeRunFolder = '',
    [string]$ConfirmTenant = '',
    [string]$ConfirmProductionTenant = '',
    [switch]$AllowUnvalidatedTypes,
    [switch]$SkipUnresolvedAssignments,
    [switch]$Force,
    [ValidateSet('', 'None', 'Password', 'Certificate')][string]$Encryption = '',
    [string]$EncryptionCertificateThumbprint = '',
    [switch]$IncludeSecrets,
    # Archive password for scripts; interactive runs are prompted instead. Never stored.
    [Security.SecureString]$ArchivePassword,
    [string]$CompareWith = '',
    [switch]$UseDeviceCode,
    # Rollback only: read only dry run of the rollback.
    [switch]$DryRun,
    [switch]$ValidateOnly,
    # Intune service release (4 digits, Tenant status page of the Intune admin center): of the
    # backed up tenant for Backup, of the target tenant for Plan and Restore. Optional; without
    # it the tenant profile value (IntuneServiceRelease) is used, else Unknown.
    [string]$IntuneServiceRelease = ''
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
    Import-Module (Join-Path $appRoot 'SmartM365.IntuneBackupRecovery.Validate.psm1') -Force
    Import-Module (Join-Path $appRoot 'SmartM365.IntuneBackupRecovery.Mapping.psm1') -Force
    Import-Module (Join-Path $appRoot 'SmartM365.IntuneBackupRecovery.Restore.psm1') -Force
    Import-Module (Join-Path $appRoot 'SmartM365.IntuneBackupRecovery.Protection.psm1') -Force
    Import-Module (Join-Path $appRoot 'SmartM365.IntuneBackupRecovery.Compare.psm1') -Force

    function Read-IbrCliPassword([string]$Prompt) {
        try { return (Read-Host -Prompt $Prompt -AsSecureString) }
        catch { throw (New-IbrProtectionException -Message 'An archive password is needed but cannot be asked in a non-interactive run: pass -ArchivePassword or use certificate encryption.' -Reason NoKey) }
    }

    # Key to open an existing archive: certificate archives find their certificate in the store.
    function Get-IbrCliReadProtection([string]$Path) {
        if (-not (Test-IbrArchivePath -Path $Path)) { return $null }
        $header = Read-IbrArchiveHeader -Path $Path
        if ([string]$header.protection.kind -ne 'Password') { return $null }
        $password = if ($null -ne $ArchivePassword) { $ArchivePassword } else { Read-IbrCliPassword -Prompt ('Password of ' + (Split-Path -Path $Path -Leaf)) }
        return [pscustomobject]@{ Kind = 'Password'; Password = $password; Iterations = 0 }
    }

    # Protection of a new backup, from -Encryption, the profile BackupEncryption or Backup.Encryption.
    function Get-IbrCliWriteProtection([psobject]$TenantProfile) {
        $kind = (Resolve-IbrBackupEncryption -Config $config -TenantProfile $TenantProfile -Requested $Encryption).Kind
        switch ($kind) {
            'None' { return $null }
            'Certificate' {
                $thumbprint = if ($EncryptionCertificateThumbprint) { $EncryptionCertificateThumbprint } else { [string](Get-IbrObjectPropertyOrDefault $config.Backup 'EncryptionCertificateThumbprint' '') }
                if (-not $thumbprint) { throw 'Backup.Encryption=Certificate needs Backup.EncryptionCertificateThumbprint (or -EncryptionCertificateThumbprint).' }
                return (New-IbrCertificateProtection -Thumbprint $thumbprint)
            }
            'Password' {
                if ($null -ne $ArchivePassword) { return (New-IbrPasswordProtection -Password $ArchivePassword) }
                # An unattended run (scheduled task, redirected input) cannot answer a prompt.
                if ($TenantProfile.AuthMode -eq 'Certificate' -and (-not [Environment]::UserInteractive -or [Console]::IsInputRedirected)) { throw 'Unattended (certificate) backups cannot ask for a password: use Backup.Encryption=Certificate.' }
                $first = Read-IbrCliPassword -Prompt 'Archive password (12 characters or more)'
                $second = Read-IbrCliPassword -Prompt 'Archive password again'
                # Same rule as the window: compared without any plain-text copy, the second
                # copy is disposed at once; only the protection keeps the password.
                try {
                    if ($first.Length -eq 0) { throw 'Type the archive password twice.' }
                    if (-not (Test-IbrSecureStringEqual -First $first -Second $second)) { throw 'The two passwords are different.' }
                }
                catch { $first.Dispose(); throw }
                finally { $second.Dispose() }
                return (New-IbrPasswordProtection -Password $first)
            }
            default { throw "Configuration error: Backup.Encryption must be None, Password or Certificate (found '$kind')." }
        }
    }

    $tool = Get-IbrToolInfo
    if (-not $ConfigPath) { $ConfigPath = Join-Path $appRoot 'SmartM365-IntuneBackupRecovery.config.json' }
    $config = Import-IbrConfiguration -ConfigPath $ConfigPath -TemplatePath (Join-Path $appRoot 'SmartM365-IntuneBackupRecovery.config.json.template')
    $logDirectory = Resolve-IbrPath -Path ([string]$config.Paths.LogDirectory) -BaseDirectory $appRoot
    $logPath = Initialize-IbrLog -Directory $logDirectory -MaxFiles ([int]$config.Logging.MaxLogFiles)
    Write-IbrLog ("{0} {1} - Action={2}; Log={3}" -f $tool.ToolName, $tool.ToolVersion, $Action, $logPath)

    $catalog = Import-IbrCatalog -Path (Join-Path $appRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
    $missingAdapters = @($catalog.types | Where-Object { $_.adapter -notin (Get-IbrAdapterName) })
    if ($missingAdapters.Count -gt 0) { throw ('Adapters not registered: ' + (($missingAdapters | ForEach-Object adapter) -join ', ')) }
    # Every Graph request, reads included, stays on the addresses of the catalog.
    Set-IbrGraphDestination -Destination (Get-IbrGraphDestination -Catalog $catalog) -Confirm:$false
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
            $check = Test-IbrBackupPathIntegrity -Path $BackupPath -Protection (Get-IbrCliReadProtection -Path $BackupPath)
            foreach ($message in $check.Warnings) { Write-IbrLog $message -Level WARN }
            foreach ($message in $check.Errors) { Write-IbrLog $message -Level ERROR }
            Write-IbrLog $check.Note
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
            $includeSecretValues = $IncludeSecrets -or [bool](Get-IbrObjectPropertyOrDefault $config.Backup 'IncludeSecrets' $false)
            # Production and RequireEncryption profiles are always encrypted; other profiles follow
            # -Encryption, then their BackupEncryption, then Backup.Encryption.
            $encryptionKind = (Resolve-IbrBackupEncryption -Config $config -TenantProfile $tenantProfile -Requested $Encryption).Kind
            if ($includeSecretValues -and $encryptionKind -eq 'None') { throw 'Include secrets needs an encrypted backup: set Backup.Encryption (or -Encryption) to Password or Certificate.' }
            Write-IbrLog ("Tenant profile={0}; Environment={1}; Usage={2}; AuthMode={3}; Types={4}; BackupRoot={5}; Encryption={6}; IncludeSecrets={7}" -f $tenantProfile.Name, $tenantProfile.Environment, $tenantProfile.Usage, $tenantProfile.AuthMode, (($types | ForEach-Object key) -join ', '), $root, $encryptionKind, $includeSecretValues)
            Write-IbrLog ("Read permissions: {0}" -f ($scopes -join ', '))
            if ($ValidateOnly) {
                if ($tenantProfile.AuthMode -eq 'Certificate') { [void](Test-IbrAuthCertificate -Thumbprint $tenantProfile.CertificateThumbprint -WarningDays $tenantProfile.CertificateExpiryWarningDays) }
                if ($encryptionKind -eq 'Certificate') { [void](Get-IbrCliWriteProtection -TenantProfile $tenantProfile) }
                Write-IbrLog 'ValidateOnly: configuration, tenant profile, certificates and catalog are valid. No Graph connection.'
                break
            }
            $protection = Get-IbrCliWriteProtection -TenantProfile $tenantProfile
            # Objects that restores created recently are checked by their id when the list does not show them yet.
            $registryRuns = if ($RunRoot) { Resolve-IbrPath -Path $RunRoot -BaseDirectory (Get-Location).Path } else { Resolve-IbrPath -Path ([string]$config.Paths.RunRoot) -BaseDirectory $appRoot }
            $registryProvider = { param($ConnectedTenantId) Get-IbrRegistryExpectedObject -RunRoot ([string]$registryRuns) -TenantId $ConnectedTenantId }.GetNewClosure()
            $job = Invoke-IbrBackupJob -Config $config -TenantProfile $tenantProfile -Catalog $catalog -Types $types -BackupRoot $root -Protection $protection -IncludeSecrets:$includeSecretValues -UseDeviceCode:$UseDeviceCode -RegistryProvider $registryProvider -IntuneServiceRelease $IntuneServiceRelease
            $exitCode = $job.ExitCode
        }
        'Compare' {
            if (-not $BackupPath) { throw '-BackupPath is required for -Action Compare.' }
            $runs = if ($RunRoot) { Resolve-IbrPath -Path $RunRoot -BaseDirectory (Get-Location).Path } else { Resolve-IbrPath -Path ([string]$config.Paths.RunRoot) -BaseDirectory $appRoot }
            if (-not $runs) { throw 'Configuration error: Paths.RunRoot is empty.' }
            if (Test-IbrPathInside -Path $runs -Parent $appRoot) { throw "RunRoot '$runs' is inside the application folder. Choose a folder outside it." }
            $reference = Open-IbrBackupSource -Path $BackupPath -Catalog $catalog -Protection (Get-IbrCliReadProtection -Path $BackupPath)
            $selected = @(if ($Type.Count -gt 0 -or $Domain.Count -gt 0) { Select-IbrCatalogType -Catalog $catalog -Key $Type -Domain $Domain | ForEach-Object key })
            if ($CompareWith) {
                if ($ValidateOnly) { Write-IbrLog 'ValidateOnly: both backups can be opened. Nothing compared.'; break }
                $difference = Open-IbrBackupSource -Path $CompareWith -Catalog $catalog -Protection (Get-IbrCliReadProtection -Path $CompareWith)
                $comparison = Compare-IbrBackupSource -Reference $reference -Difference $difference -Catalog $catalog -IncludeType $selected -ReferenceLabel 'Backup' -DifferenceLabel 'Other backup'
            }
            else {
                # Live tenant: a temporary, unencrypted read of the same types, removed after the comparison.
                $tenantProfile = Get-IbrTenantProfile -Config $config -Tenant $Tenant
                $liveTypes = @($catalog.types | Where-Object { $_.key -in @($reference.Items.TypeKey) -and ($selected.Count -eq 0 -or $_.key -in $selected) })
                if ($liveTypes.Count -eq 0) { throw 'The backup has no object of the selected types.' }
                $scopes = Get-IbrRequiredReadPermission -Types $liveTypes
                Write-IbrLog ("Compare backup {0} with tenant profile {1}; types={2}; permissions={3}" -f $reference.Path, $tenantProfile.Name, $liveTypes.Count, ($scopes -join ', '))
                if ($ValidateOnly) { Write-IbrLog 'ValidateOnly: the backup can be opened. No Graph connection.'; break }
                Set-IbrGraphSettings -BaseUri ([string]$config.Graph.BaseUri) -V1BaseUri ([string]$config.Graph.V1BaseUri) -MaxRetries ([int]$config.Graph.MaxRetries)
                $connection = Connect-IbrGraph -TenantProfile $tenantProfile -Scopes $scopes -UseDeviceCode:$UseDeviceCode
                $tempRoot = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IBR-Compare-' + [guid]::NewGuid().ToString('N'))
                try {
                    $live = Invoke-IbrBackup -Catalog $catalog -Types $liveTypes -BackupRoot $tempRoot -TenantId $connection.TenantId -Identity $connection.Identity -WriteContentFiles $false -Registry (Get-IbrRegistryExpectedObject -RunRoot $runs -TenantId $connection.TenantId)
                    $difference = Open-IbrBackupSource -Path $live.Path -Catalog $catalog
                    $difference.Path = 'tenant ' + $connection.TenantId
                }
                finally {
                    Disconnect-IbrGraph
                    if (Test-Path -LiteralPath $tempRoot) { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
                }
                $comparison = Compare-IbrBackupSource -Reference $reference -Difference $difference -Catalog $catalog -IncludeType $selected -ReferenceLabel 'Backup' -DifferenceLabel 'Tenant'
            }
            $folder = Join-Path (Join-Path (Join-Path $runs (Get-IbrSafeFileName -Name ([string]$reference.Manifest.tenantId) -MaxLength 120)) 'compare') ([datetime]::UtcNow.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture))
            $report = Save-IbrCompareReport -Comparison $comparison -Folder $folder -Confirm:$false
            foreach ($item in @($comparison.items | Where-Object { $_.status -ne 'Same' })) { Write-IbrLog ("{0,-16} {1,-30} {2} {3}" -f $item.status, $item.typeKey, $item.displayName, ((@($item.differences) | Select-Object -First 5) -join '; ')) }
            Write-IbrLog ("Compare: same={0}, changed={1}, only in backup={2}, only in {3}={4}; report={5}" -f $comparison.summary.Same, $comparison.summary.Changed, $comparison.summary.OnlyInReference, $comparison.difference.label, $comparison.summary.OnlyInDifference, $report.Html)
            if (($comparison.summary.Changed + $comparison.summary.OnlyInReference + $comparison.summary.OnlyInDifference) -gt 0) { $exitCode = 2 }
        }
        { $_ -in @('Plan', 'Restore', 'Rollback') } {
            $tenantProfile = Get-IbrTenantProfile -Config $config -Tenant $Tenant
            $runs = if ($RunRoot) { Resolve-IbrPath -Path $RunRoot -BaseDirectory (Get-Location).Path } else { Resolve-IbrPath -Path ([string]$config.Paths.RunRoot) -BaseDirectory $appRoot }
            if (-not $runs) { throw 'Configuration error: Paths.RunRoot is empty.' }
            # Run folders hold snapshots of the tenant configuration: never inside the tool folder.
            if (Test-IbrPathInside -Path $runs -Parent $appRoot) { throw "RunRoot '$runs' is inside the application folder. Choose a folder outside it." }
            # A BackupOnly profile is a backup source: it is never the target of a plan, a restore or a rollback.
            if ($tenantProfile.Usage -eq 'BackupOnly') { throw (Test-IbrTenantProfileWritable -TenantProfile $tenantProfile) }
            if ($Action -ne 'Plan') {
                $notWritable = Test-IbrTenantProfileWritable -TenantProfile $tenantProfile
                if ($notWritable) { throw "Action $Action writes to the tenant. $notWritable" }
                if (-not $ConfirmTenant) { throw "Action $Action writes to the tenant: give -ConfirmTenant with the id of the target tenant." }
                if ($tenantProfile.Environment -eq 'Production' -and $ConfirmProductionTenant -ne $ConfirmTenant) { throw "Tenant profile '$($tenantProfile.Name)' is a Production tenant: also give -ConfirmProductionTenant with the same tenant id." }
            }
            if ($AllowUnvalidatedTypes -and $tenantProfile.Environment -ne 'Test') { throw '-AllowUnvalidatedTypes (validation mode) is allowed only for a tenant profile with Environment=Test.' }

            $resumePlan = $null
            if ($Action -eq 'Restore' -and $ResumeRunFolder) {
                $resumePlan = Read-IbrJsonFile -Path (Join-Path $ResumeRunFolder 'plan.json')
                $BackupPath = [string]$resumePlan.backupPath
                $savedMapping = Join-Path $ResumeRunFolder 'mapping.json'
                if (-not $MappingFile -and (Test-Path -LiteralPath $savedMapping -PathType Leaf)) { $MappingFile = $savedMapping }
            }
            if ($Action -ne 'Rollback') {
                if (-not $BackupPath) { throw "-BackupPath is required for -Action $Action." }
                $source = Open-IbrBackupSource -Path $BackupPath -Catalog $catalog -Protection (Get-IbrCliReadProtection -Path $BackupPath)
                $selected = @(Select-IbrCatalogType -Catalog $catalog -Key $Type -Domain $Domain)
                $restoreTypes = @($catalog.types | Where-Object { $_.key -in @($source.Items.TypeKey) })
                $referencedKinds = @($source.Items | Where-Object { $null -ne $_.Envelope } | ForEach-Object { @($_.Envelope.ibr.references) } | ForEach-Object kind)
                $inventoryTypes = @($catalog.types | Where-Object { $_.key -in @($restoreTypes.key) -or $_.referenceKind -in $referencedKinds })
                $scopes = @(Get-IbrRequiredReadPermission -Types $inventoryTypes) + @('Group.Read.All')
                if ($Action -eq 'Restore') { $scopes += @(Get-IbrRequiredWritePermission -Types $restoreTypes) }
                $scopes = @($scopes | Select-Object -Unique)
                Write-IbrLog ("Backup={0}; source tenant={1}; objects={2}; permissions={3}" -f $source.Path, $source.Manifest.tenantId, $source.Items.Count, ($scopes -join ', '))
            }
            else {
                if (-not $RunFolder) { throw '-RunFolder is required for -Action Rollback.' }
                $typeKeys = @(Read-IbrRestoreJournal -RunFolder $RunFolder | ForEach-Object typeKey | Where-Object { $_ } | Select-Object -Unique)
                $rollbackTypes = @($catalog.types | Where-Object { $_.key -in $typeKeys })
                $scopes = if ($DryRun) { @(Get-IbrRequiredReadPermission -Types $rollbackTypes) } else { @(Get-IbrRequiredWritePermission -Types $rollbackTypes) }
                # The run folder must belong to the tenant to roll back.
                $runDocument = @('report.json', 'plan.json') | ForEach-Object { Join-Path $RunFolder $_ } | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
                if (-not $runDocument) { throw "No report.json or plan.json in $RunFolder." }
                $runTargetTenant = [string](Read-IbrJsonFile -Path $runDocument).targetTenantId
                if ($ConfirmTenant -and $runTargetTenant -ne $ConfirmTenant) { throw ('The run targets tenant {0}, not -ConfirmTenant {1}. Nothing was read.' -f $runTargetTenant, $ConfirmTenant) }
                Write-IbrLog ('Run={0}; target tenant={1}; mode={2}; permissions={3}' -f $RunFolder, $runTargetTenant, $(if ($DryRun) { 'DryRun (read only)' } else { 'Rollback' }), ($scopes -join ', '))
            }
            if ($DryRun -and $Action -ne 'Rollback') { throw '-DryRun applies to -Action Rollback only (use -Action Plan for a restore).' }
            if ($ValidateOnly) {
                Write-IbrLog 'ValidateOnly: configuration, tenant profile, catalog and inputs are valid. No Graph connection.'
                break
            }

            Set-IbrGraphSettings -BaseUri ([string]$config.Graph.BaseUri) -V1BaseUri ([string]$config.Graph.V1BaseUri) -MaxRetries ([int]$config.Graph.MaxRetries)
            $connection = Connect-IbrGraph -TenantProfile $tenantProfile -Scopes $scopes -UseDeviceCode:$UseDeviceCode
            Start-IbrGraphRequestJournal -Confirm:$false
            try {
                if ($Action -eq 'Plan' -or $DryRun) {
                    # A plan only reads: the engine refuses every other method, whatever the permissions granted.
                    Set-IbrGraphSessionMode -Mode ReadOnly -Confirm:$false
                    Write-IbrLog ('{0} (dry run): Graph session mode {1}, every request journaled.' -f $Action, (Get-IbrGraphSessionMode))
                }
                # A plan checks the tenant too when -ConfirmTenant is given, before reading anything.
                if ($Action -eq 'Plan' -and $ConfirmTenant -and $connection.TenantId -ne $ConfirmTenant) { throw ("-ConfirmTenant {0} does not match the connected tenant {1}. Nothing was read." -f $ConfirmTenant, $connection.TenantId) }
                if ($Action -ne 'Plan') {
                    if ($connection.TenantId -ne $ConfirmTenant) { throw ("-ConfirmTenant {0} does not match the connected tenant {1}. Nothing was written." -f $ConfirmTenant, $connection.TenantId) }
                    $missingWrite = @($scopes | Where-Object { $_ -like '*.ReadWrite.All' -and $_ -notin @($connection.Scopes) })
                    if ($missingWrite.Count -gt 0) { throw ("The sign-in did not grant {0}. Nothing was written." -f ($missingWrite -join ', ')) }
                }
                if ($Action -eq 'Rollback') {
                    if ($runTargetTenant -ne $connection.TenantId) { throw ('The run folder belongs to tenant {0}, not to the connected tenant {1}. Nothing was written.' -f $runTargetTenant, $connection.TenantId) }
                    # Dry run first, always (GET only): what the rollback would change and send.
                    $rollbackPreview = @(Get-IbrRollbackPreview -RunFolder $RunFolder -Catalog $catalog)
                    foreach ($item in $rollbackPreview) {
                        Write-IbrLog ('Rollback preview seq {0} {1} {2} {3} ({4}): {5}{6}' -f $item.seq, $item.operation, $item.typeKey, $(if ($item.targetName) { "'{0}' (name in the tenant)" -f $item.targetName } else { $item.displayName }), $item.targetId, $item.status, $(if ($item.message) { ' - ' + $item.message } else { '' })) -Level $(if ($item.status -eq 'Error') { 'ERROR' } else { 'INFO' })
                        foreach ($change in $item.changes) { Write-IbrLog ('    change: {0}' -f $change) }
                        foreach ($write in $item.writes) { Write-IbrLog ('    Graph write: {0}' -f $write) }
                    }
                    $rollbackWrites = @(Get-IbrRollbackWritePattern -Preview $rollbackPreview)
                    Write-IbrLog ('Rollback preview: {0} operation(s) to undo, {1} Graph write(s).' -f @($rollbackPreview | Where-Object status -eq 'WillWrite').Count, @($rollbackPreview | ForEach-Object { @($_.writes) }).Count)
                    if (@($rollbackPreview | Where-Object status -eq 'Error').Count -gt 0) { throw 'The rollback preview failed for some operations: nothing was written.' }
                    if ($DryRun) { Write-IbrLog 'DryRun: nothing was written.'; break }
                    if ($rollbackWrites.Count -eq 0) { $rollbackWrites = @('^$') }
                    Set-IbrGraphWritePolicy -AllowedPattern $rollbackWrites -Confirm:$false
                    Write-IbrLog ('Write policy: only the writes of the rollback preview are allowed ({0}).' -f ($rollbackWrites -join ' ; '))
                    $rollback = Invoke-IbrRestoreRollback -RunFolder $RunFolder -Catalog $catalog -Confirm:(-not $Force)
                    foreach ($item in $rollback.Items) {
                        Write-IbrLog ("{0} {1} {2}: {3} {4}{5}" -f $item.operation, $item.typeKey, $item.displayName, $item.status, $item.message, $(if ($item.verification) { '; verification after rollback: ' + $item.verification } else { '' })) -Level $(if ($item.status -eq 'Failed' -or $item.verification -eq 'Failed') { 'ERROR' } else { 'INFO' })
                        foreach ($detail in @($item.verificationDetails)) { Write-IbrLog ('    difference after rollback: {0}' -f $detail) -Level ERROR }
                    }
                    Write-IbrLog ("Rollback status: {0}" -f $rollback.Status)
                    $policyState = Get-IbrGraphWritePolicyState
                    if ($null -ne $policyState -and $policyState.Tripped) { Write-IbrLog ('Unexpected write refused, the rollback was stopped: {0}' -f ($policyState.Refused -join ' ; ')) -Level ERROR; $exitCode = 2 }
                    if ($rollback.Status -eq 'CompletedWithErrors') { $exitCode = 2 }
                    break
                }
                $mappingDocument = if ($MappingFile) { Import-IbrMappingFile -Path $MappingFile -SourceTenantId ([string]$source.Manifest.tenantId) -TargetTenantId $connection.TenantId } else { $null }
                $inventory = Get-IbrTargetInventory -Catalog $catalog -Types $inventoryTypes
                foreach ($key in $inventory.Errors.Keys) { Write-IbrLog ("Target inventory of {0} failed: {1}" -f $key, $inventory.Errors[$key]) -Level WARN }
                $map = New-IbrReferenceMap -Source $source -Catalog $catalog -Inventory $inventory -TargetTenantId $connection.TenantId -MappingFile $mappingDocument -RunRoot $runs
                if ($null -ne $resumePlan) {
                    $plan = $resumePlan
                    if ([string]$plan.targetTenantId -ne $connection.TenantId) { throw 'The run folder belongs to another tenant.' }
                }
                else {
                    $planArguments = @{
                        Source                    = $source
                        Catalog                   = $catalog
                        Map                       = $map
                        Mode                      = $(if ($Mode) { $Mode } else { [string]$config.Restore.Mode })
                        AssignmentMode            = $(if ($AssignmentMode) { $AssignmentMode } else { [string]$config.Restore.AssignmentMode })
                        CopySuffix                = $(if ($PSBoundParameters.ContainsKey('CopySuffix')) { $CopySuffix } else { [string]$config.Restore.CopySuffix })
                        IncludeType               = @(if ($Type.Count -gt 0 -or $Domain.Count -gt 0) { $selected | ForEach-Object key })
                        TargetEnvironment         = $tenantProfile.Environment
                        AllowUnvalidatedTypes     = $AllowUnvalidatedTypes
                        SkipUnresolvedAssignments = $SkipUnresolvedAssignments
                        TargetIntuneServiceRelease = (Resolve-IbrIntuneServiceRelease -Release $IntuneServiceRelease -TenantProfile $tenantProfile)
                    }
                    $plan = New-IbrRestorePlan @planArguments
                }
                $releaseCheck = Get-IbrObjectPropertyOrDefault $plan 'intuneServiceRelease' $null
                if ($null -ne $releaseCheck) { Write-IbrLog ([string]$releaseCheck.message) -Level $(if ($releaseCheck.comparison -eq 'Different') { 'WARN' } else { 'INFO' }) }
                foreach ($item in @($plan.items)) {
                    $notes = @(@($item.reasons) + @($item.limitations)) -join ' | '
                    Write-IbrLog ("{0,3} {1,-8} {2,-30} {3}{4}" -f $item.order, $item.action, $item.typeKey, $item.displayName, $(if ($notes) { ' - ' + $notes } else { '' }))
                }
                Write-IbrLog ("Plan: create={0}, update={1}, assign={2}, skip={3}, blocked={4}" -f $plan.summary.Create, $plan.summary.Update, $plan.summary.Assign, $plan.summary.Skip, $plan.summary.Blocked)
                # Change preview (GET only): what each write item would change, and the writes it needs. A resume shows
                # what is left, after the checks of the saved plan.
                $changePreview = @()
                $resumePreview = $null
                if ($null -ne $resumePlan) { $resumePreview = Get-IbrResumePreview -Plan $plan -Source $source -Catalog $catalog -Map $map -RunFolder $ResumeRunFolder -TargetEnvironment $tenantProfile.Environment }
                $changePreview = @(if ($null -ne $resumePreview) { $resumePreview.Items } else { Get-IbrPlanChangePreview -Plan $plan -Source $source -Map $map })
                foreach ($item in $changePreview) {
                    Write-IbrLog ('Change preview {0} {1} {2}: {3}{4}' -f $item.action, $item.typeKey, $item.displayName, $item.status, $(if ($item.message) { ' - ' + $item.message } else { '' })) -Level $(if ($item.status -in @('Error', 'TargetMissing')) { 'ERROR' } else { 'INFO' })
                    foreach ($change in $item.objectChanges) { Write-IbrLog ('    property: {0}' -f $change) }
                    foreach ($limitation in @($item.limitations)) { Write-IbrLog ('    limitation: {0}' -f $limitation) -Level WARN }
                    foreach ($label in $item.assignmentsAdded) { Write-IbrLog ('    assignment added: {0}' -f $label) }
                    foreach ($label in $item.assignmentsChanged) { Write-IbrLog ('    assignment changed: {0}' -f $label) }
                    foreach ($label in $item.assignmentsRemoved) { Write-IbrLog ('    assignment removed: {0}' -f $label) }
                    foreach ($label in $item.assignmentsKept) { Write-IbrLog ('    assignment kept: {0}' -f $label) }
                    foreach ($write in $item.writes) { Write-IbrLog ('    Graph write: {0}' -f $write) }
                }
                Write-IbrLog ('Change preview: {0} object(s) to write, {1} already up to date, {2} Graph write(s).' -f @($changePreview | Where-Object status -eq 'WillWrite').Count, @($changePreview | Where-Object status -eq 'NoChange').Count, @($changePreview | ForEach-Object { @($_.writes) }).Count)
                if ($Action -eq 'Plan') {
                    $planFolder = Join-Path (Join-Path (Join-Path $runs (Get-IbrSafeFileName -Name $connection.TenantId -MaxLength 120)) 'plans') ([datetime]::UtcNow.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture))
                    [IO.Directory]::CreateDirectory($planFolder) | Out-Null
                    Save-IbrJsonFile -Path (Join-Path $planFolder 'plan.json') -InputObject $plan -Confirm:$false
                    Save-IbrJsonFile -Path (Join-Path $planFolder 'preview.json') -InputObject @($changePreview) -Confirm:$false
                    Export-IbrReferenceMap -Map $map -Path (Join-Path $planFolder 'mapping.json') -Confirm:$false
                    Write-IbrLog ("Plan and mapping file written to {0}. Edit mapping.json and pass it with -MappingFile to choose groups or objects." -f $planFolder)
                    break
                }
                if (@($changePreview | Where-Object { $_.status -in @('Error', 'TargetMissing') }).Count -gt 0) { throw 'The change preview failed for some objects: the restore is stopped and nothing was written.' }
                # Before any write: every Settings Catalog setting must be known by the target tenant (the resume preview checked it).
                if ($null -eq $resumePreview) { Assert-IbrSettingDefinition -Plan $plan -Source $source }
                # Only the writes of the plan can be sent; the first other write stops every later one.
                $writes = if ($null -ne $resumePreview) { $resumePreview.Writes } elseif ($changePreview.Count -gt 0) { Get-IbrPlanWritePattern -Plan $plan -Source $source -Preview $changePreview } else { Get-IbrPlanWritePattern -Plan $plan -Source $source }
                $writePatterns = @($writes.Allowed)
                if ($writePatterns.Count -eq 0) { $writePatterns = @('^$') }
                Set-IbrGraphWritePolicy -AllowedPattern $writePatterns -CreatePattern $writes.Create -Confirm:$false
                Write-IbrLog ('Write policy: only the writes of the plan are allowed ({0}), and writes under the objects this run creates.' -f ($writePatterns -join ' ; '))
                $run = Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $catalog -Map $map -RunRoot $runs -ResumeRunFolder $ResumeRunFolder -Confirm:$false
                $policyState = Get-IbrGraphWritePolicyState
                if ($null -ne $policyState -and $policyState.Tripped) {
                    Write-IbrLog ('Unexpected write refused, the run was stopped: {0}' -f ($policyState.Refused -join ' ; ')) -Level ERROR
                    $exitCode = 2
                }
                if ($null -ne $policyState) { foreach ($learned in $policyState.Learned) { Write-IbrLog ('Write policy: writes allowed under a created object: {0}' -f $learned) } }
                Write-IbrLog ("Restore status: {0}; succeeded={1}; failed={2}; verified={3}; partial={4}; validation failed={5}; folder={6}" -f $run.Status, $run.Report.counts.Succeeded, $run.Report.counts.Failed, $run.Report.validation.Verified, $run.Report.validation.Partial, $run.Report.validation.Failed, $run.RunFolder)
                if ($run.Status -eq 'CompletedWithErrors') { $exitCode = 2 }
            }
            finally {
                $journal = @(Get-IbrGraphRequestJournal)
                foreach ($request in $journal) { Write-IbrLog ('Graph request: {0} {1}{2} -> {3}' -f $request.method, $request.path, $request.query, $request.outcome) }
                Write-IbrLog ('Graph requests: {0} in all, {1} GET, {2} other.' -f $journal.Count, @($journal | Where-Object method -eq 'GET').Count, @($journal | Where-Object method -ne 'GET').Count)
                Stop-IbrGraphRequestJournal -Confirm:$false
                Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
                Disconnect-IbrGraph
            }
        }
    }
}
catch {
    $message = $_.Exception.Message
    try { Write-IbrLog $message -Level ERROR; Write-IbrLog ($_.ScriptStackTrace) -Level ERROR -FileOnly }
    catch { Write-Error $message -ErrorAction Continue }
    # 3 sign-in or certificate, 4 encrypted archive, 1 anything else.
    $exitCode = 1
    for ($exception = $_.Exception; $null -ne $exception; $exception = $exception.InnerException) {
        if ($exception.Data.Contains('IbrExitCode')) { $exitCode = [int]$exception.Data['IbrExitCode']; break }
    }
}
exit $exitCode
