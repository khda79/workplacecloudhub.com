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
                      With -IncludePackages, the packages of the apps (.intunewin, MSI, MSIX, PKG, DMG, IPA, APK) are kept in an
                      encrypted library (-PackageStore); -PackageSource is the folder with these files.
                      Each file is proved to be the one published in Intune; packages.json of the
                      backup lists what is saved and what is missing.
      VerifyPackages  Checks that the packages saved with a backup (-BackupPath) are in the library and
                      are not damaged (every file is read completely). No Graph connection.
      Verify          Checks the integrity of a backup folder or archive (authentication of every
                      archive chunk, manifest, SHA256, schema version).
      Compare         Compares a backup with another backup (-CompareWith) or with the live
                      tenant (read only) and writes compare.json and compare.html.
      ExportRegister  Writes the restore register of the tenant to -RegisterPath (.ibrreg, always with
                      a password): what the restores of this computer created. No Graph connection.
      ImportRegister  Reads such a file on another computer, so that its restores do not create the
                      same objects again. Refused for another tenant. No Graph connection.
      ListTypes       Lists the catalog types with their target and validated support levels.
      ValidateCatalog Validates the catalog and the adapters without connecting to Graph.
      Plan            Builds a restore plan and a mapping file for the target tenant (read only).
      Restore         Runs a restore plan (writes to the tenant; delegated sign-in only).
      Rollback        Rolls back a restore run from its journal (asks for each object unless -Force).
                      With -DryRun: read only, lists what the rollback would change and the
                      Graph writes it would send. Each rolled back operation is verified after.

    Restore safety: -ConfirmTenant must give the id of the target tenant; a profile with
    Environment=Production also needs -ConfirmProductionTenant with the same id. Restore and
    Rollback also need -AcceptTermsOfUse (read TERMS-OF-USE.md first); a dry run does not. Types whose
    restore was not validated on a real tenant are written only with -AllowUnvalidatedTypes
    on a profile with Environment=Test. -ResumeRunFolder continues an interrupted run.

    Seal of the runs: a run folder that changed after the tool wrote it is never resumed nor rolled
    back. A run whose seal cannot be checked (made before 1.0.0, by another Windows account or on
    another computer) is resumed or rolled back only with -AcceptUnsealedRun; a dry run of the
    rollback does not need it.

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

    -InteractiveSignIn signs in with your account (Microsoft sign-in window, or -UseDeviceCode) even
    when the tenant profile has an app registration, which is then not used. The other rules of the
    profile do not change: a BackupOnly tenant stays read only.

    Source tenants: a tenant profile with Usage=BackupOnly is never written. Its Graph session
    is read only whatever the sign-in mode, write permissions are never requested, and Plan,
    Restore and Rollback refuse it.

    Encryption: -Encryption, else the BackupEncryption of the profile, else Backup.Encryption
    (None by default, so a test tenant can be backed up without a password). Backups of a
    profile with Environment=Production are encrypted by default: -Encryption None also needs
    -AcceptUnencryptedBackup, which says that you read the risks and accept them. A profile with
    RequireEncryption=true never gets an unencrypted backup. Passwords are never stored.

    Exit codes: 0 success (Complete or CompletedWithWarnings), 2 backup Incomplete, verification
    failed, differences found by Compare, or restore/rollback with errors, 3 sign-in or
    certificate failure, 4 encrypted archive failure (wrong password or certificate, damaged
    archive), 1 any other error.

.VERSION
    1.0.0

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
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Backup -Tenant test -Encryption Password -IncludePackages -PackageSource 'D:\Packages'

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action VerifyPackages -BackupPath 'D:\Backups\<tenant>\20261218-100000.ibrenc'

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Compare -Tenant test -BackupPath 'D:\Backups\<tenant>\20261218-100000.ibrenc'

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action ExportRegister -Tenant test -RegisterPath 'D:\Transfer'

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Verify -BackupPath 'D:\Backups\<tenant>\20261218-100000'

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Plan -Tenant test -BackupPath 'D:\Backups\<tenant>\20261218-100000' -Mode MissingOnly

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Plan -Tenant test -BackupPath 'D:\Backups\<tenant>\20261218-100000.ibrenc' -Type AppWithContent -IncludePackages -AllowUnvalidatedTypes
    Also plans the creation of the missing apps, each with its package of the library.

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Restore -Tenant test -BackupPath 'D:\Backups\<tenant>\20261218-100000' -ConfirmTenant <target tenant id> -AcceptTermsOfUse -AllowUnvalidatedTypes

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Rollback -Tenant test -RunFolder 'D:\Runs\<tenant>\20261218-110000-a1b2c3' -ConfirmTenant <target tenant id> -AcceptTermsOfUse

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery.ps1 -Action Rollback -DryRun -Tenant test -RunFolder 'D:\Runs\<tenant>\20261218-110000-a1b2c3' -ConfirmTenant <target tenant id>

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    [ValidateSet('Backup', 'Verify', 'ListTypes', 'ValidateCatalog', 'Plan', 'Restore', 'Rollback', 'Compare', 'ExportRegister', 'ImportRegister', 'VerifyPackages')][string]$Action = 'Backup',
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
    # ExportRegister: file (.ibrreg) or folder to write; ImportRegister: file to read.
    [string]$RegisterPath = '',
    [string]$ConfirmTenant = '',
    [string]$ConfirmProductionTenant = '',
    # Restore and Rollback: TERMS-OF-USE.md was read and is accepted for this run.
    [switch]$AcceptTermsOfUse,
    # Resume and Rollback: the run has no seal that can be checked here; its folder was checked by other means.
    [switch]$AcceptUnsealedRun,
    [switch]$AllowUnvalidatedTypes,
    [switch]$SkipUnresolvedAssignments,
    [switch]$Force,
    [ValidateSet('', 'None', 'Password', 'Certificate')][string]$Encryption = '',
    [string]$EncryptionCertificateThumbprint = '',
    # Backup without encryption of a Production tenant: its risks were read and are accepted for this run.
    [switch]$AcceptUnencryptedBackup,
    [switch]$IncludeSecrets,
    # Backup: keeps the .intunewin and original files of the apps. Plan and Restore: creates the missing apps with
    # the packages kept by the backup. '' for a folder = the configuration value.
    [switch]$IncludePackages,
    [string]$PackageSource = '',
    [string]$PackageStore = '',
    # Archive password for scripts; interactive runs are prompted instead. Never stored.
    [Security.SecureString]$ArchivePassword,
    [string]$CompareWith = '',
    [switch]$UseDeviceCode,
    # Signs in with your account even when the tenant profile has an app registration (which is then not used).
    [switch]$InteractiveSignIn,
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
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Seal.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Protection.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Packages.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Compare.psm1') -Force
    Import-Module (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Register.psm1') -Force

    . (Join-Path $appRoot 'Modules\SmartM365.IntuneBackupRecovery.Terms.ps1')
    # New runs are sealed, and the seal of a run is checked before its resume or its rollback.
    Initialize-IbrRunSeal

    function Get-IbrCliTenantProfile {
        $selected = Get-IbrTenantProfile -Config $config -Tenant $Tenant
        if (-not $InteractiveSignIn) { return $selected }
        Write-IbrLog ("Interactive sign-in asked: the app registration of tenant profile {0} is not used. Its other rules apply." -f $selected.Name)
        return (ConvertTo-IbrInteractiveProfile -TenantProfile $selected)
    }

    function Read-IbrCliPassword([string]$Prompt) {
        try { return (Read-Host -Prompt $Prompt -AsSecureString) }
        catch { throw (New-IbrProtectionException -Message 'An archive password is needed but cannot be asked in a non-interactive run: pass -ArchivePassword or use certificate encryption.' -Reason NoKey) }
    }

    # New password, typed twice. Compared without any plain-text copy, the second copy is disposed at once;
    # only the protection keeps the password.
    function New-IbrCliPasswordProtection {
        if ($null -ne $ArchivePassword) { return (New-IbrPasswordProtection -Password $ArchivePassword) }
        $first = Read-IbrCliPassword -Prompt 'Archive password (12 characters or more)'
        $second = Read-IbrCliPassword -Prompt 'Archive password again'
        try {
            if ($first.Length -eq 0) { throw 'Type the archive password twice.' }
            if (-not (Test-IbrSecureStringEqual -First $first -Second $second)) { throw 'The two passwords are different.' }
        }
        catch { $first.Dispose(); throw }
        finally { $second.Dispose() }
        return (New-IbrPasswordProtection -Password $first)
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
                # An unattended run (scheduled task, redirected input) cannot answer a prompt.
                if ($null -eq $ArchivePassword -and $TenantProfile.AuthMode -eq 'Certificate' -and (-not [Environment]::UserInteractive -or [Console]::IsInputRedirected)) { throw 'Unattended (certificate) backups cannot ask for a password: use Backup.Encryption=Certificate.' }
                return (New-IbrCliPasswordProtection)
            }
            default { throw "Configuration error: Backup.Encryption must be None, Password or Certificate (found '$kind')." }
        }
    }

    # Library of the app packages, from -PackageStore or Paths.PackageStore.
    function Get-IbrCliPackageStore {
        $store = if ($PackageStore) { Resolve-IbrPath -Path $PackageStore -BaseDirectory (Get-Location).Path } else { Resolve-IbrPath -Path ([string](Get-IbrObjectPropertyOrDefault $config.Paths 'PackageStore' '')) -BaseDirectory $appRoot }
        if (-not $store) { throw 'Configuration error: Paths.PackageStore is empty.' }
        if (Test-IbrPathInside -Path $store -Parent $appRoot) { throw "PackageStore '$store' is inside the application folder. Choose a folder outside it." }
        return $store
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
        'VerifyPackages' {
            if (-not $BackupPath) { throw '-BackupPath is required for -Action VerifyPackages.' }
            $store = Get-IbrCliPackageStore
            $readProtection = Get-IbrCliReadProtection -Path $BackupPath
            $check = Test-IbrBackupPathIntegrity -Path $BackupPath -Protection $readProtection
            foreach ($message in $check.Errors) { Write-IbrLog $message -Level ERROR }
            if (-not $check.Valid) { Write-IbrLog ("Backup is NOT valid: {0}" -f $BackupPath) -Level ERROR; $exitCode = 2; break }
            if ($null -eq $check.Packages) { Write-IbrLog 'This backup was made without the app packages: nothing to check.' -Level WARN; break }
            foreach ($entry in @($check.Packages | Where-Object { $_.status -notin @('Saved', 'NoContent') })) { Write-IbrLog ('Not saved with this backup: {0} [{1}] {2}' -f $entry.displayName, $entry.status, $entry.message) -Level WARN }
            $lines = @(Test-IbrPackageLibrary -Entry @($check.Packages) -StoreRoot $store -TenantId ([string]$check.Manifest.tenantId) -Protection $readProtection)
            foreach ($line in $lines) {
                if ($line.Valid) { Write-IbrLog ('Package valid: {0} ({1})' -f ($line.Apps -join ', '), $line.Path) }
                else { Write-IbrLog ('Package NOT valid: {0} ({1}): {2}' -f ($line.Apps -join ', '), $line.PackageId, $line.Error) -Level ERROR; $exitCode = 2 }
            }
            Write-IbrLog ('App packages: {0} valid, {1} not valid. Library: {2}' -f @($lines | Where-Object Valid).Count, @($lines | Where-Object { -not $_.Valid }).Count, $store)
        }
        'Backup' {
            $tenantProfile = Get-IbrCliTenantProfile
            $types = @(Select-IbrCatalogType -Catalog $catalog -Key $Type -Domain $Domain)
            $root = if ($BackupRoot) { Resolve-IbrPath -Path $BackupRoot -BaseDirectory (Get-Location).Path } else { Resolve-IbrPath -Path ([string]$config.Paths.BackupRoot) -BaseDirectory $appRoot }
            if (-not $root) { throw 'Configuration error: Paths.BackupRoot is empty.' }
            # Backups contain the tenant configuration: never inside the tool folder (which can be a Git checkout).
            if (Test-IbrPathInside -Path $root -Parent $appRoot) { throw "BackupRoot '$root' is inside the application folder. Choose a folder outside it." }
            $scopes = Get-IbrRequiredReadPermission -Types $types
            $includeSecretValues = $IncludeSecrets -or [bool](Get-IbrObjectPropertyOrDefault $config.Backup 'IncludeSecrets' $false)
            # -Encryption, then the BackupEncryption of the profile, then Backup.Encryption.
            $encryptionKind = (Resolve-IbrBackupEncryption -Config $config -TenantProfile $tenantProfile -Requested $Encryption).Kind
            # Checked here too: nothing is asked and no sign-in opens before a refusal.
            if ($encryptionKind -eq 'None') { Assert-IbrUnencryptedBackup -TenantProfile $tenantProfile -Accepted:$AcceptUnencryptedBackup }
            if ($includeSecretValues -and $encryptionKind -eq 'None') { throw 'Include secrets needs an encrypted backup: set Backup.Encryption (or -Encryption) to Password or Certificate.' }
            Write-IbrLog ("Tenant profile={0}; Environment={1}; Usage={2}; AuthMode={3}; Types={4}; BackupRoot={5}; Encryption={6}; IncludeSecrets={7}" -f $tenantProfile.Name, $tenantProfile.Environment, $tenantProfile.Usage, $tenantProfile.AuthMode, (($types | ForEach-Object key) -join ', '), $root, $encryptionKind, $includeSecretValues)
            Write-IbrLog ("Read permissions: {0}" -f ($scopes -join ', '))
            $store = ''
            $packageFolder = ''
            if ($IncludePackages -or [bool](Get-IbrObjectPropertyOrDefault $config.Backup 'IncludePackages' $false)) {
                if ($encryptionKind -eq 'None') { throw 'Saving the app packages needs an encrypted backup: set Backup.Encryption (or -Encryption) to Password or Certificate.' }
                $store = Get-IbrCliPackageStore
                $packageFolder = if ($PackageSource) { Resolve-IbrPath -Path $PackageSource -BaseDirectory (Get-Location).Path } else { Resolve-IbrPath -Path ([string](Get-IbrObjectPropertyOrDefault $config.Backup 'PackageSource' '')) -BaseDirectory $appRoot }
                Write-IbrLog ('App packages: library={0}; package folder={1}' -f $store, $(if ($packageFolder) { $packageFolder } else { '(none)' }))
            }
            elseif ($PackageSource -or $PackageStore) { throw '-PackageSource and -PackageStore need -IncludePackages for -Action Backup.' }
            if ($ValidateOnly) {
                if ($packageFolder -and -not (Test-Path -LiteralPath $packageFolder -PathType Container)) { throw "Package folder not found: $packageFolder" }
                if ($tenantProfile.AuthMode -eq 'Certificate') { [void](Test-IbrAuthCertificate -Thumbprint $tenantProfile.CertificateThumbprint -WarningDays $tenantProfile.CertificateExpiryWarningDays) }
                if ($encryptionKind -eq 'Certificate') { [void](Get-IbrCliWriteProtection -TenantProfile $tenantProfile) }
                Write-IbrLog 'ValidateOnly: configuration, tenant profile, certificates and catalog are valid. No Graph connection.'
                break
            }
            $protection = Get-IbrCliWriteProtection -TenantProfile $tenantProfile
            # Objects that restores created recently are checked by their id when the list does not show them yet.
            $registryRuns = if ($RunRoot) { Resolve-IbrPath -Path $RunRoot -BaseDirectory (Get-Location).Path } else { Resolve-IbrPath -Path ([string]$config.Paths.RunRoot) -BaseDirectory $appRoot }
            $registryProvider = { param($ConnectedTenantId) Get-IbrRegistryExpectedObject -RunRoot ([string]$registryRuns) -TenantId $ConnectedTenantId }.GetNewClosure()
            $job = Invoke-IbrBackupJob -Config $config -TenantProfile $tenantProfile -Catalog $catalog -Types $types -BackupRoot $root -Protection $protection -IncludeSecrets:$includeSecretValues -UseDeviceCode:$UseDeviceCode -RegistryProvider $registryProvider -IntuneServiceRelease $IntuneServiceRelease -PackageStore $store -PackageSource $packageFolder -AcceptUnencryptedBackup:$AcceptUnencryptedBackup
            $exitCode = $job.ExitCode
        }
        { $_ -in @('ExportRegister', 'ImportRegister') } {
            if (-not $RegisterPath) { throw "-RegisterPath is required for -Action $Action." }
            $tenantProfile = Get-IbrCliTenantProfile
            $registerFile = Resolve-IbrPath -Path $RegisterPath -BaseDirectory (Get-Location).Path
            # The runs are kept by tenant id: a profile with a domain needs -ConfirmTenant.
            $isId = $tenantProfile.TenantId -match '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$'
            if ($isId -and $ConfirmTenant -and $ConfirmTenant -ne $tenantProfile.TenantId) { throw ('-ConfirmTenant {0} is not the tenant of the profile {1}.' -f $ConfirmTenant, $tenantProfile.Name) }
            if (-not $isId -and -not $ConfirmTenant) { throw ("The tenant profile '{0}' gives a domain: also give -ConfirmTenant with the tenant id." -f $tenantProfile.Name) }
            $registerTenant = if ($isId) { [string]$tenantProfile.TenantId } else { $ConfirmTenant }
            $runs = if ($RunRoot) { Resolve-IbrPath -Path $RunRoot -BaseDirectory (Get-Location).Path } else { Resolve-IbrPath -Path ([string]$config.Paths.RunRoot) -BaseDirectory $appRoot }
            if (-not $runs) { throw 'Configuration error: Paths.RunRoot is empty.' }
            foreach ($place in @($runs, $registerFile)) { if (Test-IbrPathInside -Path $place -Parent $appRoot) { throw "'$place' is inside the application folder. Choose a folder outside it." } }
            if ($Action -eq 'ExportRegister') {
                if (Test-Path -LiteralPath $registerFile -PathType Container) { $registerFile = Join-Path $registerFile ('restore-register-{0}-{1}.ibrreg' -f $registerTenant, [datetime]::UtcNow.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture)) }
                if ($ValidateOnly) { Write-IbrLog 'ValidateOnly: configuration, tenant profile and catalog are valid. Nothing was written.'; break }
                $register = Export-IbrRestoreRegister -RunRoot $runs -TenantId $registerTenant -Path $registerFile -Protection (New-IbrCliPasswordProtection) -Confirm:$false
            }
            else {
                if (-not (Test-Path -LiteralPath $registerFile -PathType Leaf)) { throw "Register file not found: $registerFile" }
                if ($ValidateOnly) { Write-IbrLog 'ValidateOnly: configuration, tenant profile and catalog are valid. Nothing was imported.'; break }
                $password = if ($null -ne $ArchivePassword) { $ArchivePassword } else { Read-IbrCliPassword -Prompt ('Password of ' + (Split-Path -Path $registerFile -Leaf)) }
                $register = Import-IbrRestoreRegister -Path $registerFile -RunRoot $runs -TenantId $registerTenant -Catalog $catalog -Protection ([pscustomobject]@{ Kind = 'Password'; Password = $password; Iterations = 0 }) -Confirm:$false
            }
            Write-IbrLog ('Restore register of tenant {0} {1}: {2} run(s), {3} object(s) created, {4} creation(s) to check. File: {5}' -f $registerTenant, $(if ($Action -eq 'ExportRegister') { 'exported' } else { 'imported' }), $register.Runs, $register.Objects, $register.Problems, $register.Path) -Level $(if ($register.Problems -gt 0) { 'WARN' } else { 'INFO' })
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
                $tenantProfile = Get-IbrCliTenantProfile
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
            Write-IbrLog ("Compare: same={0}, changed={1}, only in backup={2}, only in {3}={4}, not compared={5}; report={6}" -f $comparison.summary.Same, $comparison.summary.Changed, $comparison.summary.OnlyInReference, $comparison.difference.label, $comparison.summary.OnlyInDifference, $comparison.summary.NotCompared, $report.Html)
            if (($comparison.summary.Changed + $comparison.summary.OnlyInReference + $comparison.summary.OnlyInDifference + $comparison.summary.NotCompared) -gt 0) { $exitCode = 2 }
        }
        { $_ -in @('Plan', 'Restore', 'Rollback') } {
            $tenantProfile = Get-IbrCliTenantProfile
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
                if (-not $DryRun) {
                    if (-not $AcceptTermsOfUse) { throw "Action $Action writes to the tenant: read TERMS-OF-USE.md in the application folder, then give -AcceptTermsOfUse. Nothing was written." }
                    Write-IbrLog ('Terms of use {0} accepted for this {1}.' -f (Get-IbrTermsVersion), $Action.ToLowerInvariant())
                }
            }
            if ($AllowUnvalidatedTypes -and $tenantProfile.Environment -ne 'Test') { throw '-AllowUnvalidatedTypes (validation mode) is allowed only for a tenant profile with Environment=Test.' }

            # Before the run folder is used: its plan and its journal say what is written or deleted.
            $usedRunFolder = if ($Action -eq 'Rollback') { $RunFolder } elseif ($Action -eq 'Restore') { $ResumeRunFolder } else { '' }
            if ($usedRunFolder -and (Test-Path -LiteralPath $usedRunFolder -PathType Container)) {
                $runSeal = Assert-IbrRunSeal -RunFolder (Resolve-Path -LiteralPath $usedRunFolder).ProviderPath
                if ($runSeal.State -eq 'Valid') { Write-IbrLog ('Seal of the run {0}: valid, {1}' -f $runSeal.RunId, $runSeal.Message) }
                elseif (-not $DryRun -and -not $AcceptUnsealedRun) { throw ('The run {0} has no seal that can be checked: {1} Check that nobody changed its folder, then give -AcceptUnsealedRun. Nothing was written.' -f $runSeal.RunId, $runSeal.Message) }
                elseif (-not $DryRun) { Approve-IbrUnsealedRun -RunFolder $usedRunFolder }
            }
            if ($PackageSource) { throw '-PackageSource applies to -Action Backup only: a restore uses the package library (-PackageStore).' }
            if ($Action -eq 'Rollback' -and ($IncludePackages -or $PackageStore)) { throw '-IncludePackages and -PackageStore do not apply to -Action Rollback.' }
            if ($PackageStore -and -not $IncludePackages -and -not $ResumeRunFolder) { throw ('-PackageStore needs -IncludePackages for -Action {0}.' -f $Action) }
            $resumePlan = $null
            if ($Action -eq 'Restore' -and $ResumeRunFolder) {
                $resumePlan = Read-IbrJsonFile -Path (Join-Path $ResumeRunFolder 'plan.json')
                $BackupPath = [string]$resumePlan.backupPath
                $savedMapping = Join-Path $ResumeRunFolder 'mapping.json'
                if (-not $MappingFile -and (Test-Path -LiteralPath $savedMapping -PathType Leaf)) { $MappingFile = $savedMapping }
            }
            if ($Action -ne 'Rollback') {
                if (-not $BackupPath) { throw "-BackupPath is required for -Action $Action." }
                $readProtection = Get-IbrCliReadProtection -Path $BackupPath
                $source = Open-IbrBackupSource -Path $BackupPath -Catalog $catalog -Protection $readProtection
                # A resume of a plan with packages needs them again.
                if ($IncludePackages -or ($null -ne $resumePlan -and @($resumePlan.items | Where-Object { $_.PSObject.Properties['package'] }).Count -gt 0)) {
                    $store = Get-IbrCliPackageStore
                    Write-IbrLog ('Package library={0}; apps with a saved package: {1}' -f $store, (Enable-IbrPackageRestore -Source $source -StoreRoot $store -Protection $readProtection))
                }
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBnJpOuv5BrE6hg
# hmjteA9oSxQ06k6egokKGcAObDJ7rqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
# s0Q4yPEDH+JoMA0GCSqGSIb3DQEBCwUAME4xHjAcBgNVBAMMFXdvcmtwbGFjZWNs
# b3VkaHViLmNvbTEsMCoGCSqGSIb3DQEJARYdY29udGFjdEB3b3JrcGxhY2VjbG91
# ZGh1Yi5jb20wHhcNMjYwNzEzMDgyMjM1WhcNMjkwNzEzMDgzMjI5WjBOMR4wHAYD
# VQQDDBV3b3JrcGxhY2VjbG91ZGh1Yi5jb20xLDAqBgkqhkiG9w0BCQEWHWNvbnRh
# Y3RAd29ya3BsYWNlY2xvdWRodWIuY29tMIIBojANBgkqhkiG9w0BAQEFAAOCAY8A
# MIIBigKCAYEAse6XztERSyHn9DVqj8Rdv0qjc5owqvgAIGaYxBmfiQuoM48Fo4Xt
# 1ovi9brLUtf55G4XgthNPCoanxfCRRg30IVRxaDfdPXJzYmgsM5tXlsuNU49lE7E
# PJk3+jEOgSCt8NKzmVPKpNRG0NmK0a8wm12cceYZOZlSYE0+ZtT6wy5PQQjMUqIx
# XnGjt4H0nfgZZa7D4FyARKOVg/Xr9sUq5jIn3zszvg4jjeb4b0DKJtfbHukhWc2Y
# oVFgswxVBXCWIaBnfF/cjqMfK/CaToT2trVb4hG4qcQ31s1nR4keoRaOw/vyd6ap
# rEtCsT22N/Jx0dz7fIo1tVyvIaVcHdN9LW3chn0en0OKZ6Ke1OH9wf2prl4KA6Ww
# VzrAZrOlXTAItdK7D9kKO/HeJd4PZvO53oy1LdmMGLSz3OLB9e5q7yo8rfqi5Ka9
# KzM2CrSzz1yphn/H90wz7Q2pm4FIlWdcj86A/0kmhYg+5Wqqbg1drrPXu4nEBwWN
# /dzoGtKZKHTdAgMBAAGjgZYwgZMwDgYDVR0PAQH/BAQDAgeAMBMGA1UdJQQMMAoG
# CCsGAQUFBwMDMD8GA1UdEQQ4MDaBHWNvbnRhY3RAd29ya3BsYWNlY2xvdWRodWIu
# Y29tghV3b3JrcGxhY2VjbG91ZGh1Yi5jb20wDAYDVR0TAQH/BAIwADAdBgNVHQ4E
# FgQUXIOOADQM78XfPAncirgCECedg9gwDQYJKoZIhvcNAQELBQADggGBADhZUB2R
# 5J/Jw030xodhEWeCQ0vnJRaiEsjOxuArQREKH3lCrQ3UsUVl292d6LnQUSTH/jF7
# rovEZ+JN2GQ/LCrXRaCuwCEGZKzlSEbtYWhfwDyj6GpIPq8Y4SeXyjdq4/rrI1bm
# iTK4Sq7EoBlGJuX6l2nfvx1tTioSr11FoDfllJR7EYawRj9hBFJ0gG0b2SuYZMgW
# gaDKefcnJDmOwcRNAZUII0ss8EeyANukWSkNN5ILZ+iKDpQgZxgDLPTiRguCyx45
# PI5wrVTjV/pR7IrtSIfq8UladlrSZJyyDn3NV2ATvIZ6wNxbTmPFcE0uMg/EYzwd
# Tek+CgXL3TxUKeldJM4YDWPimNBRhOPXzBDiOQIj6WNswt/KM1oDLnA00CNtciPN
# dn+dXlneMvTEUah9wyt8o8tkLpoBw+KN+Bq/K0O1qPtS7umi70l45pPiej+mwbwq
# ztcaoVD7a8ggHP1Vdp/rnafM4GtyCAE6b7U9Yzgvp1/a1kh7XffmqVhRRjCCBY0w
# ggR1oAMCAQICEA6bGI750C3n79tQ4ghAGFowDQYJKoZIhvcNAQEMBQAwZTELMAkG
# A1UEBhMCVVMxFTATBgNVBAoTDERpZ2lDZXJ0IEluYzEZMBcGA1UECxMQd3d3LmRp
# Z2ljZXJ0LmNvbTEkMCIGA1UEAxMbRGlnaUNlcnQgQXNzdXJlZCBJRCBSb290IENB
# MB4XDTIyMDgwMTAwMDAwMFoXDTMxMTEwOTIzNTk1OVowYjELMAkGA1UEBhMCVVMx
# FTATBgNVBAoTDERpZ2lDZXJ0IEluYzEZMBcGA1UECxMQd3d3LmRpZ2ljZXJ0LmNv
# bTEhMB8GA1UEAxMYRGlnaUNlcnQgVHJ1c3RlZCBSb290IEc0MIICIjANBgkqhkiG
# 9w0BAQEFAAOCAg8AMIICCgKCAgEAv+aQc2jeu+RdSjwwIjBpM+zCpyUuySE98orY
# WcLhKac9WKt2ms2uexuEDcQwH/MbpDgW61bGl20dq7J58soR0uRf1gU8Ug9SH8ae
# FaV+vp+pVxZZVXKvaJNwwrK6dZlqczKU0RBEEC7fgvMHhOZ0O21x4i0MG+4g1ckg
# HWMpLc7sXk7Ik/ghYZs06wXGXuxbGrzryc/NrDRAX7F6Zu53yEioZldXn1RYjgwr
# t0+nMNlW7sp7XeOtyU9e5TXnMcvak17cjo+A2raRmECQecN4x7axxLVqGDgDEI3Y
# 1DekLgV9iPWCPhCRcKtVgkEy19sEcypukQF8IUzUvK4bA3VdeGbZOjFEmjNAvwjX
# WkmkwuapoGfdpCe8oU85tRFYF/ckXEaPZPfBaYh2mHY9WV1CdoeJl2l6SPDgohIb
# Zpp0yt5LHucOY67m1O+SkjqePdwA5EUlibaaRBkrfsCUtNJhbesz2cXfSwQAzH0c
# lcOP9yGyshG3u3/y1YxwLEFgqrFjGESVGnZifvaAsPvoZKYz0YkH4b235kOkGLim
# dwHhD5QMIR2yVCkliWzlDlJRR3S+Jqy2QXXeeqxfjT/JvNNBERJb5RBQ6zHFynIW
# IgnffEx1P2PsIV/EIFFrb7GrhotPwtZFX50g/KEexcCPorF+CiaZ9eRpL5gdLfXZ
# qbId5RsCAwEAAaOCATowggE2MA8GA1UdEwEB/wQFMAMBAf8wHQYDVR0OBBYEFOzX
# 44LScV1kTN8uZz/nupiuHA9PMB8GA1UdIwQYMBaAFEXroq/0ksuCMS1Ri6enIZ3z
# bcgPMA4GA1UdDwEB/wQEAwIBhjB5BggrBgEFBQcBAQRtMGswJAYIKwYBBQUHMAGG
# GGh0dHA6Ly9vY3NwLmRpZ2ljZXJ0LmNvbTBDBggrBgEFBQcwAoY3aHR0cDovL2Nh
# Y2VydHMuZGlnaWNlcnQuY29tL0RpZ2lDZXJ0QXNzdXJlZElEUm9vdENBLmNydDBF
# BgNVHR8EPjA8MDqgOKA2hjRodHRwOi8vY3JsMy5kaWdpY2VydC5jb20vRGlnaUNl
# cnRBc3N1cmVkSURSb290Q0EuY3JsMBEGA1UdIAQKMAgwBgYEVR0gADANBgkqhkiG
# 9w0BAQwFAAOCAQEAcKC/Q1xV5zhfoKN0Gz22Ftf3v1cHvZqsoYcs7IVeqRq7IviH
# GmlUIu2kiHdtvRoU9BNKei8ttzjv9P+Aufih9/Jy3iS8UgPITtAq3votVs/59Pes
# MHqai7Je1M/RQ0SbQyHrlnKhSLSZy51PpwYDE3cnRNTnf+hZqPC/Lwum6fI0POz3
# A8eHqNJMQBk1RmppVLC4oVaO7KTVPeix3P0c2PR3WlxUjG/voVA9/HYJaISfb8rb
# II01YBwCA8sgsKxYoA5AY8WYIsGyWfVVa88nq2x2zm8jLfR+cWojayL/ErhULSd+
# 2DrZ8LaHlv1b0VysGMNNn3O3AamfV6peKOK5lDCCBrQwggScoAMCAQICEA3HrFcF
# /yGZLkBDIgw6SYYwDQYJKoZIhvcNAQELBQAwYjELMAkGA1UEBhMCVVMxFTATBgNV
# BAoTDERpZ2lDZXJ0IEluYzEZMBcGA1UECxMQd3d3LmRpZ2ljZXJ0LmNvbTEhMB8G
# A1UEAxMYRGlnaUNlcnQgVHJ1c3RlZCBSb290IEc0MB4XDTI1MDUwNzAwMDAwMFoX
# DTM4MDExNDIzNTk1OVowaTELMAkGA1UEBhMCVVMxFzAVBgNVBAoTDkRpZ2lDZXJ0
# LCBJbmMuMUEwPwYDVQQDEzhEaWdpQ2VydCBUcnVzdGVkIEc0IFRpbWVTdGFtcGlu
# ZyBSU0E0MDk2IFNIQTI1NiAyMDI1IENBMTCCAiIwDQYJKoZIhvcNAQEBBQADggIP
# ADCCAgoCggIBALR4MdMKmEFyvjxGwBysddujRmh0tFEXnU2tjQ2UtZmWgyxU7UNq
# EY81FzJsQqr5G7A6c+Gh/qm8Xi4aPCOo2N8S9SLrC6Kbltqn7SWCWgzbNfiR+2fk
# HUiljNOqnIVD/gG3SYDEAd4dg2dDGpeZGKe+42DFUF0mR/vtLa4+gKPsYfwEu7EE
# bkC9+0F2w4QJLVSTEG8yAR2CQWIM1iI5PHg62IVwxKSpO0XaF9DPfNBKS7Zazch8
# NF5vp7eaZ2CVNxpqumzTCNSOxm+SAWSuIr21Qomb+zzQWKhxKTVVgtmUPAW35xUU
# FREmDrMxSNlr/NsJyUXzdtFUUt4aS4CEeIY8y9IaaGBpPNXKFifinT7zL2gdFpBP
# 9qh8SdLnEut/GcalNeJQ55IuwnKCgs+nrpuQNfVmUB5KlCX3ZA4x5HHKS+rqBvKW
# xdCyQEEGcbLe1b8Aw4wJkhU1JrPsFfxW1gaou30yZ46t4Y9F20HHfIY4/6vHespY
# MQmUiote8ladjS/nJ0+k6MvqzfpzPDOy5y6gqztiT96Fv/9bH7mQyogxG9QEPHrP
# V6/7umw052AkyiLA6tQbZl1KhBtTasySkuJDpsZGKdlsjg4u70EwgWbVRSX1Wd4+
# zoFpp4Ra+MlKM2baoD6x0VR4RjSpWM8o5a6D8bpfm4CLKczsG7ZrIGNTAgMBAAGj
# ggFdMIIBWTASBgNVHRMBAf8ECDAGAQH/AgEAMB0GA1UdDgQWBBTvb1NK6eQGfHrK
# 4pBW9i/USezLTjAfBgNVHSMEGDAWgBTs1+OC0nFdZEzfLmc/57qYrhwPTzAOBgNV
# HQ8BAf8EBAMCAYYwEwYDVR0lBAwwCgYIKwYBBQUHAwgwdwYIKwYBBQUHAQEEazBp
# MCQGCCsGAQUFBzABhhhodHRwOi8vb2NzcC5kaWdpY2VydC5jb20wQQYIKwYBBQUH
# MAKGNWh0dHA6Ly9jYWNlcnRzLmRpZ2ljZXJ0LmNvbS9EaWdpQ2VydFRydXN0ZWRS
# b290RzQuY3J0MEMGA1UdHwQ8MDowOKA2oDSGMmh0dHA6Ly9jcmwzLmRpZ2ljZXJ0
# LmNvbS9EaWdpQ2VydFRydXN0ZWRSb290RzQuY3JsMCAGA1UdIAQZMBcwCAYGZ4EM
# AQQCMAsGCWCGSAGG/WwHATANBgkqhkiG9w0BAQsFAAOCAgEAF877FoAc/gc9EXZx
# ML2+C8i1NKZ/zdCHxYgaMH9Pw5tcBnPw6O6FTGNpoV2V4wzSUGvI9NAzaoQk97fr
# PBtIj+ZLzdp+yXdhOP4hCFATuNT+ReOPK0mCefSG+tXqGpYZ3essBS3q8nL2UwM+
# NMvEuBd/2vmdYxDCvwzJv2sRUoKEfJ+nN57mQfQXwcAEGCvRR2qKtntujB71WPYA
# gwPyWLKu6RnaID/B0ba2H3LUiwDRAXx1Neq9ydOal95CHfmTnM4I+ZI2rVQfjXQA
# 1WSjjf4J2a7jLzWGNqNX+DF0SQzHU0pTi4dBwp9nEC8EAqoxW6q17r0z0noDjs6+
# BFo+z7bKSBwZXTRNivYuve3L2oiKNqetRHdqfMTCW/NmKLJ9M+MtucVGyOxiDf06
# VXxyKkOirv6o02OoXN4bFzK0vlNMsvhlqgF2puE6FndlENSmE+9JGYxOGLS/D284
# NHNboDGcmWXfwXRy4kbu4QFhOm0xJuF2EZAOk5eCkhSxZON3rGlHqhpB/8MluDez
# ooIs8CVnrpHMiD2wL40mm53+/j7tFaxYKIqL0Q4ssd8xHZnIn/7GELH3IdvG2XlM
# 9q7WP/UwgOkw/HQtyRN62JK4S1C8uw3PdBunvAZapsiI5YKdvlarEvf8EA+8hcpS
# M9LHJmyrxaFtoza2zNaQ9k+5t1wwggbtMIIE1aADAgECAhAIT9wzT35FTtvDD4/5
# khg1MA0GCSqGSIb3DQEBCwUAMGkxCzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdp
# Q2VydCwgSW5jLjFBMD8GA1UEAxM4RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3Rh
# bXBpbmcgUlNBNDA5NiBTSEEyNTYgMjAyNSBDQTEwHhcNMjYwODA1MDAwMDAwWhcN
# MzcxMTA0MjM1OTU5WjBjMQswCQYDVQQGEwJVUzEXMBUGA1UEChMORGlnaUNlcnQs
# IEluYy4xOzA5BgNVBAMTMkRpZ2lDZXJ0IFNIQTI1NiBSU0E0MDk2IFRpbWVzdGFt
# cCBSZXNwb25kZXIgMjAyNiAxMIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKC
# AgEAtnum8sn+zUr41JtMZbP9OMYw+HwJDpG5xkIu/lqcfNYmMX81YmsUiHLbh9yk
# peWBGKTLhYBrAN9Tdg/QEzG32XcObmgIblnr0CoQ3WSAeDZ6nH6X6VkFyYkJw3QB
# JREwvm4UhLzSxmwPA7cFKRTEOMsmEEj6qJk/dqLEAL+oQYuOwE2UuiX1Vnul8YRe
# IyWd4kgLn9gq6LNXM0UplkR6jL/QHxmb6fMoGBJYbnaUI7XD6cKDpekK2SVMld4i
# DbzeHDtOaaxldH5IxuNusQ69nd8/ZXEiB5Hbxj3RlK13cX1W4DlFXKdv/CEhM8Cj
# 1vvlmvhNroyPdRGbbpBlgyf8Wdu5N6ByhFwURn0U6ozlPoxN22v+fviUhP+6DR54
# 7OZnpBMWDfei1f5sVGwiiW/KQTWOK97g+4RJpPzPNV4VYMAwO2jM2Aty2QYPVmOQ
# TJm0msuXnJrSbl2gf9JylpkJlWXqk1Q4LJsxz+TELoQCZIljbgvTJgoPU2R12ydv
# 8i1UqL/adelA0y7U9Pmmtbze9Xx3rtajC5SzQd1jgfwAwsa90v9YcSPdmeoyoBBA
# /27cCL237l5DTYYPDLQ4ON3OLTGWnvRb6jDrf/T75gMRfUzSLCBQfBusm9+mSWRl
# C/Df6S/e9Q8i13CuhzOT2Jx+V/nlbXM4QoBwlUAhelwwJT0CAwEAAaOCAZUwggGR
# MAwGA1UdEwEB/wQCMAAwHQYDVR0OBBYEFBTJY4owLtRK+26U8+bjQH717M3iMB8G
# A1UdIwQYMBaAFO9vU0rp5AZ8esrikFb2L9RJ7MtOMA4GA1UdDwEB/wQEAwIHgDAW
# BgNVHSUBAf8EDDAKBggrBgEFBQcDCDCBlQYIKwYBBQUHAQEEgYgwgYUwJAYIKwYB
# BQUHMAGGGGh0dHA6Ly9vY3NwLmRpZ2ljZXJ0LmNvbTBdBggrBgEFBQcwAoZRaHR0
# cDovL2NhY2VydHMuZGlnaWNlcnQuY29tL0RpZ2lDZXJ0VHJ1c3RlZEc0VGltZVN0
# YW1waW5nUlNBNDA5NlNIQTI1NjIwMjVDQTEuY3J0MF8GA1UdHwRYMFYwVKBSoFCG
# Tmh0dHA6Ly9jcmwzLmRpZ2ljZXJ0LmNvbS9EaWdpQ2VydFRydXN0ZWRHNFRpbWVT
# dGFtcGluZ1JTQTQwOTZTSEEyNTYyMDI1Q0ExLmNybDAgBgNVHSAEGTAXMAgGBmeB
# DAEEAjALBglghkgBhv1sBwEwDQYJKoZIhvcNAQELBQADggIBAI3FOmEenVIK35ms
# CYB+fShAsWvSYvLBItoNdAgQ2jIqrGsVsluXMJU/+mRebBc52s6lbKAvOVPXaizm
# KkMLLflEEKDZQx4CkS2t8aHPjkXha3hYZ010htFa3dhNgmalH5vuWvh3tTCf4frT
# S7gPtGc4Z/xaPhQ2AB1mR8eEe/WbH0RWHvVIl6VwQ3+g5FKNfN2N/DWJkf13w2H+
# 2GfqEfbd35Ww8CvoYBjLNIDTadcPWdgsjsiOaK/7EsKJgLjUNIVgvcaFOLLQ/Glr
# A+0ZHJoFUbOr5SJN8zykPspXIXlpDJY/gqFUZRROeab9GVgmhbdOJcD/63RhxPah
# FUGbckRONqMe6DYAv6/mOG0pWd3cPStsdcS7buj5DyniwRY8yooMH6ptx5vpP/pZ
# zBPBeZD2U4IsthyxB5Jaa8qrOkB5z160TXiM5ADMspZ0TfD9MJoq0tFpFPssKRFh
# WeEDYPvcUuN7U7lvcdHl4ezQ3NT/7Ffs1sR1yh/LRbdZ3B3Vc6q2WmD8mDC0p9kz
# l2o73iVtS946IkEj7FkRsZGww1teYxERROC745xrtjvcw9ZyyUjHZWGRIpJeMNsP
# quCDf0fkyHtB+J4AiNZqCQk23rxh+KbpyMTNVKItJ5l92Svl20U9NbqMBOVYl1h5
# 4NEYLJq1/xHWFKPNK903zJZA9P2DMYIFvjCCBboCAQEwYjBOMR4wHAYDVQQDDBV3
# b3JrcGxhY2VjbG91ZGh1Yi5jb20xLDAqBgkqhkiG9w0BCQEWHWNvbnRhY3RAd29y
# a3BsYWNlY2xvdWRodWIuY29tAhAebu87xzjhs0Q4yPEDH+JoMA0GCWCGSAFlAwQC
# AQUAoIGEMBgGCisGAQQBgjcCAQwxCjAIoAKAAKECgAAwGQYJKoZIhvcNAQkDMQwG
# CisGAQQBgjcCAQQwHAYKKwYBBAGCNwIBCzEOMAwGCisGAQQBgjcCARUwLwYJKoZI
# hvcNAQkEMSIEIDd0LqFiUs0B0+IYkfcHW/vWR+MKXkaQc4pkS6S9CJmxMA0GCSqG
# SIb3DQEBAQUABIIBgH7C6jpF+z6gclZSfOf2FRo7pLeVaDlAvw4zTquTkVeHoX/y
# NCXN2DYEoVh7x2YecZPzOW5r6WksCx7bN3r4C1/d44mMFXZ4ODELAV7HsJa6m5xW
# lGIadX/QZrN0iiBDHRmZbwZIJ9GEHwg4x+p2qpa2iL2hiZj7P6IHtcqAcf0b43oz
# c31wsT0JjnweYkXG1rIHC8xtAS9f3cSXkMgGjgpzW3Azw2OnKsMv3jhXl0AqHTgN
# QpwenX0bOAIYA06Qjjzmr58ePAgGOGVAyQ9stxAnqXUUJt1e/D4XzDn5M6eXvvJF
# P3rI2y0MnhQgCa/p89NFD7V47cp8i4rm2fapEkK+fAfdafVNP4mV+p2NpxjT6//d
# SA++5ijN9PIaFgmXhRnRpxZEB0lkzpWaWfxWZvGiCC0EzmyFRcB6wwWj7bAUgvzN
# HxUJzD22jZ+8pcR3Q71qSe+69bREpIqjh0qa6YcJ1Nwg8wBzaKBYAxF+t1RWWJAE
# FZxNMJXeRcMdmrG74aGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTBaMC8GCSqGSIb3DQEJBDEiBCCcBJdLHJLJhcvdbPkeyQvDxjhGpf0e1XInESE2
# bWDNrDANBgkqhkiG9w0BAQEFAASCAgAZyu9l05C9i0kAXXXtD9e+lbe8tC7Isgv/
# EUcbycIIMvqH8JJLnSTBcJzHlCHcxBJWUFvq2NerzXmuAI5ooR8GjNWM/GOkfZr5
# Yam7HVu5fwvfIkWnBmlHR0ylTuAd0ovLMwdzKgPin/Bjo6moL1gUoK5Xxz+cYxj3
# LB6s3k9cUbfb2N1UNWZqJ5yA+scBiH/V49iPWDQrGBBBjaR1pV/DzpinwqMeZcOR
# IFj6SZh1qPEjYhe/4jRe03Y+iy3ftOd/d72OO94dQfhgdrn3jBdoCNbvMLItW7ER
# uzBKYb0tD1sTziqewv06m61FaTyzTktV/Zpxlb4YwEIw+RFs9/3jbNwRu+ojC4fw
# 4zVkngk5/sdOs1Kmqk2loJfSFB0eWgL5cMzYc+D6/5FPfVYHpzK3Ss81dGdgmqNK
# Qr5TUWYrOL8eK0gUb3/PyJXqveVQVArBdYEbYQuXW2Apk9Gu8dzcByj+b8+m4ej9
# +lCmiuR9SSSFhnaKg1sntUTXZdTIKOFbIRWc2t32FNzWQVkRQdLBjAA/dRfCw3JF
# g9nvPuGMGqgO3FCpD5edN8SmtmE5qqj7Nh6BOpUJGrhsxPtN11SZnnS7gH4Aznky
# 5v5gqP19Di8dzzVMrP2iZbDbYbPwd5rEfbrZLSRy2lvuy5eAIC0YC3UTF6wc8/4K
# rCAppTUmUQ==
# SIG # End signature block
