#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the backup reconciliation with the registry of the objects created by
    restores: an object the list does not show yet (Intune list lag) is read by its id, checked
    and backed up with provenance Journal; any failure makes the backup Incomplete. Also the
    same-tenant restore from such a backup (method ObjectId). No network request is sent.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:TargetGroups = @(
        @{ id = 'b2000001-0000-4000-8000-000000000001'; displayName = 'Contoso-Paris-Admins'; mailNickname = 'contoso-paris-admins'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() },
        @{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership') }
    )
    Initialize-IbrFakeWritableGraph
    $script:BackupPath = (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 18, 9, 0, 0, [DateTimeKind]::Utc))).Path
    $script:Source = Import-IbrRestoreSource -Path $script:BackupPath -Catalog $script:Catalog

    $script:Key = 'DeviceComplianceScript|c5000001-b1c2-4d3e-a4f5-a6b7c8d9e002'
    $script:Collection = '/deviceManagement/deviceComplianceScripts'
    $script:Name = 'Contoso compliance script'
    $script:Several = @('ScopeTag|1', 'AssignmentFilter|f1000001-2b3c-4d5e-8f90-0a1b2c3d4e01', 'SettingsCatalogPolicy|5c000001-7d8e-4f90-a1b2-c3d4e5f6a701', $script:Key)

    function New-BrRoot { Join-Path $TestDrive ('br-' + [guid]::NewGuid().ToString('N').Substring(0, 8)) }
    # A restore creates the objects in the (empty) target; Intune then leaves them out of their list.
    function Initialize-BrCreated {
        param([string]$RunRoot, [string[]]$Keys = @($script:Key), [switch]$Visible)
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $types = @($script:Catalog.types | Where-Object { $_.key -in @($script:Source.Items.TypeKey) -or $_.referenceKind -in @('Group', 'ScopeTag', 'AssignmentFilter') })
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types $types
        $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant -RunRoot $RunRoot
        $plan = New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -Mode MissingOnly -IncludeKey $Keys -TargetEnvironment Test -AllowUnvalidatedTypes
        $run = Invoke-IbrRestorePlan -Plan $plan -Source $script:Source -Catalog $script:Catalog -Map $map -RunRoot $RunRoot -Confirm:$false
        if (-not $Visible) { foreach ($item in @($run.Items)) { if ($item.targetId) { [void]$script:IbrFakeStore.HiddenFromList.Add([string]$item.targetId) } } }
        $script:IbrFakeStore.Writes.Clear()
        $script:IbrFakeStore.Requests.Clear()
        return $run
    }
    function Get-BrTypes([string[]]$Keys = @($script:Key)) { @(Select-IbrCatalogType -Catalog $script:Catalog -Key @($Keys | ForEach-Object { $_.Split('|')[0] } | Select-Object -Unique)) }
    function Invoke-BrBackup {
        param($Registry, [string[]]$Keys = @($script:Key))
        return Invoke-IbrBackup -Catalog $script:Catalog -Types (Get-BrTypes $Keys) -BackupRoot (Join-Path $TestDrive ('target-' + [guid]::NewGuid().ToString('N').Substring(0, 8))) -TenantId $script:TargetTenant -Registry $Registry
    }
    function Get-BrRecon($Backup, [string]$Id) { @($Backup.Manifest.reconciliation.items | Where-Object id -eq $Id)[0] }
    function Get-BrFiles($Backup, [string]$TypeKey) { @(Get-ChildItem -LiteralPath (Join-Path $Backup.Path $TypeKey) -Filter '*.json' -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '*.assignments.json' }) }
    function Set-BrJournal([string]$RunFolder, [scriptblock]$Change) {
        $path = Join-Path $RunFolder 'journal.jsonl'
        $lines = [Collections.Generic.List[string]]::new([string[]][IO.File]::ReadAllLines($path))
        & $Change $lines
        [IO.File]::WriteAllText($path, (($lines | Where-Object { $_ }) -join "`n") + "`n", [Text.UTF8Encoding]::new($false))
    }
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Backup reconciliation with the registry of created objects' {
    BeforeEach { $script:Root = New-BrRoot }

    It 'object in the collection: backed up once from the list (provenance Collection), no read by id needed' {
        $run = Initialize-BrCreated -RunRoot $script:Root -Visible
        $id = [string]@($run.Items)[0].targetId
        $registry = Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant
        @($registry.Objects).Count | Should -Be 1
        $backup = Invoke-BrBackup -Registry $registry
        (Get-BrRecon $backup $id).status | Should -Be 'InCollection'
        (Get-BrRecon $backup $id).provenance | Should -Be 'Collection'
        @(Get-BrFiles $backup 'DeviceComplianceScript').Count | Should -Be 1
        $backup.Status | Should -Be 'Complete'
    }

    It 'object absent from the collection but read by its id: backed up whole (children, assignments), provenance Journal, reported' {
        $run = Initialize-BrCreated -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        $withoutRegistry = Invoke-BrBackup -Registry $null
        @(Get-BrFiles $withoutRegistry 'DeviceComplianceScript').Count | Should -Be 0
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant)
        $recon = Get-BrRecon $backup $id
        $recon.status | Should -Be 'Reconciled'
        $recon.provenance | Should -Be 'Journal'
        $recon.reference | Should -Be $run.RunId
        $files = @(Get-BrFiles $backup 'DeviceComplianceScript')
        $files.Count | Should -Be 1
        $envelope = Get-Content -LiteralPath $files[0].FullName -Raw | ConvertFrom-Json
        $envelope.object.id | Should -Be $id
        # The Graph answer is kept as it is.
        $stored = $script:IbrFakeStore.Collections["beta $script:Collection"][$id]
        $envelope.object.publisher | Should -Be $stored['publisher']
        $envelope.object.detectionScriptContent | Should -Be $stored['detectionScriptContent']
        $backup.Status | Should -Be 'CompletedWithWarnings'
        @($backup.Manifest.types | Where-Object key -eq 'DeviceComplianceScript')[0].reconciled | Should -Be 1
        $check = Test-IbrBackupIntegrity -Path $backup.Path
        $check.Valid | Should -BeTrue
        @($check.Warnings | Where-Object { $_ -like '*Read by its id, not from the list (provenance Journal)*' }).Count | Should -Be 1
        # Every file of the reconciled object (envelope, script content) is listed with its SHA256.
        @($backup.Manifest.files | Where-Object { $_.path -like 'DeviceComplianceScript*' -and $_.sha256 }).Count | Should -Be @(Get-ChildItem -LiteralPath (Join-Path $backup.Path 'DeviceComplianceScript') -File).Count
        @($script:IbrFakeStore.Requests | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
    }

    It 'a changed file of a reconciled object is caught by its SHA256' {
        $null = Initialize-BrCreated -RunRoot $script:Root
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant)
        Add-Content -LiteralPath (Get-BrFiles $backup 'DeviceComplianceScript')[0].FullName -Value ' '
        $check = Test-IbrBackupIntegrity -Path $backup.Path
        $check.Valid | Should -BeFalse
        ($check.Errors -join ' ') | Should -BeLike '*Hash mismatch*DeviceComplianceScript*'
    }

    It 'object absent from the collection and not found by its id: the backup is Incomplete, nothing invented' {
        $run = Initialize-BrCreated -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        $script:IbrFakeStore.Collections["beta $script:Collection"].Remove($id)
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant)
        (Get-BrRecon $backup $id).status | Should -Be 'Missing'
        $backup.Status | Should -Be 'Incomplete'
        @(Get-BrFiles $backup 'DeviceComplianceScript').Count | Should -Be 0
        (@($backup.Manifest.reconciliation.problems) -join ' ') | Should -BeLike '*not found by its id*'
    }

    It 'a Graph error on the read by id is never taken for an absence: Incomplete with the error' {
        $run = Initialize-BrCreated -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        $script:IbrFakeStore.ErrorPatterns[('^GET beta {0}/{1}$' -f [regex]::Escape($script:Collection), $id)] = 503
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant)
        (Get-BrRecon $backup $id).status | Should -Be 'ReadFailed'
        $backup.Status | Should -Be 'Incomplete'
    }

    It 'object read by its id with other identity properties (renamed): not backed up from the registry, Incomplete' {
        $run = Initialize-BrCreated -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        $script:IbrFakeStore.Collections["beta $script:Collection"][$id]['displayName'] = 'Renamed meanwhile'
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant)
        (Get-BrRecon $backup $id).status | Should -Be 'IdentityMismatch'
        (Get-BrRecon $backup $id).message | Should -BeLike '*Renamed meanwhile*'
        $backup.Status | Should -Be 'Incomplete'
        @(Get-BrFiles $backup 'DeviceComplianceScript').Count | Should -Be 0
    }

    It 'object in the collection with other properties than the registry: the list is the reference, one file, nothing replaced' {
        $run = Initialize-BrCreated -RunRoot $script:Root -Visible
        $id = [string]@($run.Items)[0].targetId
        $script:IbrFakeStore.Collections["beta $script:Collection"][$id]['displayName'] = 'Renamed meanwhile'
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant)
        (Get-BrRecon $backup $id).status | Should -Be 'InCollection'
        $files = @(Get-BrFiles $backup 'DeviceComplianceScript')
        $files.Count | Should -Be 1
        (Get-Content -LiteralPath $files[0].FullName -Raw | ConvertFrom-Json).object.displayName | Should -Be 'Renamed meanwhile'
    }

    It 'object already in the backup and given twice by the registry (journal and campaign): one file, no duplicate' {
        $run = Initialize-BrCreated -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        $registry = Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant
        $registry.Objects.Add([pscustomobject]@{ typeKey = 'DeviceComplianceScript'; id = $id.ToUpperInvariant(); displayName = $script:Name; origin = 'CampaignRegistry'; reference = '14-complscript-c' })
        $backup = Invoke-BrBackup -Registry $registry
        @($backup.Manifest.reconciliation.items).Count | Should -Be 1
        (Get-BrRecon $backup $id).origin | Should -Be 'Journal, CampaignRegistry'
        @(Get-BrFiles $backup 'DeviceComplianceScript').Count | Should -Be 1
        $script:IbrFakeStore.HiddenFromList.Clear()
        $visible = Invoke-BrBackup -Registry $registry
        @(Get-BrFiles $visible 'DeviceComplianceScript').Count | Should -Be 1
        (Get-BrRecon $visible $id).status | Should -Be 'InCollection'
    }

    It 'a Settings Catalog policy read by its id is backed up with its settings and assignments' {
        $key = 'SettingsCatalogPolicy|5c000001-7d8e-4f90-a1b2-c3d4e5f6a701'
        $run = Initialize-BrCreated -RunRoot $script:Root -Keys @($key)
        $id = [string]@($run.Items)[0].targetId
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant) -Keys @($key)
        (Get-BrRecon $backup $id).status | Should -Be 'Reconciled'
        $file = @(Get-BrFiles $backup 'SettingsCatalogPolicy')[0]
        $envelope = Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json
        @($envelope.object.settings).Count | Should -BeGreaterThan 0
        $envelope.ibr.assignmentsFile | Should -Not -BeNullOrEmpty
        @((Get-Content -LiteralPath (Join-Path $file.DirectoryName $envelope.ibr.assignmentsFile) -Raw | ConvertFrom-Json).assignments).Count | Should -BeGreaterThan 0
    }

    It 'sub-resources that cannot be read (<Child>): the object is not backed up partly, the backup is Incomplete' -ForEach @(@{ Child = 'settings' }, @{ Child = 'assignments' }) {
        $key = 'SettingsCatalogPolicy|5c000001-7d8e-4f90-a1b2-c3d4e5f6a701'
        $run = Initialize-BrCreated -RunRoot $script:Root -Keys @($key)
        $id = [string]@($run.Items)[0].targetId
        $script:IbrFakeStore.ErrorPatterns[('^GET beta /deviceManagement/configurationPolicies/{0}/{1}' -f $id, $Child)] = 500
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant) -Keys @($key)
        (Get-BrRecon $backup $id).status | Should -Be 'ExportFailed'
        (Get-BrRecon $backup $id).message | Should -BeLike '*not complete*'
        @(Get-BrFiles $backup 'SettingsCatalogPolicy' | Where-Object { (Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json).object.id -eq $id }).Count | Should -Be 0
        $backup.Status | Should -Be 'Incomplete'
    }

    It 'a damaged journal: the registry cannot be trusted, the backup is Incomplete' {
        $run = Initialize-BrCreated -RunRoot $script:Root
        Set-BrJournal -RunFolder $run.RunFolder -Change { param($Lines) $Lines[0] = '{"seq":1, broken' }
        $registry = Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant
        @($registry.Problems).Count | Should -BeGreaterThan 0
        $backup = Invoke-BrBackup -Registry $registry
        $backup.Status | Should -Be 'Incomplete'
        (@($backup.Manifest.reconciliation.problems) -join ' ') | Should -BeLike '*cannot be trusted*'
    }

    It 'a creation whose outcome is unknown in the window: Incomplete until reconciled' {
        $run = Initialize-BrCreated -RunRoot $script:Root
        Set-BrJournal -RunFolder $run.RunFolder -Change { param($Lines) $keep = @($Lines | Select-Object -First 1); $Lines.Clear(); $Lines.AddRange([string[]]$keep) }
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant)
        $backup.Status | Should -Be 'Incomplete'
        (@($backup.Manifest.reconciliation.problems) -join ' ') | Should -BeLike '*outcome is not recorded*'
    }

    It 'a registry that gives one id with two types or two names is contradictory: Incomplete, nothing exported from it' {
        $run = Initialize-BrCreated -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        $registry = Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant
        $registry.Objects.Add([pscustomobject]@{ typeKey = 'DeviceComplianceScript'; id = $id; displayName = 'Another name'; origin = 'CampaignRegistry'; reference = 'x' })
        $backup = Invoke-BrBackup -Registry $registry
        (Get-BrRecon $backup $id).status | Should -Be 'Contradictory'
        $backup.Status | Should -Be 'Incomplete'
        @(Get-BrFiles $backup 'DeviceComplianceScript').Count | Should -Be 0
    }

    It 'several objects created by the same campaign and hidden from their lists: each backed up once, by its id' {
        $run = Initialize-BrCreated -RunRoot $script:Root -Keys $script:Several
        @($run.Items | Where-Object status -eq 'Succeeded').Count | Should -Be 4
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant) -Keys $script:Several
        @($backup.Manifest.reconciliation.items | Where-Object status -eq 'Reconciled').Count | Should -Be 4
        foreach ($typeKey in @('ScopeTag', 'AssignmentFilter', 'SettingsCatalogPolicy', 'DeviceComplianceScript')) {
            @(Get-BrFiles $backup $typeKey | Where-Object { (Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json).object.id -in @($run.Items.targetId) }).Count | Should -Be 1 -Because $typeKey
        }
        (Test-IbrBackupIntegrity -Path $backup.Path).Valid | Should -BeTrue
        $backup.Status | Should -Not -Be 'Incomplete'
    }

    It 'registry objects of types that are not selected are not read' {
        $null = Initialize-BrCreated -RunRoot $script:Root
        $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog -Key 'ScopeTag') -BackupRoot (Join-Path $TestDrive 'only-tags') -TenantId $script:TargetTenant -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant)
        @($backup.Manifest.reconciliation.items).Count | Should -Be 0
        @($script:IbrFakeStore.Requests | Where-Object { $_ -like ('GET beta {0}*' -f $script:Collection) }).Count | Should -Be 0
    }

    It 'outside the window (default 24 h) the list is the reference: old creations are not checked, old problems not raised' {
        $run = Initialize-BrCreated -RunRoot $script:Root
        Set-BrJournal -RunFolder $run.RunFolder -Change { param($Lines) $Lines.Add('{"seq":99, broken') ; $Lines.Add('{"seq":100}') }
        $later = Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant -Now ([datetime]::UtcNow.AddDays(3))
        @($later.Objects).Count | Should -Be 0
        @($later.Problems).Count | Should -Be 0
        @((Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant).Problems).Count | Should -BeGreaterThan 0
    }

    It 'a read-only session (BackupOnly profile) sends only GET requests, the registry included' {
        $null = Initialize-BrCreated -RunRoot $script:Root
        Set-IbrGraphSessionMode -Mode ReadOnly -Confirm:$false
        try {
            $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $script:Root -TenantId $script:TargetTenant)
            (@($backup.Manifest.reconciliation.items)[0]).status | Should -Be 'Reconciled'
            @($script:IbrFakeStore.Requests | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
            @($script:IbrFakeStore.Writes).Count | Should -Be 0
            { Invoke-IbrGraphRequest -Method POST -Uri $script:Collection -Api beta -Body @{ displayName = 'x' } } | Should -Throw '*read only*'
        }
        finally { Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false }
    }
}

Describe 'Same-tenant restore from a backup taken while the list lags (method ObjectId)' {
    It 'finds the object by its own id: Update, never a second Create' {
        $root = New-BrRoot
        $run = Initialize-BrCreated -RunRoot $root
        $id = [string]@($run.Items)[0].targetId
        $backup = Invoke-BrBackup -Registry (Get-IbrRegistryExpectedObject -RunRoot $root -TenantId $script:TargetTenant)
        $source = Import-IbrRestoreSource -Path $backup.Path -Catalog $script:Catalog
        $script:IbrFakeStore.Collections["beta $script:Collection"][$id]['publisher'] = 'Changed after the backup'
        $types = @($script:Catalog.types | Where-Object { $_.key -in @($source.Items.TypeKey) -or $_.referenceKind -in @('Group', 'ScopeTag', 'AssignmentFilter') })
        $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types $types) -TargetTenantId $script:TargetTenant -RunRoot $root
        $entry = Get-IbrMapEntry -Map $map -Kind 'DeviceComplianceScript' -Id $id
        if ($null -eq $entry) { $entry = @($map.Entries.Values | Where-Object { $_.sourceId -eq $id })[0] }
        $entry.method | Should -Be 'ObjectId'
        $entry.targetId | Should -Be $id
        $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode MissingAndUpdate -IncludeKey ('DeviceComplianceScript|' + $id) -TargetEnvironment Test -AllowUnvalidatedTypes
        @($plan.items)[0].action | Should -Be 'Update'
        $null = Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $script:Catalog -Map $map -RunRoot $root -Confirm:$false
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Path -eq $script:Collection }).Count | Should -Be 0
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'PATCH' -and $_.Path -eq ('{0}/{1}' -f $script:Collection, $id) }).Count | Should -Be 1
    }

    It 'an id that no longer exists stays Missing (HTTP 404): the object is created, once' {
        $root = New-BrRoot
        $run = Initialize-BrCreated -RunRoot $root -Visible
        $id = [string]@($run.Items)[0].targetId
        $backup = Invoke-BrBackup -Registry $null
        $source = Import-IbrRestoreSource -Path $backup.Path -Catalog $script:Catalog
        $script:IbrFakeStore.Collections["beta $script:Collection"].Remove($id)
        $types = @($script:Catalog.types | Where-Object { $_.key -in @($source.Items.TypeKey) -or $_.referenceKind -in @('Group', 'ScopeTag', 'AssignmentFilter') })
        $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types $types) -TargetTenantId $script:TargetTenant -RunRoot $root
        $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode MissingOnly -IncludeKey ('DeviceComplianceScript|' + $id) -TargetEnvironment Test -AllowUnvalidatedTypes
        @($plan.items)[0].action | Should -Be 'Create'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDwedOdsiJfPKq+
# 2Y7QnPPbcIJVx9cG55T6O5BOiMJqiqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIO/V+ccwosRLrPK0cp3IpJOPy9gWhz1omJQtzlVWufhHMA0GCSqG
# SIb3DQEBAQUABIIBgIBeL0gvuSo5Pbrk5rFtpirg+TSRG1pfXHJ2G/qws9vukJwi
# 1EQChha+Roqso7IMLdq4rUUjgZYElcNvgaol4bOfumdLe5OXc+mtRIDE+wQTZ3AR
# y9D+NWEt9bjbzpLr8jsZVKvLNnNaSUuwgyJtzvA1OC1OyZ0lSds4v9r3GLlsEyay
# TtBKpNYZS/1672AvOO+nk6XYyN+OVpiKmolKTZ9plzSHLHVOP443tovWNkNqP2jg
# OwJYEkeM60Lx1+9UaHuFpHc3s94y+bW1ZLnogQWK/FMNDpTISma8JFPtyMLGtX7j
# QmMGAhUX9/kLCOJcMeu2ZhMYN7s7Nx+3ZJCCQ7cxnBHlhLWaGyubBUSxBal9jHuC
# hlP4wOec8GCIIJGzEArAXWVJlp1rdUsAjImGENYRRGxVQVmsKDU/8Hu+exUHA4TL
# ThtVGmxktjVuns6RDqFU+2LzZ2DswyXBpUUFGx1WHOV/VG+Ml1MWKLvxtlEzG3Mf
# G79g9E7OjdkgquEpoaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MjNaMC8GCSqGSIb3DQEJBDEiBCA17QM30iYngV+oWYUAmzDuWC+Fy4pzon6N3UAX
# 2T5SYDANBgkqhkiG9w0BAQEFAASCAgAgyXKUZMHtBO/7mZ3NYcYNSXzgp19fTTVT
# YogmxoAZ0WbEnAQf1rLDSdNh3B49nbCvzO3aWdMAU0BcjJ7znolaKeLbixxlm6xN
# 9Eynu8B0T2L6DZQ9Y7LHtT2tyYGie1DOO4QSoxMUSNgEwZGCyMZoh3o6fCyRxxlB
# i5ycsDsRT89+98CycCON4eZza6+Komu+ZGLZzgZ9iofHmN4rnJ782+Bw7DEDeQpF
# 20Jm6xaDvDiqRAnpVmtTfbvymJ1AU5ZXMfA1Y6aYAkCy0aR0fTumNfBfCBhVMYfK
# zUq2UG5xIgtCfdUqm6bYdf1GPKgrrUZHTManl8msZqHXChHIRaFxfs35oARV2aWu
# zIcluZ7FsQnsGnWrtu7k2Of9Rtfc2+sdcLCTJEK2Z4XpXfwfYwpx+XZbCN7Ppbmf
# yOapUKPg0iHHIlOCkN609hhAQNi1BYPKVXoAVwlqtCrJaRHXPaQ2P/eZ67lSrsm6
# hIum/dh/JxlssA2S1DpeN29XOGVFmTwK/jOerp9OlbIPa0rE+iZXAg9alwos0fjr
# ZQ26IPT4pLNWk3O1xAEkoTN4H9dyQtW3beR68XjFNpqz9hkJVs1Qb7PhbUWHQROf
# njV/mkcF+NTh1ngnZF3tEc0yw+ccEtKtl3YJJBgiw8jRcggsuyTEFYFxXGbQMwza
# 3JcaiMotWg==
# SIG # End signature block
