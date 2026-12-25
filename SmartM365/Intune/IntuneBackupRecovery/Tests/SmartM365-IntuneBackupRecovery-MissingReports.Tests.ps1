#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of two restore checks: the ids and the device group of a device preparation
    policy (type 23), and the release of an expedited quality update that Microsoft must still
    offer (type 9). Fictitious data only.

.VERSION
    1.0.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('SmartM365.IntuneBackupRecovery.Core.psm1', 'SmartM365.IntuneBackupRecovery.Catalog.psm1', 'SmartM365.IntuneBackupRecovery.Graph.psm1', 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'SmartM365.IntuneBackupRecovery.Backup.psm1', 'SmartM365.IntuneBackupRecovery.Validate.psm1', 'SmartM365.IntuneBackupRecovery.Mapping.psm1', 'SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Join-Path $script:AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:OtherTenant = '99999999-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    function Get-TestType([string]$Key) { return @($script:Catalog.types | Where-Object key -eq $Key)[0] }

    # Backs up one object, then plans and runs its restore against a target that holds Target and the update catalog Release.
    function Invoke-CheckRun {
        param([string]$Key, $Object, [object[]]$Target, [object[]]$Release, [string]$Mode = 'MissingOnly', [string]$TargetTenant = $script:OtherTenant, [int]$CatalogError)
        $collection = 'beta ' + [string]@((Get-TestType $Key).endpoints)[0].path
        $seed = { param($Name, $Entries, $Updates) { param($store)
                $store.Collections[$Name] = [ordered]@{}
                foreach ($entry in @($Entries | Where-Object { $_ })) { $store.Collections[$Name][$entry.id] = $entry }
                $store.Collections['beta /deviceManagement/windowsUpdateCatalogItems'] = [ordered]@{}
                foreach ($entry in @($Updates | Where-Object { $_ })) { $store.Collections['beta /deviceManagement/windowsUpdateCatalogItems'][$entry.id] = $entry }
            }.GetNewClosure() }
        Initialize-IbrFakeWritableGraph -Empty -Mutate (& $seed $collection @($Object) @())
        $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types @(Get-TestType $Key) -BackupRoot $root -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 25, 9, 0, 0, [DateTimeKind]::Utc))
        $backupRequests = @($script:IbrFakeStore.Requests)
        Initialize-IbrFakeWritableGraph -Empty -Mutate (& $seed $collection $Target $Release)
        if ($CatalogError) { $script:IbrFakeStore.ErrorPatterns['^GET beta /deviceManagement/windowsUpdateCatalogItems'] = $CatalogError }
        $source = Import-IbrRestoreSource -Path $backup.Path -Catalog $script:Catalog
        $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types @(Get-TestType $Key)) -TargetTenantId $TargetTenant
        $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode $Mode -TargetEnvironment Test -AllowUnvalidatedTypes
        $reads = @($script:IbrFakeStore.Requests)
        $script:IbrFakeStore.Writes.Clear()
        [void](Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $root 'runs') -Confirm:$false)
        return [pscustomobject]@{ Item = @($plan.items)[0]; Envelope = @($source.Items)[0].Envelope; Writes = @($script:IbrFakeStore.Writes); Reads = $reads; BackupRequests = $backupRequests }
    }
}

AfterAll { Set-IbrGraphTransport -Transport $null }

Describe 'Device preparation policy: app, script and group ids (type 23)' {
    BeforeAll {
        $script:AppId = '5b2c7a10-0000-4000-8000-0000000000a1'
        function New-DppPolicy([string[]]$Value, [string]$Definition = 'enrollment_autopilot_dpp_allowedappids') {
            $settings = @([ordered]@{ id = '0'; settingInstance = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationSimpleSettingInstance'; settingDefinitionId = 'enrollment_autopilot_dpp_timeout'; simpleSettingValue = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationIntegerSettingValue'; value = 60 } } })
            if ($Value) {
                $settings += [ordered]@{ id = '1'; settingInstance = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationSimpleSettingCollectionInstance'; settingDefinitionId = $Definition
                        simpleSettingCollectionValue = @($Value | ForEach-Object { [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationStringSettingValue'; value = $_ } }) } }
            }
            return [ordered]@{ id = 'c0000023-0000-4000-8000-00000000a023'; name = 'Contoso device preparation'; platforms = 'windows10'; technologies = 'enrollment'; settingCount = $settings.Count; roleScopeTagIds = @('0'); templateReference = [ordered]@{ templateId = 'contoso_dpp_1'; templateFamily = 'enrollmentConfiguration' }; settings = $settings }
        }
        $script:DppKey = 'AutopilotDevicePreparationPolicy'
    }

    It 'blocks the restore to another tenant and sends nothing: <Case>' -ForEach @(
        @{ Case = 'app id in a JSON text'; Value = '{"id":"5b2c7a10-0000-4000-8000-0000000000a1","type":"#microsoft.graph.win32LobApp"}'; Definition = 'enrollment_autopilot_dpp_allowedappids' }
        @{ Case = 'app id alone'; Value = '5b2c7a10-0000-4000-8000-0000000000a1'; Definition = 'enrollment_autopilot_dpp_allowedappids' }
        @{ Case = 'script id'; Value = '5B2C7A10-0000-4000-8000-0000000000A1'; Definition = 'enrollment_autopilot_dpp_allowedscriptids' }
        @{ Case = 'second value of the list'; Value = @('', '{ "id" : "5b2c7a10-0000-4000-8000-0000000000a1" }'); Definition = 'enrollment_autopilot_dpp_allowedappids' }
    ) {
        $result = Invoke-CheckRun -Key $script:DppKey -Object (New-DppPolicy $Value $Definition)
        $result.Item.action | Should -Be 'Blocked'
        $result.Item.reasons -join ' ' | Should -BeLike "*Setting $Definition holds the id of an app, a script or a group of the source tenant*"
        $result.Writes.Count | Should -Be 0
    }

    It 'restores a policy without any id to another tenant and says that the device group is not restored' {
        $result = Invoke-CheckRun -Key $script:DppKey -Object (New-DppPolicy @())
        $result.Item.action | Should -Be 'Create'
        @($result.Item.limitations | Where-Object { $_ -like 'The device group of this policy*' }).Count | Should -Be 1
        @($result.Item.limitations | Where-Object { $_ -like '*sent as saved*' }).Count | Should -Be 0
    }

    It 'does not take the empty id for a reference' {
        (Invoke-CheckRun -Key $script:DppKey -Object (New-DppPolicy @('00000000-0000-0000-0000-000000000000'))).Item.action | Should -Be 'Create'
    }

    It 'keeps the ids in the same tenant and says that they are not checked' {
        $result = Invoke-CheckRun -Key $script:DppKey -Object (New-DppPolicy @($script:AppId)) -TargetTenant $script:SourceTenant
        $result.Item.action | Should -Be 'Create'
        @($result.Item.limitations | Where-Object { $_ -like '*enrollment_autopilot_dpp_allowedappids*sent as saved*' }).Count | Should -Be 1
        @($result.Item.limitations | Where-Object { $_ -like 'The device group of this policy*' }).Count | Should -Be 1
    }

    It 'says at backup that the device group is not saved, with GET requests only' {
        $result = Invoke-CheckRun -Key $script:DppKey -Object (New-DppPolicy @())
        @($result.Envelope.ibr.warnings | Where-Object { $_ -like 'The device group of this policy*' }).Count | Should -Be 1
        @($result.BackupRequests | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
    }

    It 'changes nothing for another Settings Catalog policy that holds the same JSON text' {
        $policy = New-DppPolicy @('{"id":"5b2c7a10-0000-4000-8000-0000000000a1"}') 'contoso_text'
        $policy.templateReference = [ordered]@{ templateId = ''; templateFamily = 'none' }
        $result = Invoke-CheckRun -Key 'SettingsCatalogPolicy' -Object $policy
        $result.Item.action | Should -Be 'Create'
        @(@($result.Item.limitations) + @($result.Envelope.ibr.warnings) | Where-Object { $_ -like '*device group*' }).Count | Should -Be 0
    }
}

Describe 'Expedited quality update: release still offered by Microsoft (type 9)' {
    BeforeAll {
        function New-Expedite([string]$Release, [int]$Days = 1) { return [ordered]@{ id = 'c0000009-0000-4000-8000-00000000a009'; displayName = 'Contoso expedite'; description = ''; roleScopeTagIds = @('0'); expeditedUpdateSettings = [ordered]@{ qualityUpdateRelease = $Release; daysUntilForcedReboot = $Days } } }
        function New-Release([string]$Id, [string]$Date, [bool]$Expeditable = $true, [string]$Kind = 'Quality') {
            $entry = [ordered]@{ '@odata.type' = "#microsoft.graph.windows${Kind}UpdateCatalogItem"; id = $Id; displayName = "Contoso $Id"; releaseDateTime = $Date }
            if ($Kind -eq 'Quality') { $entry['isExpeditable'] = $Expeditable }
            return $entry
        }
        $script:Offered = @((New-Release 'r1' '2026-12-08T18:00:00Z'), (New-Release 'r2' '2026-11-10T18:00:00Z'), (New-Release 'r3' '2026-09-08T18:00:00Z' $false), (New-Release 'f1' '2026-08-01T00:00:00Z' $true 'Feature'))
    }

    It 'plans <Expected>: <Case>' -ForEach @(
        @{ Case = 'release offered'; Release = '2026-11-10T18:00:00Z'; Expected = 'Create'; Text = '' }
        @{ Case = 'same instant, other notation'; Release = '2026-11-10T19:00:00.0000000+01:00'; Expected = 'Create'; Text = '' }
        @{ Case = 'same day, other time'; Release = '2026-11-10T00:00:00Z'; Expected = 'Create'; Text = '*another time*' }
        @{ Case = 'release withdrawn'; Release = '2026-07-14T18:00:00Z'; Expected = 'Blocked'; Text = '*no longer offers*2026-07-14*' }
        @{ Case = 'release offered but not as expedited'; Release = '2026-09-08T18:00:00Z'; Expected = 'Blocked'; Text = '*no longer offers*2026-09-08*' }
        @{ Case = 'date of a feature update'; Release = '2026-08-01T00:00:00Z'; Expected = 'Blocked'; Text = '*no longer offers*2026-08-01*' }
        @{ Case = 'not a date'; Release = 'soon'; Expected = 'Blocked'; Text = '*is not a date*' }
    ) {
        $result = Invoke-CheckRun -Key 'QualityUpdateProfile' -Object (New-Expedite $Release) -Release $script:Offered
        $result.Item.action | Should -Be $Expected
        $said = @(@($result.Item.reasons) + @($result.Item.limitations)) -join ' '
        if ($Text) { $said | Should -BeLike $Text } else { $said | Should -Not -Match 'release' }
        @($result.Writes | Where-Object Method -eq 'POST').Count | Should -Be ([int]($Expected -eq 'Create'))
    }

    It 'never takes an update catalog that cannot be read for a release still offered: <Case>' -ForEach @(@{ Case = 'refused'; Code = 403; Items = $true }, @{ Case = 'no quality update'; Code = 0; Items = $false }) {
        $result = Invoke-CheckRun -Key 'QualityUpdateProfile' -Object (New-Expedite '2026-11-10T18:00:00Z') -Release $(if ($Items) { $script:Offered }) -CatalogError $Code
        $result.Item.action | Should -Be 'Blocked'
        $result.Item.reasons -join ' ' | Should -BeLike '*cannot tell whether*'
        $result.Writes.Count | Should -Be 0
    }

    It 'checks an update too, and reads nothing for assignments only' {
        $old = New-Expedite '2026-07-14T18:00:00Z'
        (Invoke-CheckRun -Key 'QualityUpdateProfile' -Object $old -Target @(New-Expedite '2026-12-08T18:00:00Z') -Release $script:Offered -Mode MissingAndUpdate).Item.action | Should -Be 'Blocked'
        $assign = Invoke-CheckRun -Key 'QualityUpdateProfile' -Object $old -Target @(New-Expedite '2026-12-08T18:00:00Z') -Release $script:Offered -Mode AssignmentsOnly
        $assign.Item.action | Should -Not -Be 'Blocked'
        @($assign.Reads | Where-Object { $_ -like '*windowsUpdateCatalogItems*' }).Count | Should -Be 0
    }

    It 'may read the update catalog and never write to it' {
        $destination = Get-IbrGraphDestination -Catalog $script:Catalog
        $destination.Read | Should -Contain '/beta/deviceManagement/windowsUpdateCatalogItems'
        $destination.Write | Should -Not -Contain '/beta/deviceManagement/windowsUpdateCatalogItems'
    }
}
