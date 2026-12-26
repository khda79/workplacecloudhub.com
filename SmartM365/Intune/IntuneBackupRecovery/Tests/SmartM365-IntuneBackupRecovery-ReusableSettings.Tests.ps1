#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the reusable settings (type 41) and of the policies whose settings point to them by
    their id (types 4, 13 and 16): Linux compliance script, firewall address group. Fake tenant only.
.VERSION
    1.0.0
.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($name in 'Core', 'Catalog', 'Graph', 'Seal', 'Adapters', 'Protection', 'Backup', 'Validate', 'Mapping', 'Restore') {
        $folder = if ($name -eq 'Adapters') { Join-Path $script:AppRoot 'Adapters' } else { $script:AppRoot }
        Import-Module (Join-Path $folder ('SmartM365.IntuneBackupRecovery.{0}.psm1' -f $name)) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:ScriptId = 'ca000001-1a2b-4c3d-8e4f-5a6b7c8d9e01'
    $script:GroupId = 'ca000002-1a2b-4c3d-8e4f-5a6b7c8d9e02'
    $script:TargetScriptId = 'cb000001-1a2b-4c3d-8e4f-5a6b7c8d9e01'
    $script:Keys = @('ReusableSetting', 'SettingsCatalogPolicy', 'SettingsCatalogCompliancePolicy', 'EndpointSecurityPolicy')
    $script:P = '#microsoft.graph.deviceManagementConfiguration'

    function New-TestReusable([string]$Id, [string]$Name, [string]$Definition = 'linux_customcompliance_discoveryscript_reusablesetting', [string]$Value = 'ZWNobyAne30n') {
        return [ordered]@{ id = $Id; displayName = $Name; description = 'Fictitious'; settingDefinitionId = $Definition; version = 3; referencingConfigurationPolicyCount = 1; createdDateTime = '2026-12-01T09:00:00Z'; lastModifiedDateTime = '2026-12-01T09:00:00Z'
            settingInstance = [ordered]@{ '@odata.type' = $script:P + 'SimpleSettingInstance'; settingDefinitionId = $Definition; simpleSettingValue = [ordered]@{ '@odata.type' = $script:P + 'StringSettingValue'; value = $Value } } }
    }
    # A real address group: its first value is an id that Intune gives itself.
    function New-TestAddressGroup([string]$Id, [string]$InnerId, [string]$Keyword = 'contoso') {
        $definition = 'vendor_msft_firewall_mdmstore_dynamickeywords_addresses_{id}'
        $group = New-TestReusable $Id 'Contoso addresses' $definition
        $child = { param($Name, $Value) [ordered]@{ '@odata.type' = $script:P + 'SimpleSettingInstance'; settingDefinitionId = $definition + $Name; simpleSettingValue = [ordered]@{ '@odata.type' = $script:P + 'StringSettingValue'; value = $Value } } }
        $group.settingInstance = [ordered]@{ '@odata.type' = $script:P + 'GroupSettingCollectionInstance'; settingDefinitionId = $definition; groupSettingCollectionValue = @([ordered]@{ children = @((& $child '_id' $InnerId), (& $child '_keyword' $Keyword)) }) }
        return $group
    }
    function New-TestPolicy([string]$Id, [string]$Name, [string]$Family, $Instance) {
        return [ordered]@{ id = $Id; name = $Name; description = ''; platforms = 'linux'; technologies = 'linuxMdm'; settingCount = 1; roleScopeTagIds = @('0'); templateReference = [ordered]@{ templateId = ''; templateFamily = $Family }; assignments = @(); settings = @([ordered]@{ id = '0'; settingInstance = $Instance }) }
    }
    # Linux compliance: the script is under a choice. Firewall: the groups are a list inside a rule.
    function Get-TestLinux([string]$Id, [string]$Kind = 'ReferenceSettingValue') {
        return [ordered]@{ '@odata.type' = $script:P + 'ChoiceSettingInstance'; settingDefinitionId = 'linux_customcompliance_required'; choiceSettingValue = [ordered]@{ '@odata.type' = $script:P + 'ChoiceSettingValue'; value = 'linux_customcompliance_required_true'; children = @(
                    [ordered]@{ '@odata.type' = $script:P + 'SimpleSettingInstance'; settingDefinitionId = 'linux_customcompliance_discoveryscript'; simpleSettingValue = [ordered]@{ '@odata.type' = $script:P + $Kind; value = $Id } }) } }
    }
    function Get-TestFirewall([string[]]$Id) {
        return [ordered]@{ '@odata.type' = $script:P + 'GroupSettingCollectionInstance'; settingDefinitionId = 'vendor_msft_firewall_mdmstore_firewallrules_{firewallrulename}'; groupSettingCollectionValue = @([ordered]@{ children = @([ordered]@{ '@odata.type' = $script:P + 'SimpleSettingCollectionInstance'; settingDefinitionId = 'vendor_msft_firewall_mdmstore_firewallrules_{firewallrulename}_remoteaddressdynamickeywords'
                            simpleSettingCollectionValue = @($Id | ForEach-Object { [ordered]@{ '@odata.type' = $script:P + 'ReferenceSettingValue'; value = $_ } }) }) }) }
    }
    function Set-TestTenant([object[]]$Reusable = @(), [object[]]$Compliance = @(), [object[]]$Policy = @()) {
        $seed = { param($store)
            foreach ($pair in @(@('reusablePolicySettings', $Reusable), @('compliancePolicies', $Compliance), @('configurationPolicies', $Policy))) {
                $collection = 'beta /deviceManagement/' + $pair[0]
                $store.Collections[$collection] = [ordered]@{}
                foreach ($entry in @($pair[1] | Where-Object { $_ })) { $store.Collections[$collection][$entry.id] = $entry }
            }
        }.GetNewClosure()
        Initialize-IbrFakeWritableGraph -Empty -Mutate $seed
    }
    function New-TestSource([string[]]$Type = $script:Keys, [string]$Kind = 'ReferenceSettingValue') {
        Set-TestTenant -Reusable @((New-TestReusable $script:ScriptId 'Contoso script'), (New-TestReusable $script:GroupId 'Contoso addresses' 'vendor_msft_firewall_mdmstore_dynamickeywords_addresses_{id}' 'x')) `
            -Compliance @(New-TestPolicy 'cc000001-1a2b-4c3d-8e4f-5a6b7c8d9e01' 'Contoso Linux' 'none' (Get-TestLinux $script:ScriptId $Kind)) `
            -Policy @((New-TestPolicy 'cd000001-1a2b-4c3d-8e4f-5a6b7c8d9e01' 'Contoso firewall' 'endpointSecurityFirewall' (Get-TestFirewall $script:GroupId, $script:ScriptId)), (New-TestPolicy 'ce000001-1a2b-4c3d-8e4f-5a6b7c8d9e01' 'Contoso catalog' 'none' (Get-TestLinux $script:ScriptId $Kind)))
        $script:Backup = Invoke-IbrBackup -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object key -in $Type) -BackupRoot (Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))) -TenantId $script:SourceTenant
        return (Import-IbrRestoreSource -Path $script:Backup.Path -Catalog $script:Catalog)
    }
    function New-TestPlan($Source, [string]$Tenant = $script:TargetTenant, [string[]]$Include = $script:Keys, $Mapping = $null, [string]$Mode = 'MissingOnly') {
        $script:Map = New-IbrReferenceMap -Source $Source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object key -in ($script:Keys + 'ScopeTag'))) -TargetTenantId $Tenant -MappingFile $Mapping -RunRoot (Join-Path $TestDrive 'runs')
        return (New-IbrRestorePlan -Source $Source -Catalog $script:Catalog -Map $script:Map -Mode $Mode -IncludeType $Include -TargetEnvironment Test -AllowUnvalidatedTypes)
    }
    function Invoke-TestPlan($Plan, $Source) { return (Invoke-IbrRestorePlan -Plan $Plan -Source $Source -Catalog $script:Catalog -Map $script:Map -RunRoot (Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))) -Confirm:$false) }
    # Body of the creation of a policy, as it was sent.
    function Get-TestSent([string]$Name) { return (@($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and (ConvertTo-Json $_.Body -Depth 40 -Compress) -like "*`"name`":`"$Name`"*" })[0].Body | ConvertTo-Json -Depth 40 | ConvertFrom-Json) }
    function Get-TestStored([string]$Collection, [string]$Name) { return @($script:IbrFakeStore.Collections["beta /deviceManagement/$Collection"].Values | Where-Object { $_['displayName'] -eq $Name -or $_['name'] -eq $Name })[0] }
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Reusable settings and the policies that use them' {
    It 'saves them, with the references of the policies and their names' {
        $source = New-TestSource
        $script:Backup.Status | Should -Be 'Complete'
        @($source.Items | Where-Object TypeKey -eq 'ReusableSetting').Count | Should -Be 2
        $firewall = @($source.Items | Where-Object TypeKey -eq 'EndpointSecurityPolicy')[0]
        @($firewall.Envelope.ibr.references | Where-Object kind -eq 'ReusableSetting' | ForEach-Object id) | Should -Be @($script:GroupId, $script:ScriptId)
        $source.References.ReusableSetting.($script:ScriptId).displayName | Should -Be 'Contoso script'
    }

    It 'reads their content, which Graph gives only when it is named, and fails the object without it' {
        $source = New-TestSource
        foreach ($item in @($source.Items | Where-Object TypeKey -eq 'ReusableSetting')) { $item.Envelope.object.settingInstance.simpleSettingValue.value | Should -Not -BeNullOrEmpty }
        $type = @($script:Catalog.types | Where-Object key -eq 'ReusableSetting')[0]
        $item = $source.Items | Where-Object TypeKey -eq 'ReusableSetting' | Select-Object -First 1
        $item.Envelope.object.PSObject.Properties.Remove('settingInstance')
        (Test-IbrBackupItem -Envelope $item.Envelope -Type $type) -join ' ' | Should -BeLike '*settingInstance*'
        $script:IbrFakeStore.Collections['beta /deviceManagement/reusablePolicySettings'][$script:ScriptId].Remove('settingInstance')
        $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types @($type) -BackupRoot (Join-Path $TestDrive 'empty') -TenantId $script:SourceTenant
        $backup.Status | Should -Be 'Incomplete'
        @($backup.Manifest.types)[0].failed | Should -Be 1
    }

    It 'creates them first in another tenant, and the policies with the new ids' {
        $source = New-TestSource
        Set-TestTenant
        $plan = New-TestPlan $source
        @($plan.items | Where-Object action -ne 'Create').Count | Should -Be 0
        $run = Invoke-TestPlan $plan $source
        [int]$run.Report.counts.Failed | Should -Be 0
        $scriptId = (Get-TestStored 'reusablePolicySettings' 'Contoso script').id
        $groupId = (Get-TestStored 'reusablePolicySettings' 'Contoso addresses').id
        $scriptId | Should -Not -Be $script:ScriptId
        (Get-TestSent 'Contoso Linux').settings[0].settingInstance.choiceSettingValue.children[0].simpleSettingValue.value | Should -Be $scriptId
        (Get-TestSent 'Contoso catalog').settings[0].settingInstance.choiceSettingValue.children[0].simpleSettingValue.value | Should -Be $scriptId
        @((Get-TestSent 'Contoso firewall').settings[0].settingInstance.groupSettingCollectionValue[0].children[0].simpleSettingCollectionValue | ForEach-Object { $_.value }) | Should -Be @($groupId, $scriptId)
        $sent = @($script:IbrFakeStore.Writes | ForEach-Object { ConvertTo-Json $_ -Depth 40 -Compress }) -join "`n"
        $sent | Should -Not -Match $script:ScriptId
        $sent | Should -Not -Match 'referencingConfigurationPolicyCount'

        $again = New-TestPlan $source -Mode MissingAndUpdate
        [void](Invoke-TestPlan $again $source)
        @($script:IbrFakeStore.Writes | Where-Object Method -in 'PUT', 'PATCH').Count | Should -Be 0 -Because 'nothing changed'

        (Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false).Status | Should -Be 'Completed'
        $script:IbrFakeStore.Collections['beta /deviceManagement/reusablePolicySettings'].Count | Should -Be 0
    }

    It 'changes one with PUT: Intune refuses PATCH, against its documentation (HTTP 400, test tenant, 2026-12-26)' {
        $source = New-TestSource
        Set-TestTenant -Reusable @(New-TestReusable $script:TargetScriptId 'Contoso script' -Value 'b2xk')
        [void](Invoke-TestPlan (New-TestPlan $source -Include 'ReusableSetting' -Mode MissingAndUpdate) $source)
        $write = @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like "*/$($script:TargetScriptId)" })
        $write.Method | Should -Be 'PUT'
        $write.Body.settingInstance.simpleSettingValue.value | Should -Be 'ZWNobyAne30n'
    }

    It 'accepts the id that Intune gives to a new address group, and keeps the one of the target when it changes it' {
        $sourceInner = '{7d1c0000-0000-4000-8000-000000000011}'
        $targetInner = '{7d1c0000-0000-4000-8000-000000000022}'
        Set-TestTenant -Reusable @(New-TestAddressGroup $script:GroupId $sourceInner)
        $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object key -eq 'ReusableSetting') -BackupRoot (Join-Path $TestDrive 'group') -TenantId $script:SourceTenant
        $source = Import-IbrRestoreSource -Path $backup.Path -Catalog $script:Catalog
        Set-TestTenant
        $created = Invoke-TestPlan (New-TestPlan $source -Include 'ReusableSetting') $source
        @($created.Report.items)[0].validation.status | Should -Be 'Verified'
        (@($created.Report.items)[0].validation.normalized -join ' ') | Should -BeLike '*id given by Intune*'

        # Only the id differs: nothing to write. Another value differs: one PUT, with the id of the target.
        Set-TestTenant -Reusable @(New-TestAddressGroup $script:TargetScriptId $targetInner)
        [void](Invoke-TestPlan (New-TestPlan $source -Include 'ReusableSetting' -Mode MissingAndUpdate) $source)
        $script:IbrFakeStore.Writes.Count | Should -Be 0
        Set-TestTenant -Reusable @(New-TestAddressGroup $script:TargetScriptId $targetInner 'older')
        $changed = Invoke-TestPlan (New-TestPlan $source -Include 'ReusableSetting' -Mode MissingAndUpdate) $source
        $write = @($script:IbrFakeStore.Writes)
        $write.Method | Should -Be 'PUT'
        @($write[0].Body.settingInstance.groupSettingCollectionValue[0].children | ForEach-Object { $_.simpleSettingValue.value }) | Should -Be @($targetInner, 'contoso')
        @($changed.Report.items)[0].validation.status | Should -Be 'Verified'
    }

    It 'still reports another difference, and an id that is not one' {
        $type = @($script:Catalog.types | Where-Object key -eq 'ReusableSetting')[0]
        $read = { param($Inner, $Keyword) New-TestAddressGroup $script:GroupId $Inner $Keyword | ConvertTo-Json -Depth 20 | ConvertFrom-Json }
        $one = & $read '{7d1c0000-0000-4000-8000-000000000011}' 'contoso'
        @(Get-IbrRestoreDifference -Type $type -ExpectedObject $one -ActualObject (& $read '{7d1c0000-0000-4000-8000-000000000022}' 'contoso')).Count | Should -Be 0
        @(Get-IbrRestoreDifference -Type $type -ExpectedObject $one -ActualObject (& $read '{7d1c0000-0000-4000-8000-000000000022}' 'other')).Count | Should -Be 1
        @(Get-IbrRestoreDifference -Type $type -ExpectedObject $one -ActualObject (& $read 'text' 'contoso')).Count | Should -Be 1
        $one.settingInstance.groupSettingCollectionValue[0].children[0].simpleSettingValue.value | Should -Be '{7d1c0000-0000-4000-8000-000000000011}'
    }

    It 'saves a visionOS profile that Intune does not list, from the policy that uses it, and creates both again' {
        $profileId = 'cf000001-1a2b-4c3d-8e4f-5a6b7c8d9e01'
        $instance = [ordered]@{ '@odata.type' = $script:P + 'SimpleSettingInstance'; settingDefinitionId = 'apple_customprofile_profile'; simpleSettingValue = [ordered]@{ '@odata.type' = $script:P + 'ReferenceSettingValue'; value = $profileId } }
        $policy = { New-TestPolicy 'cd000009-1a2b-4c3d-8e4f-5a6b7c8d9e01' 'Contoso visionOS' 'none' $instance }
        $save = { Invoke-IbrBackup -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object key -in 'SettingsCatalogPolicy', 'ReusableSetting') -BackupRoot (Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))) -TenantId $script:SourceTenant }
        Set-TestTenant -Reusable @(New-TestReusable $profileId 'Contoso profile' 'apple_customprofile_profile_referred_setting' 'eA==') -Policy @(& $policy)
        $backup = & $save
        $backup.Status | Should -Be 'Complete'
        @($backup.Manifest.types | Where-Object key -eq 'ReusableSetting')[0].count | Should -Be 1
        $source = Import-IbrRestoreSource -Path $backup.Path -Catalog $script:Catalog
        Set-TestTenant
        $run = Invoke-TestPlan (New-TestPlan $source -Include 'SettingsCatalogPolicy', 'ReusableSetting') $source
        @($run.Report.items | ForEach-Object { $_.validation.status }) | Should -Be @('Verified', 'Verified')
        (Get-TestSent 'Contoso visionOS').settings[0].settingInstance.simpleSettingValue.value | Should -Be @($script:IbrFakeStore.Collections['beta /deviceManagement/reusablePolicySettings'].Keys)[0]

        # Its content differs in the target: nothing is sent, and the report says why.
        Set-TestTenant -Reusable @(New-TestReusable $profileId 'Contoso profile' 'apple_customprofile_profile_referred_setting' 'eQ==') -Policy @(& $policy)
        $run = Invoke-TestPlan (New-TestPlan $source -Tenant $script:SourceTenant -Include 'ReusableSetting' -Mode MissingAndUpdate) $source
        $script:IbrFakeStore.Writes.Count | Should -Be 0
        (@($run.Report.items)[0].limitations -join ' ') | Should -BeLike '*settingInstance differs*cannot be changed by an update*'

        # The policy names a profile that is gone, then one that cannot be read.
        Set-TestTenant -Policy @(& $policy)
        $gone = & $save
        $gone.Status | Should -Be 'CompletedWithWarnings'
        ($gone.Manifest.warnings -join ' ') | Should -BeLike "*$profileId*not found*"
        $script:IbrFakeStore.ErrorPatterns["GET beta /deviceManagement/reusablePolicySettings/$profileId"] = 403
        $refused = & $save
        $refused.Status | Should -Be 'Incomplete'
        @($refused.Manifest.types | Where-Object key -eq 'ReusableSetting')[0].failed | Should -Be 1
    }

    It 'uses the one of the target with the same name and the same definition' {
        $source = New-TestSource
        Set-TestTenant -Reusable @(New-TestReusable $script:TargetScriptId 'Contoso script')
        $plan = New-TestPlan $source -Include 'SettingsCatalogCompliancePolicy'
        $plan.items[0].action | Should -Be 'Create'
        [void](Invoke-TestPlan $plan $source)
        (Get-TestSent 'Contoso Linux').settings[0].settingInstance.choiceSettingValue.children[0].simpleSettingValue.value | Should -Be $script:TargetScriptId
    }

    It 'blocks the policy and sends nothing when <Case>' -ForEach @(
        @{ Case = 'the reusable setting is absent and not selected'; Target = { } }
        @{ Case = 'the one of the same name has another definition'; Target = { New-TestReusable $script:TargetScriptId 'Contoso script' 'other_definition' } }
        @{ Case = 'two have the same name'; Target = { New-TestReusable $script:TargetScriptId 'Contoso script'; New-TestReusable 'cb000009-1a2b-4c3d-8e4f-5a6b7c8d9e09' 'Contoso script' } }
    ) {
        $source = New-TestSource
        Set-TestTenant -Reusable @(& $Target)
        $plan = New-TestPlan $source -Include 'SettingsCatalogCompliancePolicy'
        $plan.items[0].action | Should -Be 'Blocked'
        $plan.items[0].reasons -join ' ' | Should -BeLike "*ReusableSetting 'Contoso script' cannot be resolved*"
        @($script:IbrFakeStore.Writes).Count | Should -Be 0
    }

    It 'still blocks the policy of a backup made before: the setting was not saved, unless the mapping file names it' {
        $source = New-TestSource -Type 'SettingsCatalogCompliancePolicy'
        foreach ($item in $source.Items) { $item.Envelope.ibr.references = @($item.Envelope.ibr.references | Where-Object kind -ne 'ReusableSetting') }
        Set-TestTenant -Reusable @(New-TestReusable $script:TargetScriptId 'Contoso script')
        (New-TestPlan $source).items[0].action | Should -Be 'Blocked'
        @($script:IbrFakeStore.Writes).Count | Should -Be 0

        # The file of the backup itself without the reference: it is found again when the backup is opened.
        $source = Import-IbrRestoreSource -Path $script:Backup.Path -Catalog $script:Catalog
        $mapping = [pscustomobject]@{ entries = @([pscustomobject]@{ kind = 'ReusableSetting'; sourceId = $script:ScriptId; targetId = $script:TargetScriptId }) }
        $plan = New-TestPlan $source -Mapping $mapping
        $plan.items[0].action | Should -Be 'Create'
    }

    It 'follows an id saved as plain text only when the backup has the reusable setting' {
        $source = New-TestSource -Kind 'StringSettingValue'
        Set-TestTenant
        $plan = New-TestPlan $source
        @($plan.items | Where-Object action -ne 'Create').Count | Should -Be 0
        [void](Invoke-TestPlan $plan $source)
        (Get-TestSent 'Contoso Linux').settings[0].settingInstance.choiceSettingValue.children[0].simpleSettingValue.value | Should -Be (Get-TestStored 'reusablePolicySettings' 'Contoso script').id
    }

    It 'creates a deleted one again in its own tenant, and the policy follows it' {
        $source = New-TestSource
        Set-TestTenant
        $plan = New-TestPlan $source -Tenant $script:SourceTenant
        @($plan.items | Where-Object action -ne 'Create').Count | Should -Be 0
        [void](Invoke-TestPlan $plan $source)
        (Get-TestSent 'Contoso Linux').settings[0].settingInstance.choiceSettingValue.children[0].simpleSettingValue.value | Should -Be (Get-TestStored 'reusablePolicySettings' 'Contoso script').id
    }
}
