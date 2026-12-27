#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the reusable settings (type 41) and of the policies whose settings point to them by
    their id (types 4, 13 and 16): Linux compliance script, firewall address group. Fake tenant only.
.VERSION
    1.1.0
.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($name in 'Core', 'Catalog', 'Graph', 'Seal', 'Adapters', 'Protection', 'Backup', 'Validate', 'Mapping', 'Restore') {
        $folder = if ($name -eq 'Adapters') { Join-Path $script:AppRoot 'Modules\Adapters' } else { Join-Path $script:AppRoot 'Modules' }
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCANGQ3ztHb+8cKG
# 8k3BDAAOXG5suEndCGDexC0kYtk80KCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIJpXYysyshKW1xmgPskreBubHEA/543kWKytc4YlGmwBMA0GCSqG
# SIb3DQEBAQUABIIBgBpX8c50ssn292qPybORtlqIv+L+iuhvQjD5MSElyj9QlNhM
# 6YHUFeKjsUtVT/LLpAMZiffDal1GwHP8MkA4UlDsH8+iqCUB57QSB48oWwOLfhmC
# XZTGcK15io6gn2D56ow1xYck9f7G91N1m7utvpafTo0AXXJX2GCzsrUed+N/S+hs
# dmOiwwaLGtvFqVpi6RTVQg66RIB1GakY2+EnG+eDkAsTyilp+R5RolTEVPd31dLY
# 5BzdJvd1/xb5PWpc6R2CKCcPcObjlLfsNe8eZ5OJsefTbfKOua0COVLXM0yKbbUw
# 79JVoH+5XGKx9SvVH14fcXoC08GjJJzGT651LfjwVBpv1uFJ01fkCvkmijIdElZt
# jLZf8503x2mno8RjIFpj7bSgkUPFcTC/7eWy4b6WA98JqFftLPhmZ59NIYvfDLRM
# k/M4wwKotSEDXCOsJOPnRs0vI+ZDNMrZNJ3b6A+sXL26DdIX/mDKj9rbTx3g/Hgm
# 1il5/2N0YwEueE+uK6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzJaMC8GCSqGSIb3DQEJBDEiBCCexdO9LX/2aYZ/Os1SCXrEneNTCTCGSbJtD/YS
# tsjDdDANBgkqhkiG9w0BAQEFAASCAgCIjelPbaNyxxFsI+tAqW4pRx417KG1puK8
# itEh7gUDSH1ITxXxR5G+GeoSrGdc1mSZZEMdI7o+CWYuiL/6bR1EbzL4NE9CRuLO
# RFr3V+pqDsehBsERo3q5F18i4ZO4697mAFfwwkaVeaK6QOlBLsVvO6T/Cwi4ZhuY
# iTIl6cGDH7w9R+9uT7lHzLhsfDq3tTn8ftFopit76cHXjBTMjuUmCyDO/zerDScQ
# KLDL/nZ5oawnLwe5PF2yB/i6YtErFv6fsnyWoN+S5p60uaDgI3T7o6PnmGeHicIZ
# 64OSo/ckryeEZqGgHhXaUf7pLE0LQSSMTzMRuKN3dQ05NLKdG9SqrdboY0r6krQm
# bei7LFRVdRf9Azb59GigZJhcDE2P4HmE3USmeaN9IebIdpHC+Gt3oJekYsFf2yYB
# n/XAzn+sU9CBECqsYxt08v22g3pH/j5VSuEj5OsvgouqKy0/O/7EudVD++v4mHKF
# HVVWk8JhGOt3Pt6Zi6CinDaSK9iKtmeJpxbq0AJMArdYZbA/BPtoLrAtK1W7cR0n
# eJzkyE9fEoyB6msVBzeI4/ysEFeb1J7OY7p/osvU1q7Z8UVC1K+B84Tkt0JMaelr
# k5Mc6x+FsI1U7GLLpOLjYx+WOJChRjUzzE4DMmEVZcShER4bT5BDvLZgP6rPMnJL
# i4yBS+pRig==
# SIG # End signature block
