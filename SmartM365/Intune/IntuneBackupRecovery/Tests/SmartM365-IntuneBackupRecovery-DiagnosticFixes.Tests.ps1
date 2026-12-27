#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the corrections demonstrated by the cleanup12 diagnostic reads (test tenant,
    2026-12-21): assignments of shell and custom attribute scripts read with $expand (types 19
    and 21), all-zero filter id equal to no filter (type 20), scheduledActionsForRule expanded
    on Settings Catalog compliance (type 13), ruleName not returned by Graph (type 12) and the
    template references of the synthetic Defender antivirus policy (type 16).

.VERSION
    0.3.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1', 'Tools\GlobalCampaign\SmartM365.IntuneBackupRecovery.GlobalCampaign.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:CatalogPath = Join-Path $script:AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json'
    $script:Catalog = Import-IbrCatalog -Path $script:CatalogPath -KnownAdapters (Get-IbrAdapterName)
    function Get-TestType([string]$Key) { return @($script:Catalog.types | Where-Object key -eq $Key)[0] }

    $script:ScriptId = 'c0000019-0000-4000-8000-00000000a019'
    $script:Assignment = [ordered]@{ id = 'c0000019-0000-4000-8000-00000000a019:7f49825f-0000-4000-8000-000000000001'; target = [ordered]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = '7f49825f-0000-4000-8000-000000000001'; deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none' } }
    function Invoke-ScriptExport([string]$Key, [string]$Collection, [hashtable]$Item) {
        $script:Uris = [Collections.Generic.List[string]]::new()
        $body = $Item | ConvertTo-Json -Depth 8
        $uris = $script:Uris
        Set-IbrGraphTransport -Transport { param($M, $U, $B) $uris.Add(('{0} {1}' -f $M, $U)); return $body }.GetNewClosure()
        try { return Export-IbrItem -Type (Get-TestType $Key) -ListItem ([pscustomobject]@{ id = $script:ScriptId }) -EndpointPath $Collection }
        finally { Set-IbrGraphTransport -Transport $null }
    }
    function New-ScriptBody([object[]]$Assignments, [switch]$NoExpansion, [switch]$Paged) {
        $item = [ordered]@{ id = $script:ScriptId; displayName = 'Contoso shell script'; description = 'Fictitious.'; scriptContent = 'IyEvYmluL3NoCmV4aXQgMAo='; fileName = 'contoso.sh'; runAsAccount = 'user'; roleScopeTagIds = @('0') }
        if (-not $NoExpansion) { $item['assignments'] = @($Assignments) }
        if ($Paged) { $item['assignments@odata.nextLink'] = 'https://graph.microsoft.com/beta/deviceManagement/deviceShellScripts/next' }
        return $item
    }
}

AfterAll { Set-IbrGraphTransport -Transport $null }

Describe 'Types 19 and 21: assignments read with $expand on the item' {
    It 'declares the expand read for the shell and custom attribute scripts and the policy sets only' {
        (Get-TestType 'ShellScript').assignments.read | Should -Be 'expand'
        (Get-TestType 'CustomAttributeScript').assignments.read | Should -Be 'expand'
        (Get-TestType 'PolicySet').assignments.read | Should -Be 'expand'
        foreach ($type in @($script:Catalog.types | Where-Object { $_.key -notin @('ShellScript', 'CustomAttributeScript', 'PolicySet') -and $null -ne $_.assignments })) {
            [string](Get-IbrObjectPropertyOrDefault $type.assignments 'read' 'path') | Should -Be 'path' -Because $type.key
        }
    }

    It 'reads the assignments from the expansion and never calls the assignments segment' -ForEach @(
        @{ Key = 'ShellScript'; Collection = '/deviceManagement/deviceShellScripts' }
        @{ Key = 'CustomAttributeScript'; Collection = '/deviceManagement/deviceCustomAttributeShellScripts' }
    ) {
        $item = Invoke-ScriptExport -Key $Key -Collection $Collection -Item (New-ScriptBody -Assignments @($script:Assignment))
        @($item.Assignments).Count | Should -Be 1
        @($item.Assignments)[0].target.groupId | Should -Be '7f49825f-0000-4000-8000-000000000001'
        @($script:Uris | Where-Object { $_ -match '/assignments(\?|$)' }).Count | Should -Be 0
        @($script:Uris | Where-Object { $_ -match ('^GET .*{0}/{1}\?\$expand=assignments$' -f [regex]::Escape($Collection), $script:ScriptId) }).Count | Should -Be 1
        @($script:Uris | ForEach-Object { $_.Substring(0, $_.IndexOf(' ')) } | Sort-Object -Unique) | Should -Be @('GET')
    }

    It 'returns an empty list when the expansion is empty' {
        $item = Invoke-ScriptExport -Key 'ShellScript' -Collection '/deviceManagement/deviceShellScripts' -Item (New-ScriptBody -Assignments @())
        @($item.Assignments).Count | Should -Be 0
    }

    It 'refuses a read without the expansion (never taken as no assignment)' {
        { Invoke-ScriptExport -Key 'ShellScript' -Collection '/deviceManagement/deviceShellScripts' -Item (New-ScriptBody -NoExpansion) } | Should -Throw '*no assignments expansion*'
    }

    It 'refuses a paged expansion (never taken as the full list)' {
        { Invoke-ScriptExport -Key 'ShellScript' -Collection '/deviceManagement/deviceShellScripts' -Item (New-ScriptBody -Assignments @($script:Assignment) -Paged) } | Should -Throw '*paged*'
    }

    It 'refuses an unknown assignments read mode in the catalog' {
        $document = Get-Content -LiteralPath $script:CatalogPath -Raw | ConvertFrom-Json
        @($document.types | Where-Object key -eq 'ShellScript')[0].assignments.read = 'segment'
        $path = Join-Path $TestDrive 'catalog-read.json'
        $document | ConvertTo-Json -Depth 100 | Set-Content -LiteralPath $path -Encoding utf8
        { Import-IbrCatalog -Path $path -KnownAdapters (Get-IbrAdapterName) } | Should -Throw '*assignments.read must be path or expand*'
    }
}

Describe 'Type 20: the all-zero filter id means no filter' {
    It 'gives the same key to an empty, a null and an all-zero filter id' {
        $base = @{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = '7f49825f-0000-4000-8000-000000000001'; deviceAndAppManagementAssignmentFilterType = 'none' }
        $keys = foreach ($filterId in @($null, '', '00000000-0000-0000-0000-000000000000')) {
            $target = [pscustomobject]($base + @{ deviceAndAppManagementAssignmentFilterId = $filterId })
            Get-IbrAssignmentKey -Assignment ([pscustomobject]@{ target = $target })
        }
        @($keys | Sort-Object -Unique).Count | Should -Be 1
    }

    It 'keeps a real filter id in the key' {
        $make = { param($filterId) Get-IbrAssignmentKey -Assignment ([pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = '7f49825f-0000-4000-8000-000000000001'; deviceAndAppManagementAssignmentFilterId = $filterId; deviceAndAppManagementAssignmentFilterType = 'include' } }) }
        (& $make '30482c5f-0000-4000-8000-000000000002') | Should -Not -Be (& $make '00000000-0000-0000-0000-000000000000')
    }

    It 'finds no missing assignment when the read returns the all-zero filter id' {
        $expected = @([pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = 'c47429b1-0000-4000-8000-000000000003'; deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none' } })
        $actual = @([pscustomobject]@{ id = 'x'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = 'c47429b1-0000-4000-8000-000000000003'; deviceAndAppManagementAssignmentFilterId = '00000000-0000-0000-0000-000000000000'; deviceAndAppManagementAssignmentFilterType = 'none' } })
        $diff = Compare-IbrAssignmentSet -Expected $expected -Actual $actual
        @($diff.missing).Count | Should -Be 0
        @($diff.extra).Count | Should -Be 0
    }
}

Describe 'Types 12 and 13: scheduled actions of compliance policies' {
    It 'expands scheduledActionsForRule on Settings Catalog compliance (type 13), as on type 12' {
        (Get-TestType 'SettingsCatalogCompliancePolicy').itemExpand | Should -Be 'scheduledActionsForRule($expand=scheduledActionConfigurations)'
        (Get-TestType 'CompliancePolicy').itemExpand | Should -Be 'scheduledActionsForRule($expand=scheduledActionConfigurations)'
    }

    It 'ignores only the ruleName that Graph never returns (type 12)' {
        $type = Get-TestType 'CompliancePolicy'
        @($type.restore.compareIgnore) | Should -Contain 'scheduledActionsForRule[].ruleName'
        $type.restore.compareIgnoreReason | Should -Not -BeNullOrEmpty
        $expected = [pscustomobject][ordered]@{ '@odata.type' = '#microsoft.graph.windows10CompliancePolicy'; displayName = 'Contoso compliance'; scheduledActionsForRule = @([pscustomobject][ordered]@{ ruleName = 'PasswordRequired'; scheduledActionConfigurations = @([pscustomobject][ordered]@{ actionType = 'block'; gracePeriodHours = 0 }) }) }
        $actual = [pscustomobject][ordered]@{ '@odata.type' = '#microsoft.graph.windows10CompliancePolicy'; displayName = 'Contoso compliance'; scheduledActionsForRule = @([pscustomobject][ordered]@{ id = 'a'; ruleName = $null; scheduledActionConfigurations = @([pscustomobject][ordered]@{ id = 'b'; actionType = 'block'; gracePeriodHours = 0 }) }) }
        @(Get-IbrRestoreDifference -Type $type -ExpectedObject $expected -ActualObject $actual).Count | Should -Be 0
        $actual.scheduledActionsForRule[0].scheduledActionConfigurations[0].gracePeriodHours = 24
        @(Get-IbrRestoreDifference -Type $type -ExpectedObject $expected -ActualObject $actual).Count | Should -Be 1
    }
}

Describe 'Global campaign synthetic data (types 12 and 16)' {
    BeforeAll { $script:Definitions = @(Get-IbrGlobalTypeDefinition) }

    It 'builds the type 12 rule without ruleName, as Graph returns it' {
        $built = & (@($script:Definitions | Where-Object Key -eq 'CompliancePolicy')[0].Build) 'G1' 'e0000012-0000-4000-8000-00000000a012'
        $built.Object.scheduledActionsForRule[0].ruleName | Should -BeNullOrEmpty
    }

    It 'builds the type 16 setting with the template references of template 804339ad..._1' {
        $built = & (@($script:Definitions | Where-Object Key -eq 'EndpointSecurityPolicy')[0].Build) 'G1' 'e0000016-0000-4000-8000-00000000a016'
        $built.Object.templateReference.templateId | Should -Be '804339ad-1553-4478-a742-138fb5807418_1'
        $instance = @($built.Children.Values)[0][0].settingInstance
        $instance.settingDefinitionId | Should -Be 'device_vendor_msft_policy_config_defender_allowrealtimemonitoring'
        $instance.settingInstanceTemplateReference.settingInstanceTemplateId | Should -Be 'f0790e28-9231-4d37-8f44-84bb47ca1b3e'
        $instance.choiceSettingValue.settingValueTemplateReference.settingValueTemplateId | Should -Be '0492c452-1069-4b91-9363-93b8e006ab12'
        $instance.choiceSettingValue.settingValueTemplateReference.useTemplateDefault | Should -BeFalse
    }
}

Describe 'Types 7 and 11: properties Intune refuses in an update (probe13 bisection)' {
    It 'keeps them on create, drops them on update, and still compares them' -ForEach @(
        @{ Key = 'WindowsUpdateRing'; Paths = @('qualityUpdatesPauseStartDate', 'featureUpdatesPauseStartDate'); Object = @{ '@odata.type' = '#microsoft.graph.windowsUpdateForBusinessConfiguration'; displayName = 'Contoso ring'; description = 'Fictitious.'; qualityUpdatesPauseStartDate = '0001-01-01'; featureUpdatesPauseStartDate = '0001-01-01'; qualityUpdatesDeferralPeriodInDays = 1 } }
        @{ Key = 'DriverUpdateProfile'; Paths = @('approvalType'); Object = @{ displayName = 'Contoso driver'; description = 'Fictitious.'; approvalType = 'manual'; roleScopeTagIds = @('0') } }
    ) {
        $type = Get-TestType $Key
        @(@($type.restore.createOnly) | ForEach-Object path) | Should -Be $Paths
        foreach ($rule in @($type.restore.createOnly)) { $rule.reason | Should -Match 'probe13' }
        $object = [pscustomobject]$Object
        $create = ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Create
        $update = ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Update
        foreach ($path in $Paths) {
            $create.PSObject.Properties.Name | Should -Contain $path
            $update.PSObject.Properties.Name | Should -Not -Contain $path
        }
        $update.PSObject.Properties.Name | Should -Contain 'description'
        $actual = $object | ConvertTo-Json -Depth 5 | ConvertFrom-Json
        $actual.($Paths[0]) = 'automatic'
        @(Get-IbrRestoreDifference -Type $type -ExpectedObject $object -ActualObject $actual | ForEach-Object path) | Should -Contain $Paths[0]
    }
}

Describe 'Type 29: match key @odata.type omitted by Graph on a typed collection (global-run12 idempotence)' {
    It 'matches an object read from iosManagedAppProtections without @odata.type' {
        $key = @('displayName', '@odata.type')
        $source = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.iosManagedAppProtection'; displayName = 'Contoso iOS app protection' }
        $read = [pscustomobject]@{ id = 'T_x'; displayName = 'Contoso iOS app protection' }
        Get-IbrMatchValue -InputObject $read -MatchKey $key -Endpoint '/deviceAppManagement/iosManagedAppProtections' | Should -Be (Get-IbrMatchValue -InputObject $source -MatchKey $key)
        Get-IbrMatchValue -InputObject $read -MatchKey $key -Endpoint '/deviceAppManagement/androidManagedAppProtections' | Should -Not -Be (Get-IbrMatchValue -InputObject $source -MatchKey $key)
        Get-IbrMatchValue -InputObject $read -MatchKey $key | Should -Not -Be (Get-IbrMatchValue -InputObject $source -MatchKey $key)
    }

    It 'never replaces an @odata.type that Graph returns' {
        $read = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.androidManagedAppProtection'; displayName = 'Contoso' }
        Get-IbrMatchValue -InputObject $read -MatchKey @('displayName', '@odata.type') -Endpoint '/deviceAppManagement/iosManagedAppProtections' | Should -Match 'androidmanagedappprotection'
    }

    It 'finds the created object in the target inventory: no second creation' {
        $type = Get-TestType 'AppProtectionPolicy'
        $source = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.iosManagedAppProtection'; id = 'T_source'; displayName = 'Contoso iOS app protection' }
        $listed = [pscustomobject]@{ id = 'T_target'; displayName = 'Contoso iOS app protection'; __ibrEndpoint = '/deviceAppManagement/iosManagedAppProtections' }
        $inventory = [pscustomobject]@{ Items = @{ AppProtectionPolicy = [Collections.Generic.List[object]]::new() }; Errors = @{} }
        $inventory.Items['AppProtectionPolicy'].Add($listed)
        $entry = [pscustomobject][ordered]@{ kind = 'AppProtectionPolicy'; sourceId = 'T_source'; sourceName = 'Contoso iOS app protection'; targetId = ''; targetName = ''; targetType = ''; method = 'None'; status = 'Missing'; candidates = 0; reason = '' }
        $source | Add-Member -NotePropertyName '__ibrTypeKey' -NotePropertyValue 'AppProtectionPolicy'
        Find-IbrInventoryMatch -Inventory $inventory -Types @($type) -Entry $entry -SourceObject $source -SameTenant $false
        $entry.targetId | Should -Be 'T_target'
        $entry.status | Should -Be 'Mapped'
    }
}

Describe 'Type 21: customAttributeName returned as null by Graph (global-run12 validation)' {
    It 'is not compared and is documented as a limitation' {
        $type = Get-TestType 'CustomAttributeScript'
        @($type.restore.compareIgnore) | Should -Contain 'customAttributeName'
        @($type.knownLimitations) -join ' ' | Should -Match 'customAttributeName'
        $expected = [pscustomobject]@{ displayName = 'Contoso attribute'; customAttributeName = 'ContosoAttr'; customAttributeType = 'string' }
        $actual = [pscustomobject]@{ displayName = 'Contoso attribute'; customAttributeName = $null; customAttributeType = 'string' }
        @(Get-IbrRestoreDifference -Type $type -ExpectedObject $expected -ActualObject $actual).Count | Should -Be 0
        $actual.customAttributeType = 'integer'
        @(Get-IbrRestoreDifference -Type $type -ExpectedObject $expected -ActualObject $actual).Count | Should -Be 1
    }
}

Describe 'Type 21: displayName refused in every update (probe24 and probe25)' {
    It 'sends displayName on create only, never in the update PATCH' {
        $type = Get-TestType 'CustomAttributeScript'
        @($type.restore.createOnly | ForEach-Object path) | Should -Contain 'displayName'
        $object = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.deviceCustomAttributeShellScript'; displayName = 'Contoso attribute'; description = 'Changed.'; customAttributeType = 'string'; scriptContent = 'ZWNobyAx'; runAsAccount = 'system'; fileName = 'a.sh'; roleScopeTagIds = @('0') }
        $update = ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Update
        @($update.PSObject.Properties.Name) | Should -Not -Contain 'displayName'
        @($update.PSObject.Properties.Name) | Should -Contain 'description'
        $create = ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Create
        @($create.PSObject.Properties.Name) | Should -Contain 'displayName'
    }
}

Describe 'Type 21: customAttributeName and customAttributeType refused in every update (probe26)' {
    BeforeAll {
        $script:AttrObject = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.deviceCustomAttributeShellScript'; displayName = 'Contoso attribute'; description = 'Changed.'; customAttributeName = 'ContosoAttr'; customAttributeType = 'string'; scriptContent = 'ZWNobyAx'; runAsAccount = 'system'; fileName = 'a.sh'; roleScopeTagIds = @('0') }
    }

    It 'updates with the properties Intune accepts only, and creates with all of them' {
        $type = Get-TestType 'CustomAttributeScript'
        $update = ConvertTo-IbrWriteBody -InputObject $script:AttrObject -Type $type -Operation Update
        @($update.PSObject.Properties.Name | Where-Object { $_ -ne '@odata.type' } | Sort-Object) | Should -Be @('description', 'fileName', 'roleScopeTagIds', 'runAsAccount', 'scriptContent')
        $create = ConvertTo-IbrWriteBody -InputObject $script:AttrObject -Type $type -Operation Create
        foreach ($name in @('displayName', 'customAttributeName', 'customAttributeType')) { @($create.PSObject.Properties.Name) | Should -Contain $name }
        @(Test-IbrRestoreSpec -Type $type).Count | Should -Be 0
    }

    It 'reports a different attribute type as needing a new object, and never the name that Graph returns as null' {
        $type = Get-TestType 'CustomAttributeScript'
        $current = $script:AttrObject | ConvertTo-Json -Depth 5 | ConvertFrom-Json
        $current.customAttributeName = $null
        @(Resolve-IbrCreateOnlyDifference -Type $type -Object ($script:AttrObject | ConvertTo-Json -Depth 5 | ConvertFrom-Json) -CurrentObject $current).Count | Should -Be 0
        $current.customAttributeType = 'integer'
        $messages = @(Resolve-IbrCreateOnlyDifference -Type $type -Object ($script:AttrObject | ConvertTo-Json -Depth 5 | ConvertFrom-Json) -CurrentObject $current)
        $messages.Count | Should -Be 1
        $messages[0] | Should -BeLike 'customAttributeType differs between the backup and the target*never recreates it automatically.'
    }
}

Describe 'Type 24: exclusion assignments refused before any write (f2-wavea, 2026-12-22)' {
    BeforeAll {
        $script:EspCollection = 'beta /deviceManagement/deviceEnrollmentConfigurations'
        $script:EspGroups = @(
            [ordered]@{ id = '1d0c0000-0000-4000-8000-00000000e001'; displayName = 'Contoso Devices'; mailNickname = 'contoso-devices'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }
            [ordered]@{ id = '1d0c0000-0000-4000-8000-00000000e002'; displayName = 'Contoso Excluded'; mailNickname = 'contoso-excluded'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }
        )
        function New-TestAssignment([string]$GroupId, [switch]$Exclude) {
            $kind = if ($Exclude) { '#microsoft.graph.exclusionGroupAssignmentTarget' } else { '#microsoft.graph.groupAssignmentTarget' }
            return [pscustomobject]@{ id = "x_$GroupId"; target = [pscustomobject]@{ '@odata.type' = $kind; groupId = $GroupId; deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none' } }
        }
        function Get-EspRun([switch]$WithExclusion, [string]$Mode = 'MissingOnly', [string]$AssignmentMode = 'Merge', [switch]$SkipUnresolved, [switch]$Execute, [switch]$Existing) {
            $type = Get-TestType 'EnrollmentStatusPage'
            $key = $script:EspCollection
            $page = [ordered]@{ '@odata.type' = '#microsoft.graph.windows10EnrollmentCompletionPageConfiguration'; id = 'c0000024-0000-4000-8000-00000000a024_Windows10EnrollmentCompletionPageConfiguration'; displayName = 'Contoso ESP exclusion'; description = 'Fictitious.'; priority = 1; showInstallationProgress = $true; selectedMobileAppIds = @(); roleScopeTagIds = @('0') }
            $seed = { param($store) $store.Collections[$key] = [ordered]@{}; $store.Collections[$key][$page.id] = $page }.GetNewClosure()
            Initialize-IbrFakeWritableGraph -Empty -Groups $script:EspGroups -Mutate $seed
            $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
            $backup = (Invoke-IbrBackup -Catalog $script:Catalog -Types @($type) -BackupRoot $root -TenantId '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64' -Timestamp ([datetime]::new(2026, 12, 22, 9, 0, 0, [DateTimeKind]::Utc))).Path
            if ($Existing) { Initialize-IbrFakeWritableGraph -Empty -Groups $script:EspGroups -Mutate $seed } else { Initialize-IbrFakeWritableGraph -Empty -Groups $script:EspGroups }
            $source = Import-IbrRestoreSource -Path $backup -Catalog $script:Catalog
            $item = @($source.Items | Where-Object TypeKey -eq 'EnrollmentStatusPage')[0]
            $item.Assignments = @((New-TestAssignment $script:EspGroups[0].id)) + @(if ($WithExclusion) { New-TestAssignment $script:EspGroups[1].id -Exclude })
            $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($type)
            $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
            $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode $Mode -AssignmentMode $AssignmentMode -TargetEnvironment Test -AllowUnvalidatedTypes -SkipUnresolvedAssignments:$SkipUnresolved
            $script:IbrFakeStore.Writes.Clear()
            if ($Execute) { [void](Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $root 'runs') -Confirm:$false) }
            return @($plan.items | Where-Object typeKey -eq 'EnrollmentStatusPage')[0]
        }
    }

    It 'refuses exclusions for the enrollment configurations only (types 24, 38 and 39), with their limitation' {
        foreach ($key in @('EnrollmentStatusPage', 'EnrollmentRestriction', 'EnrollmentSetting')) { @((Get-TestType $key).restore.assign.refusedTargets | ForEach-Object odataType) | Should -Be @('#microsoft.graph.exclusionGroupAssignmentTarget') }
        @((Get-TestType 'EnrollmentStatusPage').knownLimitations) -join ' ' | Should -Match 'Exclusion assignments are refused'
        foreach ($type in @($script:Catalog.types | Where-Object { $_.key -notin @('EnrollmentStatusPage', 'EnrollmentRestriction', 'EnrollmentSetting') -and $null -ne $_.restore -and $null -ne $_.restore.assign })) {
            @(Get-IbrRefusedAssignmentTarget -Assignment @(New-TestAssignment 'g' -Exclude) -Type $type) | Should -BeNullOrEmpty -Because $type.key
        }
    }

    It 'blocks the whole object and sends nothing: <Mode> <AssignmentMode>, existing <Existing>' -ForEach @(
        @{ Mode = 'MissingOnly'; AssignmentMode = 'Merge'; Existing = $false }
        @{ Mode = 'MissingAndUpdate'; AssignmentMode = 'Merge'; Existing = $true }
        @{ Mode = 'AssignmentsOnly'; AssignmentMode = 'Merge'; Existing = $true }
        @{ Mode = 'AssignmentsOnly'; AssignmentMode = 'Replace'; Existing = $true }
    ) {
        $item = Get-EspRun -WithExclusion -Mode $Mode -AssignmentMode $AssignmentMode -Existing:$Existing -Execute
        $item.action | Should -Be 'Blocked'
        $item.reasons -join ' ' | Should -Match 'stores it as an included group'
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }

    It 'is not bypassed by -SkipUnresolvedAssignments' {
        (Get-EspRun -WithExclusion -SkipUnresolved).action | Should -Be 'Blocked'
    }

    It 'still creates and assigns a page with included groups only' {
        (Get-EspRun -Execute).action | Should -Be 'Create'
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Path -match '/assign$' }).Count | Should -Be 1
    }

    It 'refuses the write itself, whatever the caller (resume, rollback)' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:EspGroups
        $script:IbrFakeStore.Writes.Clear()
        { Set-IbrTargetAssignment -Type (Get-TestType 'EnrollmentStatusPage') -EndpointPath '/deviceManagement/deviceEnrollmentConfigurations' -TargetId 'x' -Assignment @(New-TestAssignment 'g' -Exclude) -Confirm:$false } | Should -Throw '*Assignments not sent*'
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }

    It 'gives the campaign page two included groups in G3, no exclusion' {
        $list = @(New-IbrGlobalAssignment -Variant G3 -ObjectId 'x' -Kind (@(Get-IbrGlobalTypeDefinition | Where-Object Key -eq 'EnrollmentStatusPage')[0].Assign))
        $list.Count | Should -Be 2
        @($list | Where-Object { $_.target['@odata.type'] -ne '#microsoft.graph.groupAssignmentTarget' }) | Should -BeNullOrEmpty
    }
}

Describe 'Type 5: update of the definition values (f4-run4, 2026-12-22)' {
    BeforeAll {
        $script:AdmxPath = '/deviceManagement/groupPolicyConfigurations'
        function New-AdmxValue([string]$DefinitionId, [bool]$Enabled, [string]$Value) {
            $presentation = @(if ($Value) { [ordered]@{ '@odata.type' = '#microsoft.graph.groupPolicyPresentationValueText'; id = [guid]::NewGuid().ToString(); value = $Value; presentation = [ordered]@{ '@odata.type' = '#microsoft.graph.groupPolicyPresentationTextBox'; id = "p-$DefinitionId" } } })
            return [ordered]@{ id = [guid]::NewGuid().ToString(); enabled = $Enabled; configurationType = 'policy'; definition = [ordered]@{ id = $DefinitionId }; presentationValues = $presentation }
        }
        function Invoke-AdmxUpdate($Current, $Wanted) {
            $id = 'ad000000-0000-4000-8000-000000000005'
            $path = $script:AdmxPath
            $childList = ${function:Get-IbrFakeChildList}
            $seed = { param($store)
                $store.Collections["beta $path"] = [ordered]@{ $id = [ordered]@{ id = $id; displayName = 'Contoso ADMX'; description = ''; roleScopeTagIds = @('0') } }
                $list = & $childList -ItemKey "beta $path/$id" -Suffix 'definitionValues' -Create
                foreach ($value in @($Current)) { if ($null -ne $value) { $list.Add($value) } }
            }.GetNewClosure()
            Initialize-IbrFakeWritableGraph -Empty -Mutate $seed
            $script:IbrFakeStore.Writes.Clear()
            $object = [pscustomobject]@{ displayName = 'Contoso ADMX'; description = 'changed'; roleScopeTagIds = @('0'); definitionValues = @($Wanted) } | ConvertTo-Json -Depth 12 | ConvertFrom-Json
            $context = @{ Operation = 'Update'; EndpointPath = $path; TargetId = $id; Object = $object; MapId = { param($Kind, $Id) $Id } }
            $adapter = Get-TestType 'AdministrativeTemplate'
            InModuleScope SmartM365.IntuneBackupRecovery.Adapters -Parameters @{ T = $adapter; C = $context; O = $object } { param($T, $C, $O) [void](Invoke-IbrAdapterHook -Type $T -Hook 'AfterWrite' -Arguments @($null, [pscustomobject]@{ object = $O }, $T, $C)) }
            $script:AdmxWrite = @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like '*updateDefinitionValues' })
            return @(Get-IbrFakeChild -CollectionPath $path -Id $id -Suffix 'definitionValues')
        }
    }

    It 'updates the definitions already set, adds the new one and deletes the one left, in one request' {
        $current = @((New-AdmxValue 'd-text' $true 'old'), (New-AdmxValue 'd-gone' $true 'x'), (New-AdmxValue 'd-off' $true 'y'))
        $wanted = @((New-AdmxValue 'd-text' $true 'new'), (New-AdmxValue 'd-off' $false ''), (New-AdmxValue 'd-new' $true 'z'))
        $after = Invoke-AdmxUpdate $current $wanted
        $script:AdmxWrite.Count | Should -Be 1
        $body = $script:AdmxWrite[0].Body | ConvertTo-Json -Depth 12 | ConvertFrom-Json
        @($body.updated.id) | Should -Be @($current[0].id, $current[2].id)
        $body.updated[0].presentationValues[0].id | Should -Be $current[0].presentationValues[0].id
        @($body.deletedIds) | Should -Be @($current[1].id)
        @($body.added).Count | Should -Be 1
        @($body.added[0].PSObject.Properties.Name) | Should -Not -Contain 'id'
        @($after | ForEach-Object { [string]$_.definition.id } | Sort-Object) | Should -Be @('d-new', 'd-off', 'd-text')
        @($after | Where-Object { $_.definition.id -eq 'd-text' })[0].presentationValues[0].value | Should -Be 'new'
        @($after | Where-Object { $_.definition.id -eq 'd-off' })[0].enabled | Should -BeFalse
    }

    It 'never deletes and adds the same definition' {
        [void](Invoke-AdmxUpdate @((New-AdmxValue 'd-text' $true 'old')) @((New-AdmxValue 'd-text' $true 'new')))
        $body = $script:AdmxWrite[0].Body | ConvertTo-Json -Depth 12 | ConvertFrom-Json
        @($body.deletedIds).Count | Should -Be 0
        @($body.added).Count | Should -Be 0
        @($body.updated).Count | Should -Be 1
    }

    It 'deletes every value when the backup has none, and sends nothing when there is none on both sides' {
        @(Invoke-AdmxUpdate @((New-AdmxValue 'd-text' $true 'old')) @() | Where-Object { $null -ne $_ }).Count | Should -Be 0
        @(($script:AdmxWrite[0].Body | ConvertTo-Json -Depth 12 | ConvertFrom-Json).deletedIds).Count | Should -Be 1
        [void](Invoke-AdmxUpdate @() @())
        $script:AdmxWrite.Count | Should -Be 0
    }
}

Describe 'Types 8, 10, 11: all devices and dropped filters refused before any write (f2-all, f2-date, 2026-12-22)' {
    BeforeAll {
        $script:UpdGroup = [ordered]@{ id = '1d0c0000-0000-4000-8000-00000000e011'; displayName = 'Contoso Devices'; mailNickname = 'contoso-devices'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }
        $script:UpdFilter = [ordered]@{ id = 'f1000000-0000-4000-8000-00000000e012'; displayName = 'Contoso filter'; platform = 'windows10AndLater'; rule = '(device.deviceName -startsWith "CONTOSO")'; roleScopeTags = @('0') }
        $script:UpdObject = @{
            FeatureUpdateProfile = [ordered]@{ id = 'c0000008-0000-4000-8000-00000000a008'; displayName = 'Contoso feature update'; featureUpdateVersion = 'Windows 11, version 24H2'; roleScopeTagIds = @('0') }
            QualityUpdatePolicy  = [ordered]@{ id = 'c0000010-0000-4000-8000-00000000a010'; displayName = 'Contoso hotpatch'; hotpatchEnabled = $true; roleScopeTagIds = @('0') }
            DriverUpdateProfile  = [ordered]@{ id = 'c0000011-0000-4000-8000-00000000a011'; displayName = 'Contoso drivers'; approvalType = 'manual'; roleScopeTagIds = @('0') }
        }
        function New-UpdAssignment([string]$Case) {
            $target = [ordered]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = $script:UpdGroup.id; deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none' }
            switch ($Case) {
                'AllDevices' { $target.Remove('groupId'); $target['@odata.type'] = '#microsoft.graph.allDevicesAssignmentTarget' }
                'AllUsers' { $target.Remove('groupId'); $target['@odata.type'] = '#microsoft.graph.allLicensedUsersAssignmentTarget' }
                'FilterInclude' { $target.deviceAndAppManagementAssignmentFilterId = $script:UpdFilter.id; $target.deviceAndAppManagementAssignmentFilterType = 'include' }
                'FilterExclude' { $target.deviceAndAppManagementAssignmentFilterId = $script:UpdFilter.id; $target.deviceAndAppManagementAssignmentFilterType = 'exclude' }
                'ZeroFilter' { $target.deviceAndAppManagementAssignmentFilterId = '00000000-0000-0000-0000-000000000000' }
            }
            return [pscustomobject]@{ id = "x_$Case"; target = [pscustomobject]$target }
        }
        function Get-UpdRun([string]$Key, [string[]]$Case, [string]$Mode = 'MissingOnly', [string]$AssignmentMode = 'Merge', [switch]$Existing, [switch]$SkipUnresolved) {
            $type = Get-TestType $Key
            $types = @($type, (Get-TestType 'AssignmentFilter'))
            $collection = 'beta ' + [string]@($type.endpoints)[0].path
            $object = $script:UpdObject[$Key]
            $filter = $script:UpdFilter
            $seedFilter = { param($store) $store.Collections['beta /deviceManagement/assignmentFilters'] = [ordered]@{}; $store.Collections['beta /deviceManagement/assignmentFilters'][$filter.id] = $filter }.GetNewClosure()
            $seedAll = { param($store) & $seedFilter $store; $store.Collections[$collection] = [ordered]@{}; $store.Collections[$collection][$object.id] = $object }.GetNewClosure()
            Initialize-IbrFakeWritableGraph -Empty -Groups @($script:UpdGroup) -Mutate $seedAll
            $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
            $tenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
            $backup = (Invoke-IbrBackup -Catalog $script:Catalog -Types $types -BackupRoot $root -TenantId $tenant -Timestamp ([datetime]::new(2026, 12, 22, 9, 0, 0, [DateTimeKind]::Utc))).Path
            Initialize-IbrFakeWritableGraph -Empty -Groups @($script:UpdGroup) -Mutate $(if ($Existing) { $seedAll } else { $seedFilter })
            $source = Import-IbrRestoreSource -Path $backup -Catalog $script:Catalog
            @($source.Items | Where-Object TypeKey -eq $Key)[0].Assignments = @($Case | ForEach-Object { New-UpdAssignment $_ })
            $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types $types) -TargetTenantId $tenant
            $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode $Mode -AssignmentMode $AssignmentMode -IncludeType $Key -TargetEnvironment Test -SkipUnresolvedAssignments:$SkipUnresolved
            $script:IbrFakeStore.Writes.Clear()
            [void](Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $root 'runs') -Confirm:$false)
            return @($plan.items | Where-Object typeKey -eq $Key)[0]
        }
    }

    It 'declares the rules for these types only: all devices for 8, 10, 11; filters for 10, 11' {
        $withAssign = @($script:Catalog.types | Where-Object { $null -ne $_.restore -and $null -ne $_.restore.assign })
        @($withAssign | Where-Object { @(Get-IbrRefusedAssignmentTarget -Assignment @(New-UpdAssignment 'AllDevices') -Type $_).Count } | ForEach-Object key | Sort-Object) | Should -Be @('DriverUpdateProfile', 'FeatureUpdateProfile', 'QualityUpdatePolicy')
        @($withAssign | Where-Object { @(Get-IbrRefusedAssignmentTarget -Assignment @(New-UpdAssignment 'FilterInclude') -Type $_).Count } | ForEach-Object key | Sort-Object) | Should -Be @('DriverUpdateProfile', 'QualityUpdatePolicy')
        foreach ($type in $withAssign) {
            foreach ($case in @('Group', 'AllUsers', 'ZeroFilter')) { @(Get-IbrRefusedAssignmentTarget -Assignment @(New-UpdAssignment $case) -Type $type) | Should -BeNullOrEmpty -Because "$($type.key) $case" }
        }
        foreach ($key in @('FeatureUpdateProfile', 'QualityUpdatePolicy', 'DriverUpdateProfile')) { @((Get-TestType $key).knownLimitations) -join ' ' | Should -Match 'all devices is blocked before any write' }
    }

    It 'blocks <Key> with <Case> and sends nothing: <Mode> <AssignmentMode>, existing <Existing>' -ForEach @(
        foreach ($row in @(@('FeatureUpdateProfile', 'AllDevices', 'HTTP 400'), @('QualityUpdatePolicy', 'AllDevices', 'HTTP 400'), @('DriverUpdateProfile', 'AllDevices', 'HTTP 400'), @('QualityUpdatePolicy', 'FilterInclude', 'whole group'), @('QualityUpdatePolicy', 'FilterExclude', 'whole group'), @('DriverUpdateProfile', 'FilterInclude', 'whole group'), @('DriverUpdateProfile', 'FilterExclude', 'whole group'))) {
            foreach ($run in @(@('MissingOnly', 'Merge', $false), @('MissingAndUpdate', 'Merge', $true), @('AssignmentsOnly', 'Merge', $true), @('AssignmentsOnly', 'Replace', $true))) {
                @{ Key = $row[0]; Case = $row[1]; Text = $row[2]; Mode = $run[0]; AssignmentMode = $run[1]; Existing = $run[2] }
            }
        }
    ) {
        $item = Get-UpdRun -Key $Key -Case $Case -Mode $Mode -AssignmentMode $AssignmentMode -Existing:$Existing
        $item.action | Should -Be 'Blocked'
        $item.reasons -join ' ' | Should -Match $Text
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }

    It 'blocks the whole object when only one of its assignments is refused, -SkipUnresolvedAssignments included' {
        (Get-UpdRun -Key 'QualityUpdatePolicy' -Case @('Group', 'FilterInclude') -SkipUnresolved).action | Should -Be 'Blocked'
        $script:IbrFakeStore.Writes.Count | Should -Be 0
        (Get-UpdRun -Key 'DriverUpdateProfile' -Case @('Group', 'AllDevices') -SkipUnresolved).action | Should -Be 'Blocked'
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }

    It 'still creates and assigns <Key> with <Case>' -ForEach @(
        @{ Key = 'FeatureUpdateProfile'; Case = 'Group' }
        @{ Key = 'QualityUpdatePolicy'; Case = 'Group' }
        @{ Key = 'DriverUpdateProfile'; Case = 'Group' }
        @{ Key = 'QualityUpdatePolicy'; Case = 'ZeroFilter' }
    ) {
        (Get-UpdRun -Key $Key -Case $Case).action | Should -Be 'Create'
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Path -match '/assign$' }).Count | Should -Be 1
    }

    It 'refuses the write itself, whatever the caller (resume, rollback): <Key> <Case>' -ForEach @(
        @{ Key = 'FeatureUpdateProfile'; Case = 'AllDevices' }
        @{ Key = 'QualityUpdatePolicy'; Case = 'FilterInclude' }
        @{ Key = 'DriverUpdateProfile'; Case = 'FilterExclude' }
    ) {
        Initialize-IbrFakeWritableGraph -Empty -Groups @($script:UpdGroup)
        $script:IbrFakeStore.Writes.Clear()
        $type = Get-TestType $Key
        { Set-IbrTargetAssignment -Type $type -EndpointPath ([string]@($type.endpoints)[0].path) -TargetId 'x' -Assignment @(New-UpdAssignment $Case) -Confirm:$false } | Should -Throw '*Assignments not sent*'
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }

    It 'refuses a catalog rule that is not valid: <Name>' -ForEach @(
        @{ Name = 'withFilter false'; Rule = @{ withFilter = $false; reason = 'r' }; Expected = '*withFilter must be true*' }
        @{ Name = 'both kinds'; Rule = @{ withFilter = $true; odataType = '#microsoft.graph.allDevicesAssignmentTarget'; reason = 'r' }; Expected = '*not both*' }
        @{ Name = 'no reason'; Rule = @{ withFilter = $true }; Expected = '*needs a reason*' }
        @{ Name = 'neither kind'; Rule = @{ reason = 'r' }; Expected = '*is not a Graph type*' }
    ) {
        $type = Get-TestType 'QualityUpdatePolicy' | ConvertTo-Json -Depth 20 | ConvertFrom-Json
        @(Test-IbrRestoreSpec -Type $type).Count | Should -Be 0
        $type.restore.assign.refusedTargets = @([pscustomobject]$Rule)
        @(Test-IbrRestoreSpec -Type $type) -join ' ' | Should -BeLike $Expected
    }
}

Describe 'Silent restore risks: near twin names, reference values, certificate links (VALIDATION-MATRIX 6.48)' {
    BeforeAll {
        $script:RiskSource = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
        $script:RiskOther = '99999999-6c4b-4e9f-a7d2-1b8c9e0f2a64'
        $script:RiskRef = 'abcdef00-0000-4000-8000-0000000000aa'
        function New-RiskGroup([string]$Id, [string]$Name, [string]$Nick = 'paris') { return [ordered]@{ id = $Id; displayName = $Name; mailNickname = $Nick; securityEnabled = $true; mailEnabled = $false; groupTypes = @() } }
        function New-RiskUpdate([string]$Id, [string]$Name, [string]$Tag = '0') { return [ordered]@{ id = $Id; displayName = $Name; description = $Id; featureUpdateVersion = 'Windows 11, version 24H2'; roleScopeTagIds = @($Tag) } }
        function Get-RiskSeed([string]$Collection, [object[]]$Object, [object[]]$Tag) {
            return { param($store)
                $store.Collections[$Collection] = [ordered]@{}
                foreach ($entry in @($Object | Where-Object { $_ })) { $store.Collections[$Collection][$entry.id] = $entry }
                $store.Collections['beta /deviceManagement/roleScopeTags'] = [ordered]@{}
                foreach ($entry in @($Tag | Where-Object { $_ })) { $store.Collections['beta /deviceManagement/roleScopeTags'][$entry.id] = $entry }
            }.GetNewClosure()
        }
        # Backup of a source tenant, then plan and run against a target tenant. Returns the plan item, the map, the writes and the run.
        function Invoke-RiskRun {
            param([string]$Key = 'FeatureUpdateProfile', $Object, [object[]]$Target, [object[]]$SourceTag, [object[]]$TargetTag, $SourceGroup, [object[]]$TargetGroup, [string]$Mode = 'MissingOnly', [string]$TargetTenant = $script:RiskOther, [hashtable]$Pin = @{}, [switch]$SkipUnresolved, $Reusable)
            $types = @((Get-TestType $Key), (Get-TestType 'ScopeTag'))
            $collection = 'beta ' + [string]@((Get-TestType $Key).endpoints)[0].path
            if ($SourceGroup) { $Object['assignments'] = @() }
            Initialize-IbrFakeWritableGraph -Empty -Groups @($SourceGroup | Where-Object { $_ }) -Mutate (Get-RiskSeed $collection @($Object) $SourceTag)
            $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
            $script:RiskBackup = Invoke-IbrBackup -Catalog $script:Catalog -Types $types -BackupRoot $root -TenantId $script:RiskSource -Timestamp ([datetime]::new(2026, 12, 22, 9, 0, 0, [DateTimeKind]::Utc))
            Initialize-IbrFakeWritableGraph -Empty -Groups @($TargetGroup | Where-Object { $_ }) -Mutate (Get-RiskSeed $collection $Target $TargetTag)
            if ($Reusable) { $script:IbrFakeStore.Collections['beta /deviceManagement/reusablePolicySettings'] = [ordered]@{ $Reusable.id = $Reusable } }
            $source = Import-IbrRestoreSource -Path $script:RiskBackup.Path -Catalog $script:Catalog
            $script:RiskItem = @($source.Items | Where-Object TypeKey -eq $Key)[0]
            $mapping = if ($Pin.Count) { [pscustomobject]@{ entries = @($Pin.Keys | ForEach-Object { [pscustomobject]@{ kind = $_.Split('|')[0]; sourceId = $_.Split('|')[1]; targetId = $Pin[$_] } }) } } else { $null }
            $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types ($types + @(Get-TestType 'ReusableSetting'))) -TargetTenantId $TargetTenant -MappingFile $mapping
            $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode $Mode -IncludeType $Key -TargetEnvironment Test -AllowUnvalidatedTypes -SkipUnresolvedAssignments:$SkipUnresolved
            $script:IbrFakeStore.Writes.Clear()
            $run = Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $root 'runs') -Confirm:$false
            return [pscustomobject]@{ Item = @($plan.items | Where-Object typeKey -eq $Key)[0]; Map = $map; Writes = @($script:IbrFakeStore.Writes); Run = $run }
        }
        function New-RiskPolicy([string]$Platform, $Setting) {
            return [ordered]@{ id = 'c0000013-0000-4000-8000-00000000a013'; name = 'Contoso reference'; platforms = $Platform; technologies = 'mdm'; settingCount = 1; roleScopeTagIds = @('0'); templateReference = [ordered]@{ templateId = ''; templateFamily = 'none' }; settings = @([ordered]@{ id = '0'; settingInstance = $Setting }) }
        }
        $script:RiskSetting = @{
            Simple     = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationSimpleSettingInstance'; settingDefinitionId = 'contoso_script'; simpleSettingValue = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationReferenceSettingValue'; value = $script:RiskRef } }
            Nested     = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationGroupSettingCollectionInstance'; settingDefinitionId = 'contoso_rules'; groupSettingCollectionValue = @([ordered]@{ children = @([ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationSimpleSettingCollectionInstance'; settingDefinitionId = 'contoso_reusable'; simpleSettingCollectionValue = @([ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationReferenceSettingValue'; value = $script:RiskRef }) }) }) }
            StringGuid = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationSimpleSettingInstance'; settingDefinitionId = 'contoso_text'; simpleSettingValue = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationStringSettingValue'; value = $script:RiskRef } }
        }
        $script:RiskId = 'c0000008-0000-4000-8000-00000000a008'
        $script:RiskTwinId = 'c0000008-0000-4000-8000-00000000b008'
    }

    It 'never changes an object whose name differs only by <Case>, in <Mode>' -ForEach @(
        foreach ($mode in @('MissingOnly', 'MissingAndUpdate', 'AssignmentsOnly')) {
            @{ Mode = $mode; Case = 'letter case'; Name = 'contoso POLICY' }
            @{ Mode = $mode; Case = 'a trailing space'; Name = 'Contoso Policy ' }
            @{ Mode = $mode; Case = 'a leading space'; Name = ' Contoso Policy' }
        }
    ) {
        $result = Invoke-RiskRun -Object (New-RiskUpdate $script:RiskId 'Contoso Policy') -Target @(New-RiskUpdate $script:RiskTwinId $Name) -Mode $Mode
        $result.Item.action | Should -Be 'Blocked'
        $result.Item.reasons -join ' ' | Should -BeLike "The target object is not certain:*'$Name'*'Contoso Policy'*mapping file*"
        $result.Writes.Count | Should -Be 0
    }

    It 'still updates the object with exactly the same name' {
        $result = Invoke-RiskRun -Object (New-RiskUpdate $script:RiskId 'Contoso Policy') -Target @(New-RiskUpdate $script:RiskTwinId 'Contoso Policy') -Mode MissingAndUpdate
        $result.Item.action | Should -Be 'Update'
        @($result.Writes | Where-Object Method -eq 'PATCH').Count | Should -Be 1
    }

    It 'updates the near twin only when the mapping file names it' {
        $result = Invoke-RiskRun -Object (New-RiskUpdate $script:RiskId 'Contoso Policy') -Target @(New-RiskUpdate $script:RiskTwinId 'contoso policy') -Mode MissingAndUpdate -Pin @{ "FeatureUpdateProfile|$($script:RiskId)" = $script:RiskTwinId }
        $result.Item.action | Should -Be 'Update'
        $result.Item.targetId | Should -Be $script:RiskTwinId
    }

    It 'matches by id first in the same tenant, a renamed object included' {
        $result = Invoke-RiskRun -Object (New-RiskUpdate $script:RiskId 'Contoso Policy') -Target @(New-RiskUpdate $script:RiskId 'contoso policy') -Mode MissingAndUpdate -TargetTenant $script:RiskSource
        $result.Item.action | Should -Be 'Update'
        $result.Item.match | Should -Be 'Id'
    }

    It 'keeps two candidates ambiguous, one exact name included' {
        $result = Invoke-RiskRun -Object (New-RiskUpdate $script:RiskId 'Contoso Policy') -Target @((New-RiskUpdate $script:RiskTwinId 'Contoso Policy'), (New-RiskUpdate 'c0000008-0000-4000-8000-00000000c008' 'contoso policy')) -Mode MissingAndUpdate
        $result.Item.action | Should -Be 'Blocked'
        $result.Item.reasons[0] | Should -BeLike 'Several target objects match*'
    }

    It 'creates a copy beside a near twin' {
        $result = Invoke-RiskRun -Object (New-RiskUpdate $script:RiskId 'Contoso Policy') -Target @(New-RiskUpdate $script:RiskTwinId 'contoso policy') -Mode Copy
        $result.Item.action | Should -Be 'Create'
    }

    It 'blocks an object whose scope tag has only a near twin, and maps the exact one' {
        $tag = [ordered]@{ id = '7'; displayName = 'Paris' }
        $near = Invoke-RiskRun -Object (New-RiskUpdate $script:RiskId 'Contoso Policy' '7') -SourceTag @($tag) -TargetTag @([ordered]@{ id = '9'; displayName = 'PARIS ' })
        $near.Item.action | Should -Be 'Blocked'
        $near.Map.Entries['ScopeTag|7'].status | Should -Be 'Ambiguous'
        $near.Map.Entries['ScopeTag|7'].reason | Should -BeLike "*'PARIS '*'Paris'*"
        $near.Writes.Count | Should -Be 0
        $exact = Invoke-RiskRun -Object (New-RiskUpdate $script:RiskId 'Contoso Policy' '7') -SourceTag @($tag) -TargetTag @([ordered]@{ id = '9'; displayName = 'Paris' })
        $exact.Map.Entries['ScopeTag|7'].targetId | Should -Be '9'
        $exact.Item.action | Should -Be 'Create'
    }

    It 'never maps a group to a near twin: <Case>' -ForEach @(
        @{ Case = 'one candidate'; Names = @('contoso devices'); Nicks = @('paris'); Status = 'Ambiguous'; Expected = '' }
        @{ Case = 'two candidates, the near twin has the same properties'; Names = @('contoso devices', 'Contoso Devices'); Nicks = @('paris', 'other'); Status = 'Ambiguous'; Expected = '' }
        @{ Case = 'exact name'; Names = @('Contoso Devices'); Nicks = @('paris'); Status = 'Mapped'; Expected = '1d0c0000-0000-4000-8000-00000000f000' }
        @{ Case = 'exact name, other properties'; Names = @('Contoso Devices'); Nicks = @('other'); Status = 'Mapped'; Expected = '1d0c0000-0000-4000-8000-00000000f000' }
    ) {
        $groups = @(for ($i = 0; $i -lt $Names.Count; $i++) { [pscustomobject](New-RiskGroup ('1d0c0000-0000-4000-8000-00000000f00{0}' -f $i) $Names[$i] $Nicks[$i]) })
        $body = @{ value = $groups } | ConvertTo-Json -Depth 5
        $source = [pscustomobject](New-RiskGroup '1d0c0000-0000-4000-8000-00000000e000' 'Contoso Devices')
        $source | Add-Member -NotePropertyName resolved -NotePropertyValue $true
        $entry = [pscustomobject]@{ kind = 'Group'; sourceId = $source.id; sourceName = $source.displayName; status = ''; method = ''; targetId = ''; targetName = ''; targetType = ''; candidates = 0; reason = '' }
        Set-IbrGraphTransport -Transport { param($M, $U, $B) return $body }.GetNewClosure()
        try { Resolve-IbrGroupEntry -Entry $entry -SourceGroup $source } finally { Set-IbrGraphTransport -Transport $null }
        $entry.status | Should -Be $Status
        [string]$entry.targetId | Should -Be $Expected
    }

    It 'blocks a reference value for another tenant and sends nothing: <Key>, <Setting>' -ForEach @(
        foreach ($key in @('SettingsCatalogPolicy', 'SettingsCatalogCompliancePolicy', 'EndpointSecurityPolicy')) { foreach ($setting in @('Simple', 'Nested')) { @{ Key = $key; Setting = $setting } } }
    ) {
        $policy = New-RiskPolicy 'windows10' $script:RiskSetting[$Setting]
        if ($Key -eq 'EndpointSecurityPolicy') { $policy.templateReference = [ordered]@{ templateId = 'contoso_1'; templateFamily = 'endpointSecurityFirewall' } }
        $result = Invoke-RiskRun -Key $Key -Object $policy
        $result.Item.action | Should -Be 'Blocked'
        $result.Item.reasons -join ' ' | Should -BeLike "Reference to ReusableSetting $($script:RiskRef) cannot be resolved*"
        $result.Writes.Count | Should -Be 0
    }

    It 'does not block the same reference in its own tenant: <Setting>' -ForEach @(@{ Setting = 'Simple' }, @{ Setting = 'StringGuid' }) {
        $result = Invoke-RiskRun -Key 'SettingsCatalogPolicy' -Object (New-RiskPolicy 'windows10' $script:RiskSetting[$Setting]) -TargetTenant $script:RiskSource -Reusable ([ordered]@{ id = $script:RiskRef; displayName = 'Contoso script'; settingDefinitionId = 'contoso' })
        $result.Item.action | Should -Be 'Create'
    }

    It 'asks the definition of the target about a text value that is an id (<Key>): <Case>' -ForEach @(
        foreach ($key in @('SettingsCatalogPolicy', 'SettingsCatalogCompliancePolicy')) {
            @{ Key = $key; Case = 'it names another object'; Definition = '{"id":"contoso_text","referredSettingInformationList":[{"settingDefinitionId":"contoso_reusablesetting"}]}'; Blocked = 'points to a reusable setting that is not in the backup' }
            @{ Key = $key; Case = 'plain text'; Definition = '{"id":"contoso_text","referredSettingInformationList":[]}'; Blocked = '' }
            @{ Key = $key; Case = 'definition not readable'; Definition = ''; Blocked = 'could not be read in the target' }
        }
    ) {
        $envelope = [pscustomobject]@{ object = [pscustomobject]@{ settings = @(($script:RiskSetting.StringGuid | ConvertTo-Json -Depth 8 | ConvertFrom-Json)) } }
        $asked = [Collections.Generic.List[string]]::new()
        Set-IbrGraphTransport -Transport { param($M, $U, $B) $asked.Add("$M $U"); if (-not $Definition) { throw 'Response status code does not indicate success: 400.' }; return $Definition }.GetNewClosure()
        try { $checks = @(Invoke-IbrAdapterHook -Type (Get-TestType $Key) -Hook 'PlanCheck' -Arguments @($envelope, (Get-TestType $Key), @{ SameTenant = $false; Action = 'Create' }) | Where-Object { $_ }) }
        finally { Set-IbrGraphTransport -Transport $null }
        $asked | Should -Be @('GET https://graph.microsoft.com/beta/deviceManagement/{0}/contoso_text' -f @{ SettingsCatalogPolicy = 'configurationSettings'; SettingsCatalogCompliancePolicy = 'complianceSettings' }[$Key])
        if ($Blocked) { $checks.Count | Should -Be 1; $checks[0].kind | Should -Be 'Block'; $checks[0].message | Should -Match $Blocked } else { $checks.Count | Should -Be 0 }
    }

    It 'reports the certificate links it does not read, at backup and in the plan: <Type> <Method>' -ForEach @(
        @{ Type = 'windows10VpnConfiguration'; Method = 'certificate'; Reported = $true }
        @{ Type = 'iosVpnConfiguration'; Method = 'certificate'; Reported = $true }
        @{ Type = 'macOSEnterpriseWiFiConfiguration'; Method = 'usernameAndPassword'; Reported = $true }
        @{ Type = 'windows10VpnConfiguration'; Method = 'usernameAndPassword'; Reported = $false }
        @{ Type = 'windows10CustomConfiguration'; Method = ''; Reported = $false }
    ) {
        $profileObject = [ordered]@{ '@odata.type' = "#microsoft.graph.$Type"; id = 'dc0000aa-0000-4000-8000-0000000000aa'; displayName = 'Contoso profile'; roleScopeTagIds = @('0') }
        if ($Method) { $profileObject['authenticationMethod'] = $Method }
        $result = Invoke-RiskRun -Key 'DeviceConfiguration' -Object $profileObject
        $result.Item.action | Should -Be 'Create'
        @($script:RiskItem.Envelope.ibr.warnings | Where-Object { $_ -like 'The certificate links of this profile*' }).Count | Should -Be ([int]$Reported)
        @($result.Item.limitations | Where-Object { $_ -like 'The certificate links of this profile*' }).Count | Should -Be ([int]$Reported)
    }
}

Describe 'Microsoft template or ADMX definition absent from the target (VALIDATION-MATRIX 6.50)' {
    BeforeAll {
        $script:TplSource = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
        $script:TplId = 'b7e10000-0000-4000-8000-0000000000aa_2'
        $script:TplPath = @{ SettingsCatalogPolicy = '/deviceManagement/configurationPolicies'; EndpointSecurityPolicy = '/deviceManagement/configurationPolicies'; AdministrativeTemplate = '/deviceManagement/groupPolicyConfigurations' }
        $script:TplRead = @{ SettingsCatalogPolicy = "/deviceManagement/configurationPolicyTemplates/$($script:TplId)"; EndpointSecurityPolicy = "/deviceManagement/configurationPolicyTemplates/$($script:TplId)"; AdministrativeTemplate = '/deviceManagement/groupPolicyDefinitions/d-text' }
        # Backs up Count objects of a type, then plans and runs them against a target that answers Answer for the template or definition.
        function Invoke-TplRun([string]$Key, $Answer, [string]$Mode = 'MissingOnly', [switch]$Existing, [string]$TargetTenant = '99999999-6c4b-4e9f-a7d2-1b8c9e0f2a64', [int]$Count = 1) {
            $path = $script:TplPath[$Key]; $templateId = $script:TplId
            $childList = ${function:Get-IbrFakeChildList}
            $seed = { param($store)
                $store.Collections["beta $path"] = [ordered]@{}
                foreach ($n in 1..$Count) {
                    $id = 'c0000005-0000-4000-8000-00000000c00{0}' -f $n
                    if ($Key -eq 'AdministrativeTemplate') {
                        $store.Collections["beta $path"][$id] = [ordered]@{ id = $id; displayName = "Contoso ADMX $n"; description = ''; roleScopeTagIds = @('0') }
                        $list = & $childList -ItemKey "beta $path/$id" -Suffix 'definitionValues' -Create
                        $list.Add([ordered]@{ id = "v-$n"; enabled = $true; configurationType = 'policy'; definition = [ordered]@{ id = 'd-text' }; presentationValues = @() })
                    }
                    else {
                        $family = if ($Key -eq 'EndpointSecurityPolicy') { 'endpointSecurityAntivirus' } else { 'none' }
                        $store.Collections["beta $path"][$id] = [ordered]@{ id = $id; name = "Contoso policy $n"; platforms = 'windows10'; technologies = 'mdm'; settingCount = 0; roleScopeTagIds = @('0'); templateReference = [ordered]@{ templateId = $templateId; templateFamily = $family }; settings = @() }
                    }
                }
            }.GetNewClosure()
            $types = @((Get-TestType $Key))
            Initialize-IbrFakeWritableGraph -Empty -Mutate $seed
            $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
            $backup = (Invoke-IbrBackup -Catalog $script:Catalog -Types $types -BackupRoot $root -TenantId $script:TplSource -Timestamp ([datetime]::new(2026, 12, 22, 9, 0, 0, [DateTimeKind]::Utc))).Path
            if ($Existing) { Initialize-IbrFakeWritableGraph -Empty -Mutate $seed } else { Initialize-IbrFakeWritableGraph -Empty }
            if ($null -ne $Answer) { $script:IbrFakeStore.ErrorPatterns[('^GET beta {0}$' -f [regex]::Escape($script:TplRead[$Key]))] = $Answer }
            $source = Import-IbrRestoreSource -Path $backup -Catalog $script:Catalog
            $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types $types) -TargetTenantId $TargetTenant
            $script:IbrFakeStore.Requests.Clear()
            $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode $Mode -TargetEnvironment Test -AllowUnvalidatedTypes
            $script:TplReads = @($script:IbrFakeStore.Requests | Where-Object { $_ -like "GET beta $($script:TplRead[$Key])" }).Count
            $script:IbrFakeStore.Writes.Clear()
            [void](Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $root 'runs') -Confirm:$false)
            return @($plan.items)
        }
        $script:TplAbsent = '400|{"error":{"code":"ResourceNotFound","message":"An error has occurred"}}'
    }

    It 'blocks <Key> before any write when it is absent: <Mode>, <Answer>' -ForEach @(
        foreach ($key in @('SettingsCatalogPolicy', 'EndpointSecurityPolicy', 'AdministrativeTemplate')) {
            foreach ($answer in @(404, '400|{"error":{"code":"ResourceNotFound","message":"An error has occurred"}}')) { foreach ($mode in @('MissingOnly', 'MissingAndUpdate', 'Copy')) { @{ Key = $key; Answer = $answer; Mode = $mode } } }
        }
    ) {
        $item = @(Invoke-TplRun -Key $Key -Answer $Answer -Mode $Mode -Existing:($Mode -eq 'MissingAndUpdate'))[0]
        $item.action | Should -Be 'Blocked'
        $item.reasons -join ' ' | Should -Match 'does not exist in the target tenant'
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }

    It 'never takes an unreadable one as present: <Key>, <Answer>' -ForEach @(
        foreach ($key in @('SettingsCatalogPolicy', 'AdministrativeTemplate')) { foreach ($answer in @(403, '400|{"error":{"code":"BadRequest","message":"Invalid id"}}')) { @{ Key = $key; Answer = $answer } } }
    ) {
        $item = @(Invoke-TplRun -Key $Key -Answer $Answer)[0]
        $item.action | Should -Be 'Blocked'
        $item.reasons -join ' ' | Should -Match 'could not be read in the target tenant'
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }

    It 'restores <Key> when it exists' -ForEach @(@{ Key = 'SettingsCatalogPolicy' }, @{ Key = 'EndpointSecurityPolicy' }, @{ Key = 'AdministrativeTemplate' }) {
        @(Invoke-TplRun -Key $Key)[0].action | Should -Be 'Create'
        $script:TplReads | Should -Be 1
        @($script:IbrFakeStore.Writes | Where-Object Method -eq 'POST').Count | Should -BeGreaterThan 0
    }

    It 'notes a template replaced by a newer version, without a block' {
        $item = @(Invoke-TplRun -Key 'SettingsCatalogPolicy' -Answer ('200|{"id":"' + $script:TplId + '","lifecycleState":"superseded"}'))[0]
        $item.action | Should -Be 'Create'
        $item.notes -join ' ' | Should -Match 'replaced by a newer version'
    }

    It 'checks its own tenant too, reads each id once, and reads nothing for an object that is not written' {
        $items = @(Invoke-TplRun -Key 'SettingsCatalogPolicy' -Answer $script:TplAbsent -TargetTenant $script:TplSource -Count 3)
        @($items | Where-Object action -eq 'Blocked').Count | Should -Be 3
        $script:TplReads | Should -Be 1
        @(Invoke-TplRun -Key 'SettingsCatalogPolicy' -Answer $script:TplAbsent -Existing)[0].action | Should -Be 'Skip'
        $script:TplReads | Should -Be 0
    }
}

Describe 'Restore from the window: same protections as the command line' {
    It 'previews, checks the settings and limits the writes before the restore, then removes the limit' {
        $gui = [IO.File]::ReadAllText((Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1'))
        $restore = $gui.Substring($gui.IndexOf('function Invoke-IbrGuiRestore {'))
        $restore = $restore.Substring(0, $restore.IndexOf('function Set-IbrGuiRunResult'))
        $order = @('Get-IbrPlanChangePreview -Plan', "@('Error', 'TargetMissing')", 'Assert-IbrSettingDefinition -Plan', 'Get-IbrPlanWritePattern -Plan', 'Set-IbrGraphWritePolicy -AllowedPattern $patterns -CreatePattern $writes.Create', 'Invoke-IbrRestorePlan -Plan', 'finally { Set-IbrGraphWritePolicy -AllowedPattern $null')
        $positions = @($order | ForEach-Object { $restore.IndexOf($_) })
        $positions | Should -Not -Contain -1
        $positions | Should -Be @($positions | Sort-Object)
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAz53dL7mPbK2GM
# tE+PcpI9dCQfSx69ufYNZAhqbjxsLqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEID13Hy4P6JgY/qEYX/48zrIZSDxU83wE+FcRPGxisr3AMA0GCSqG
# SIb3DQEBAQUABIIBgH7WVElHmI8JeO1x10vTKc+yCWtq7/5qVJY/wHiYsNiK+EsH
# AWh+epPM0fRfpSaPh2dZ458hLUr6OmeedzzY5OkyTJhk831hn1rFtIXkqfMYN7cg
# 8+zAARhpsXHQJpWBTrp+E3EETKBJbLwQsNV+4AjjA35X9tLfLv1b9tWeqZqOsXgW
# OnCisiK4bXAKEIFfZgvsgdDLSeLlAg+bo2JOZF5Bt8LzCSu2GWffxLKRlo719Q8F
# M7NOTlZA3DabdxMCzQRC6GiIBX5shoIUjfOatnx6SxQbPHhp69RtBYee0AEflNT/
# 0Eowwo4JvbhtuixVW1miwYou+n55YOoNH8CxS79uEI51KTcJ9/nkXs9FVBj2Vkdq
# zi8ELpVCkBikwXsIIjXOQ54svTjtanmaiG77W0Lna8I9KM8d/QwrT0HvSDjYiB2g
# f1ZhMuHbro0tcNRR4p0zBS6iFbHJ7/TX3o8o3m3u6/A3vPs18Bxizgz4aHGZJjxy
# SCM721seZBzltcBUcqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTVaMC8GCSqGSIb3DQEJBDEiBCBj3ywEa7ZOJvy3Sta1lp39vtL+OmhVgY/VvpGe
# IxSanTANBgkqhkiG9w0BAQEFAASCAgAu0eTAnfZU/bO/ms719GAk9eCtRfxTUZ1q
# K02kntguKkr7j9GW6VchCsYscaJqkb8u4HKTY5CXAyH4RXczblcNvWOJk8ONq7kq
# DBV2XzUVSdX/qsyH+uudAmqqyx9179bin2CIPlYsM7BVVmCoPEr9vexNNGhi3XPk
# xaYP11qFHnN6DLCOjXHUhiAyZbq5sQcuM59NJ+1yAn3j51CcACDBxQvWnqjSgS11
# NK3rcRVV7OFfkLwsIOgGcqjWMSXk9GOezJk38uXDBCpBKaIHnXnsQ7SOjFdNcL6G
# AXbgyQI2Fyh3FRHGPIxgPn1WSyJSlah5N/k44qga9qmDQ6RmJMEbBzb132M5dJMX
# 2wiBEKh2j8Rl0pEG9fpyg4AKq108TRRqTYAC6P4i5NjtXGe3+48c7zAcNggMLI9o
# GZb/Bq2n6GsJND57e8E3eI/SiXqlf9KqMMTrqmTwfGIDxokTyCSOKZ7aEop2MhQV
# DrWFK/EC4rQqVcz9l7BN3Q/uRsjVmoktl+J5j1zi7JKchorLMBh2mg/QOaFWIsPA
# CNVNWyLMNIAiBWJ3r2SA9HnXdJ5bztUFaSTe2InJtzlkztx6ZbIhkyaCuSZEOr14
# lZVuNTqgTJWUsKVN/tqU27XNjQwTSSEnOogdqg1qGgDvFbKMwL13IVXqWl5AJlWq
# TSpw/bVN6w==
# SIG # End signature block
