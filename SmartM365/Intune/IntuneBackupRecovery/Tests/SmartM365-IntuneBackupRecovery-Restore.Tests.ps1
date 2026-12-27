#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline end-to-end tests of the restore engine (plan, run, journal, validation, resume,
    rollback) against the stateful fake tenant of the test helpers. No network request is sent.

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

    function Get-TestMap {
        param([string]$TargetTenant, $Source = $script:Source, $MappingFile = $null)
        $kinds = @($Source.Items | ForEach-Object { @($_.Envelope.ibr.references) } | ForEach-Object kind)
        $needed = @($script:Catalog.types | Where-Object { $_.key -in @($Source.Items.TypeKey) -or $_.referenceKind -in $kinds })
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types $needed
        return New-IbrReferenceMap -Source $Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $TargetTenant -MappingFile $MappingFile
    }
    function New-TestPlan {
        param([string]$TargetTenant, [hashtable]$PlanArgs = @{}, $Source = $script:Source, $MappingFile = $null, [switch]$Strict)
        $map = Get-TestMap -TargetTenant $TargetTenant -Source $Source -MappingFile $MappingFile
        $arguments = @{ Source = $Source; Catalog = $script:Catalog; Map = $map; TargetEnvironment = 'Test' } + $PlanArgs
        if (-not $Strict) { $arguments['AllowUnvalidatedTypes'] = $true }
        return [pscustomobject]@{ Map = $map; Plan = (New-IbrRestorePlan @arguments) }
    }
    function Invoke-TestRun {
        param($Planned, [string]$ResumeRunFolder = '', $Source = $script:Source)
        return Invoke-IbrRestorePlan -Plan $Planned.Plan -Source $Source -Catalog $script:Catalog -Map $Planned.Map -RunRoot (Join-Path $TestDrive 'runs') -ResumeRunFolder $ResumeRunFolder -Confirm:$false
    }
    function Get-PlanItem($Plan, [string]$TypeKey, [string]$Name) { @($Plan.items | Where-Object { $_.typeKey -eq $TypeKey -and $_.displayName -eq $Name }) | Select-Object -First 1 }
    function Get-RunItem($Run, [string]$TypeKey, [string]$Name) { @($Run.Items | Where-Object { $_.typeKey -eq $TypeKey -and $_.displayName -eq $Name }) | Select-Object -First 1 }
    function Get-WriteText { ($script:IbrFakeStore.Writes | ForEach-Object { ConvertTo-Json -InputObject $_.Body -Depth 50 -Compress }) -join "`n" }
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Restore source' {
    It 'loads every backup object with its assignments' {
        $script:Source.Items.Count | Should -Be 42
        @($script:Source.Items | Where-Object { $_.Problems.Count -gt 0 }).Count | Should -Be 0
        $tag = @($script:Source.Items | Where-Object { $_.TypeKey -eq 'ScopeTag' -and $_.DisplayName -eq 'Contoso-Paris' })[0]
        $tag.Key | Should -Be 'ScopeTag|1'
        @($tag.Assignments).Count | Should -Be 1
    }

    It 'blocks only the object whose file was changed after the backup' {
        $copy = Join-Path $TestDrive 'tampered'
        Copy-Item -LiteralPath $script:BackupPath -Destination $copy -Recurse
        $file = Get-ChildItem -LiteralPath (Join-Path $copy 'PowerShellScript') -Filter '*.json' | Where-Object { $_.Name -notlike '*.assignments.json' } | Select-Object -First 1
        Add-Content -LiteralPath $file.FullName -Value ' '
        $source = Import-IbrRestoreSource -Path $copy -Catalog $script:Catalog
        $bad = @($source.Items | Where-Object { $_.Problems.Count -gt 0 })
        $bad.Count | Should -Be 1
        $bad[0].TypeKey | Should -Be 'PowerShellScript'
        $bad[0].Problems[0] | Should -BeLike '*hash mismatch*'
    }

    It 'refuses a backup written by a newer version of the tool' {
        $copy = Join-Path $TestDrive 'newer'
        Copy-Item -LiteralPath $script:BackupPath -Destination $copy -Recurse
        $manifestPath = Join-Path $copy 'manifest.json'
        $manifest = Read-IbrJsonFile -Path $manifestPath
        $manifest.backupSchemaVersion = 99
        Save-IbrJsonFile -Path $manifestPath -InputObject $manifest -Confirm:$false
        { Import-IbrRestoreSource -Path $copy -Catalog $script:Catalog } | Should -Throw '*newer than the supported version*'
    }

    It 'refuses an interrupted backup' {
        $copy = Join-Path $TestDrive 'interrupted.partial'
        Copy-Item -LiteralPath $script:BackupPath -Destination $copy -Recurse
        { Import-IbrRestoreSource -Path $copy -Catalog $script:Catalog } | Should -Throw '*interrupted*'
    }
}

Describe 'Plan safety gates' {
    BeforeAll { Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups }

    It 'blocks every unvalidated type without validation mode' {
        $planned = New-TestPlan -TargetTenant $script:TargetTenant -Strict
        # The 38 types at Partial or Full (product owner decisions of 2026-12-21 to 2026-12-26): only they pass the support gate without validation mode.
        $validatedKeys = @($script:Catalog.types | Where-Object { $_.supportValidated -in 'Partial', 'Full' } | ForEach-Object key)
        @($validatedKeys | Sort-Object) | Should -Be @('AdministrativeTemplate', 'AppCategory', 'AppProtectionPolicy', 'AppWithContent', 'AppWithoutContent', 'AssignmentFilter', 'AutopilotDevicePreparationPolicy', 'AutopilotProfile', 'CompanyPortalBranding', 'CompliancePolicy', 'CustomAttributeScript', 'DeviceCategory', 'DeviceComplianceScript', 'DeviceConfiguration', 'DriverUpdateProfile', 'EndpointSecurityIntent', 'EndpointSecurityPolicy', 'EnrollmentRestriction', 'EnrollmentSetting', 'EnrollmentStatusPage', 'FeatureUpdateProfile', 'ManagedAppConfiguration', 'ManagedDeviceAppConfiguration', 'NotificationMessageTemplate', 'PolicySet', 'PowerShellScript', 'QualityUpdatePolicy', 'QualityUpdateProfile', 'Remediation', 'ReusableSetting', 'RoleDefinition', 'ScopeTag', 'SettingsCatalogCompliancePolicy', 'SettingsCatalogPolicy', 'ShellScript', 'TenantSetting', 'TermsAndConditions', 'WindowsUpdateRing')
        @($planned.Plan.items | Where-Object { $_.action -eq 'Create' -and $_.typeKey -notin $validatedKeys }).Count | Should -Be 0
        $blocked = @($planned.Plan.items | Where-Object { $_.reasons -like '*has not been validated on a real tenant*' })
        @($blocked | Where-Object { $_.typeKey -in $validatedKeys }).Count | Should -Be 0
        $planned.Plan.summary.Create | Should -Be 30 -Because 'the fixture objects of the 38 validated types that the plan creates (the fixture has no custom attribute script and no expedited update)'
        $exportOnly = @($planned.Plan.items | Where-Object { $_.typeKey -in @($script:Catalog.types | Where-Object supportValidated -eq 'ExportOnly' | ForEach-Object key) })
        $exportOnly.Count | Should -BeGreaterThan 1
        @($exportOnly | ForEach-Object action | Select-Object -Unique) | Should -Be @('Blocked') -Because 'a type at the level ExportOnly is never written without validation mode'
        # Built-in role, default portal profile, default restriction and settings, tenant settings: skipped whatever the level of their type.
        $defaults = @($planned.Plan.items | Where-Object { $_.action -eq 'Skip' -and $_.typeKey -in 'CompanyPortalBranding', 'EnrollmentRestriction', 'EnrollmentSetting', 'RoleDefinition', 'TenantSetting' })
        @($defaults | ForEach-Object typeKey | Sort-Object) | Should -Be @('CompanyPortalBranding', 'EnrollmentRestriction', 'EnrollmentSetting', 'RoleDefinition', 'TenantSetting')
    }

    It 'blocks a type at the level ExportOnly like one that is not validated, its assignments included' {
        $path = Join-Path $TestDrive 'vpp-export-only'
        Copy-Item -LiteralPath $script:BackupPath -Destination $path -Recurse
        Initialize-IbrFakeWritableGraph
        $source = Import-IbrRestoreSource -Path $path -Catalog $script:Catalog
        $vpp = @($source.Items | Where-Object { $_.TypeKey -eq 'AppStoreSynced' })[0]
        $vpp.Assignments = @([pscustomobject]@{ intent = 'required'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' }; settings = $null })
        $type = @($script:Catalog.types | Where-Object key -eq 'AppStoreSynced')[0]
        $before = $type.supportValidated
        try {
            foreach ($level in @('None', 'ExportOnly')) {
                $type.supportValidated = $level
                $arguments = @{ TargetTenant = $script:SourceTenant; Source = $source; PlanArgs = @{ Mode = 'AssignmentsOnly'; IncludeKey = @($vpp.Key) } }
                $item = @((New-TestPlan @arguments -Strict).Plan.items)[0]
                $item.action | Should -Be 'Blocked' -Because $level
                ($item.reasons -join ' ') | Should -BeLike '*not been validated on a real tenant*' -Because $level
                $open = @((New-TestPlan @arguments).Plan.items)[0]
                $open.action | Should -Be 'Assign' -Because "validation mode, $level"
                ($open.notes -join ' ') | Should -BeLike '*Validation mode*' -Because $level
            }
        }
        finally { $type.supportValidated = $before; Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups }
    }

    It 'refuses validation mode on a production tenant' {
        $map = Get-TestMap -TargetTenant $script:TargetTenant
        { New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -TargetEnvironment Production -AllowUnvalidatedTypes } | Should -Throw '*Environment=Test*'
    }

    It 'never restores an object saved with a known limitation, even of a restorable type' {
        $source = Import-IbrRestoreSource -Path $script:BackupPath -Catalog $script:Catalog
        $scriptItem = @($source.Items | Where-Object { $_.TypeKey -eq 'PowerShellScript' })[0]
        $scriptItem.Envelope.ibr | Add-Member -NotePropertyName limitations -NotePropertyValue @('Script content not returned by Microsoft Graph: keep the original file separately.') -Force
        $plan = (New-TestPlan -TargetTenant $script:TargetTenant -Source $source).Plan
        $item = @($plan.items | Where-Object { $_.key -eq $scriptItem.Key })[0]
        $item.action | Should -Be 'Blocked'
        ($item.reasons -join ' ') | Should -BeLike '*Known limitation*cannot be restored automatically*'
        $admx = @($plan.items | Where-Object { $_.typeKey -eq 'ImportedAdmxFile' })[0]
        $admx.action | Should -Be 'Blocked'
        ($admx.reasons -join ' ') | Should -BeLike '*export only*'
        ($admx.reasons -join ' ') | Should -BeLike '*Known limitation*ADML*'
    }

    It 'plans the expected actions with their reasons' {
        $plan = (New-TestPlan -TargetTenant $script:TargetTenant).Plan
        $plan.summary.Create | Should -Be 30
        $plan.summary.Skip | Should -Be 7
        $plan.summary.Blocked | Should -Be 5
        (Get-PlanItem $plan 'ScopeTag' 'Default').reasons[0] | Should -BeLike 'Built-in object*'
        (Get-PlanItem $plan 'ImportedAdmxFile' 'Contoso line of business').reasons[0] | Should -BeLike '*export only*'
        (Get-PlanItem $plan 'AppWithContent' 'Contoso LOB tool').reasons[0] | Should -BeLike '*cannot be created by the tool*gives the content of an app only encrypted*'
        (Get-PlanItem $plan 'AppStoreSynced' 'Contoso Viewer').reasons[0] | Should -BeLike '*cannot be created by the tool*Assignments only*'
        (Get-PlanItem $plan 'CompliancePolicy' 'Contoso Windows compliance').reasons[0] | Should -BeLike '*Group a1000003-*cannot be resolved (Missing)*'
        (Get-PlanItem $plan 'EnrollmentStatusPage' 'All users and all devices').reasons[0] | Should -BeLike 'Default object not found*'
    }

    It 'orders objects after the objects they reference' {
        $plan = (New-TestPlan -TargetTenant $script:TargetTenant).Plan
        $tag = Get-PlanItem $plan 'ScopeTag' 'Contoso-Paris'
        $oma = Get-PlanItem $plan 'DeviceConfiguration' 'Contoso OMA custom'
        $app = Get-PlanItem $plan 'AppWithoutContent' 'Contoso Company Portal'
        $esp = Get-PlanItem $plan 'EnrollmentStatusPage' 'Contoso ESP'
        $wifi = Get-PlanItem $plan 'DeviceConfiguration' 'Contoso Wi-Fi corporate'
        $rootCa = Get-PlanItem $plan 'DeviceConfiguration' 'Contoso root CA'
        $oma.dependsOn | Should -Contain $tag.key
        $esp.dependsOn | Should -Contain $app.key
        $esp.order | Should -BeGreaterThan $app.order
        $oma.order | Should -BeGreaterThan $tag.order
        $wifi.order | Should -BeGreaterThan $rootCa.order -Because 'the Wi-Fi profile binds the root certificate it trusts'
        @($plan.items | Where-Object { $_.action -eq 'Create' } | ForEach-Object reversibility | Select-Object -Unique) | Should -Be @('ReversibleWithConfirmation')
    }

    It 'copies objects without assignments and skips default objects' {
        $plan = (New-TestPlan -TargetTenant $script:TargetTenant -PlanArgs @{ Mode = 'Copy' }).Plan
        @($plan.items | Where-Object { $_.action -eq 'Create' -and $_.assign }).Count | Should -Be 0
        (Get-PlanItem $plan 'EnrollmentStatusPage' 'All users and all devices').action | Should -Be 'Skip'
    }
}

Describe 'Restore to another tenant' {
    BeforeAll {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $script:Planned = New-TestPlan -TargetTenant $script:TargetTenant
        $script:Run = Invoke-TestRun -Planned $script:Planned
        $script:Writes = Get-WriteText
    }

    It 'restores every planned object and validates it' {
        $script:Run.Status | Should -Be 'CompletedWithWarnings'
        $script:Run.Report.counts.Succeeded | Should -Be 30
        $script:Run.Report.counts.Failed | Should -Be 0
        # The Enrollment Status Page gets from Intune the priority of the backup (probe24): no setPriority, Verified.
        $script:Run.Report.validation.Verified | Should -Be 24
        $script:Run.Report.validation.Partial | Should -Be 6
        # The device group of a device preparation policy is not restored: never Verified.
        @($script:Run.Report.items | Where-Object typeKey -eq 'AutopilotDevicePreparationPolicy').validation.status | Should -Be 'Partial'
        $script:Run.Report.validation.Failed | Should -Be 0
    }

    It 'sends no source identifier to the target' {
        $script:Writes | Should -Not -Match 'a100000[0-9]-6b7c'
        $script:Writes | Should -Not -Match '(dc|5c|a0|ca|f1|95)00000[0-9]-'
        $script:Writes | Should -Match 'b2000001-0000-4000-8000-000000000001'
        $script:Writes | Should -Match 'b2000002-0000-4000-8000-000000000002'
    }

    It 'assigns to the mapped groups and to the created assignment filter' {
        $oma = Get-RunItem $script:Run 'DeviceConfiguration' 'Contoso OMA custom'
        $filter = Get-RunItem $script:Run 'AssignmentFilter' 'Contoso corporate Windows'
        $assignments = @(Get-IbrFakeChild -CollectionPath '/deviceManagement/deviceConfigurations' -Id $oma.targetId -Suffix 'assignments')
        $assignments.Count | Should -Be 1
        $assignments[0].target.groupId | Should -Be 'b2000002-0000-4000-8000-000000000002'
        $assignments[0].target.deviceAndAppManagementAssignmentFilterId | Should -Be $filter.targetId
    }

    It 'points references to objects created by the same run' {
        $app = Get-RunItem $script:Run 'AppWithoutContent' 'Contoso Company Portal'
        $tag = Get-RunItem $script:Run 'ScopeTag' 'Contoso-Paris'
        $esp = @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceEnrollmentConfigurations' | Where-Object { $_.displayName -eq 'Contoso ESP' })[0]
        $esp.selectedMobileAppIds | Should -Be @($app.targetId)
        $esp.priority | Should -Be 1
        $config = @(Get-IbrFakeStoredItem -CollectionPath '/deviceAppManagement/mobileAppConfigurations')[0]
        $config.targetedMobileApps | Should -Be @($app.targetId)
        $oma = @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceConfigurations' | Where-Object { $_.displayName -eq 'Contoso OMA custom' })[0]
        $oma.roleScopeTagIds | Should -Contain $tag.targetId
        $categories = @(Get-IbrFakeChild -CollectionPath '/deviceAppManagement/mobileApps' -Id $app.targetId -Suffix 'categories')
        $categories[0].id | Should -Be (Get-RunItem $script:Run 'AppCategory' 'Contoso productivity').targetId
    }

    It 'binds the Wi-Fi profile to the created root certificate' {
        $wifi = Get-RunItem $script:Run 'DeviceConfiguration' 'Contoso Wi-Fi corporate'
        $rootCa = Get-RunItem $script:Run 'DeviceConfiguration' 'Contoso root CA'
        $bound = @(Get-IbrFakeChild -CollectionPath '/deviceManagement/deviceConfigurations' -Id $wifi.targetId -Suffix 'microsoft.graph.windowsWifiEnterpriseEAPConfiguration/rootCertificatesForServerValidation')
        $bound.id | Should -Be $rootCa.targetId
        $wifi.validation.status | Should -Be 'Partial'
    }

    It 'never sends empty secrets and records what was not restored' {
        $wifiWrite = @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Body -is [Collections.IDictionary] -and $_.Body['displayName'] -eq 'Contoso Wi-Fi corporate' })[0]
        $wifiWrite.Body.Contains('preSharedKey') | Should -BeFalse
        $script:Writes | Should -Not -Match 'device_vendor_msft_policy_config_contoso_apikey'
        $script:Writes | Should -Not -Match 'Contoso/Token'
        $edge = Get-RunItem $script:Run 'SettingsCatalogPolicy' 'Contoso Edge baseline'
        $edge.limitations | Should -Contain 'Setting device_vendor_msft_policy_config_contoso_apikey holds a secret value that was not exported: it was not restored.'
        $edge.validation.status | Should -Be 'Partial'
    }

    It 'writes ADMX values with definition and presentation bindings' {
        $admx = Get-RunItem $script:Run 'AdministrativeTemplate' 'Contoso OneDrive ADMX'
        $values = @(Get-IbrFakeChild -CollectionPath '/deviceManagement/groupPolicyConfigurations' -Id $admx.targetId -Suffix 'definitionValues')
        $values.Count | Should -Be 1
        $values[0].definition.id | Should -Be 'd3f00001-9fa0-4b1c-82d3-e4f5a6b7c801'
        $values[0].presentationValues[0].presentation.id | Should -Be 'pr000001-0000-4000-8000-0000000000f1'
        $admx.validation.status | Should -Be 'Verified'
    }

    It 'creates legacy intents from their template' {
        @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like '/deviceManagement/templates/*/createInstance' }).Count | Should -Be 1
    }

    It 'journals every write with its outcome and no object value' {
        $journal = @(Read-IbrRestoreJournal -RunFolder $script:Run.RunFolder)
        $started = @($journal | Where-Object { $_.status -eq 'Started' })
        $started.Count | Should -BeGreaterThan 20
        foreach ($entry in $started) { @($journal | Where-Object { $_.status -eq 'Succeeded' -and $_.refSeq -eq $entry.seq }).Count | Should -Be 1 }
        $allowed = @('seq', 'timeUtc', 'runId', 'itemKey', 'typeKey', 'sourceId', 'displayName', 'endpoint', 'operation', 'status', 'targetId', 'reversibility', 'snapshotFile', 'refSeq', 'linkedIds', 'message')
        foreach ($entry in $journal) { foreach ($name in $entry.PSObject.Properties.Name) { $name | Should -BeIn $allowed } }
    }

    It 'writes the plan, the mapping and a report without object values' {
        foreach ($name in @('plan.json', 'mapping.json', 'report.json', 'report.html', 'journal.jsonl')) { Join-Path $script:Run.RunFolder $name | Should -Exist }
        $texts = @('journal.jsonl', 'report.json', 'report.html') | ForEach-Object { [IO.File]::ReadAllText((Join-Path $script:Run.RunFolder $_)) }
        foreach ($text in $texts) {
            $text | Should -Not -Match 'V3JpdGUtT3V0cHV0'
            $text | Should -Not -Match 'contoso-tenant-id'
        }
        [IO.File]::ReadAllText((Join-Path $script:Run.RunFolder 'report.html')) | Should -Match 'Smart Intune Backup &amp; Recovery'
        $mapping = Read-IbrJsonFile -Path (Join-Path $script:Run.RunFolder 'mapping.json')
        @($mapping.entries | Where-Object { $_.kind -eq 'Group' -and $_.method -eq 'NameAndProperties' }).Count | Should -Be 2
    }

    It 'rolls back every object created by the run' {
        $rollback = Invoke-IbrRestoreRollback -RunFolder $script:Run.RunFolder -Catalog $script:Catalog -Confirm:$false
        $rollback.Status | Should -Be 'Completed'
        @($rollback.Items | Where-Object { $_.status -eq 'RolledBack' }).Count | Should -Be 30
        @($script:IbrFakeStore.Collections.Values | ForEach-Object { $_.Count } | Measure-Object -Sum).Sum | Should -Be 0
        $again = Invoke-IbrRestoreRollback -RunFolder $script:Run.RunFolder -Catalog $script:Catalog -Confirm:$false
        @($again.Items | Where-Object { $_.status -ne 'AlreadyRolledBack' -and $_.status -ne 'NotNeeded' }).Count | Should -Be 0
    }
}

Describe 'Write policy and setting checks before a real restore' {
    AfterEach { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }

    It 'restores the whole plan with only the writes of the plan allowed' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $planned = New-TestPlan -TargetTenant $script:TargetTenant
        $writes = Get-IbrPlanWritePattern -Plan $planned.Plan -Source $script:Source
        @($writes.Allowed).Count | Should -BeGreaterThan 0
        Set-IbrGraphWritePolicy -AllowedPattern $writes.Allowed -CreatePattern $writes.Create -Confirm:$false
        $run = Invoke-TestRun -Planned $planned
        (Get-IbrGraphWritePolicyState).Tripped | Should -BeFalse -Because ((Get-IbrGraphWritePolicyState).Refused -join ' ; ')
        $run.Report.counts.Succeeded | Should -Be 30
        $run.Report.counts.Failed | Should -Be 0
    }

    It 'refuses a write outside the plan before it is sent, then every later write' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        Set-IbrGraphWritePolicy -AllowedPattern @('^POST /beta/deviceManagement/configurationPolicies$') -Confirm:$false
        $before = @($script:IbrFakeStore.Writes).Count
        { Invoke-IbrGraphRequest -Method DELETE -Uri '/deviceManagement/configurationPolicies/x' -Api beta } | Should -Throw '*write policy*'
        { Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/configurationPolicies' -Api beta -Body @{ name = 'IBR-TEST - X' } } | Should -Throw '*write policy*' -Because 'the policy tripped'
        (Get-IbrGraphWritePolicyState).Refused.Count | Should -Be 2
        @($script:IbrFakeStore.Writes).Count | Should -Be $before
    }

    It 'allows in advance only the create endpoint of the objects to create' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $planned = New-TestPlan -TargetTenant $script:TargetTenant -PlanArgs @{ IncludeType = @('SettingsCatalogPolicy') }
        $writes = Get-IbrPlanWritePattern -Plan $planned.Plan -Source $script:Source
        @($writes.Allowed) | Should -Be @('^POST /beta/deviceManagement/configurationPolicies$') -Because 'writes under a created object are learned from its create, not allowed in advance'
        $writes.Create['^POST /beta/deviceManagement/configurationPolicies$'] | Should -Be '/beta/deviceManagement/configurationPolicies'
    }

    It 'reads every setting definition before writing and reports the unknown ones' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $planned = New-TestPlan -TargetTenant $script:TargetTenant -PlanArgs @{ IncludeType = @('SettingsCatalogPolicy') }
        $source = $script:Source
        $all = @($source.Items | Where-Object TypeKey -eq 'SettingsCatalogPolicy' | ForEach-Object { $_.Envelope.object.settings } | ForEach-Object { $_.settingInstance.settingDefinitionId })
        $known = $all[0]
        $requests = [Collections.Generic.List[string]]::new()
        $newError = ${function:New-IbrFakeHttpException}
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            $requests.Add(('{0} {1}' -f $Method, ([Uri]$Uri).AbsolutePath))
            if ($Uri -like "*/configurationSettings/$known") { return ('{"id":"' + $known + '"}') }
            throw (& $newError -StatusCode 404 -Message 'Unknown definition')
        }.GetNewClosure()
        $checks = @(Test-IbrSettingDefinitionAvailability -Plan $planned.Plan -Source $script:Source)
        $checks.Count | Should -BeGreaterThan 1
        ($checks | Where-Object definitionId -eq $known).status | Should -Be 'Recognized'
        @($checks | Where-Object status -eq 'NotRecognized').Count | Should -Be ($checks.Count - @($checks | Where-Object definitionId -eq $known).Count)
        @($requests | Where-Object { $_ -notlike 'GET /beta/deviceManagement/configurationSettings/*' }).Count | Should -Be 0
        @($requests | Select-Object -Unique).Count | Should -Be $requests.Count -Because 'each definition is read once'
    }
}

Describe 'Setting definitions checked before the writes: command line and window' {
    BeforeEach {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $script:DefinitionPlan = (New-TestPlan -TargetTenant $script:TargetTenant -PlanArgs @{ IncludeType = @('SettingsCatalogPolicy') }).Plan
    }

    It 'lets the restore go on when every definition is known, with GET requests only' {
        { Assert-IbrSettingDefinition -Plan $script:DefinitionPlan -Source $script:Source } | Should -Not -Throw
        @($script:IbrFakeStore.Requests | Where-Object { $_ -like 'GET beta /deviceManagement/configurationSettings/*' }).Count | Should -BeGreaterThan 0
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }

    It 'stops with the policy names when a definition is <Case>' -ForEach @(@{ Case = 'unknown'; Status = 404 }, @{ Case = 'not readable'; Status = 403 }) {
        $script:IbrFakeStore.ErrorPatterns['^GET beta /deviceManagement/configurationSettings/'] = $Status
        $name = @($script:DefinitionPlan.items | Where-Object action -eq 'Create')[0].displayName
        { Assert-IbrSettingDefinition -Plan $script:DefinitionPlan -Source $script:Source } | Should -Throw "*nothing was written. Policies:*$name*"
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }

    It 'runs before the first write in <File>' -ForEach @(
        @{ File = 'SmartM365-IntuneBackupRecovery.ps1'; Start = '# Before any write: every Settings Catalog setting' }
        @{ File = 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1'; Start = 'function Invoke-IbrGuiRestore {' }
    ) {
        $text = [IO.File]::ReadAllText((Join-Path $script:AppRoot $File))
        $text = $text.Substring($text.IndexOf($Start))
        $check = $text.IndexOf('Assert-IbrSettingDefinition -Plan')
        $check | Should -BeGreaterThan 0
        $check | Should -BeLessThan $text.IndexOf('Invoke-IbrRestorePlan -Plan')
    }
}

Describe 'Read-only revalidation tool and synthetic scenario' {
    BeforeAll {
        $script:Revalidate = Get-Content -LiteralPath (Join-Path $script:AppRoot 'Tools\RestoreValidation\SmartM365-IntuneBackupRecovery-RevalidateRestore.ps1') -Raw
        $script:Synthetic = Get-Content -LiteralPath (Join-Path $script:AppRoot 'Tools\SyntheticBackups\SmartM365-IntuneBackupRecovery-New-SyntheticBackup.ps1') -Raw
    }

    It 'sets the Graph session ReadOnly and checks the tenant before the first read' {
        $readOnly = $script:Revalidate.IndexOf('Set-IbrGraphSessionMode -Mode ReadOnly')
        $readOnly | Should -BeGreaterThan 0
        $readOnly | Should -BeLessThan $script:Revalidate.IndexOf('Get-IbrTargetObjectState -Type')
        $script:Revalidate.IndexOf('does not match the connected tenant') | Should -BeLessThan $script:Revalidate.IndexOf('Get-IbrTargetObjectState -Type')
        $script:Revalidate | Should -Match "Environment -ne 'Test'"
    }

    It 'calls no write function and does not read assignments unless asked' {
        $script:Revalidate | Should -Not -Match 'Invoke-IbrRestorePlan|Invoke-IbrRestoreRollback|New-IbrTargetObject|Remove-IbrTargetObject|-Method (POST|PATCH|PUT|DELETE)'
        $script:Revalidate | Should -Match 'if \(-not \$IncludeAssignments\) \{ \$readType\.assignments = \$null \}'
    }

    It 'lists the normalized annotations in the restore validation result' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $run = Invoke-TestRun -Planned (New-TestPlan -TargetTenant $script:TargetTenant -PlanArgs @{ IncludeType = @('SettingsCatalogPolicy') })
        foreach ($item in @($run.Report.items)) { $item.validation.PSObject.Properties.Name | Should -Contain 'normalized' }
    }

    It 'writes the S1 choice value as Graph returns it, without an @odata.type annotation' {
        $script:Synthetic | Should -Match "choiceSettingValue\s+= \[ordered\]@\{\s+value"
        $script:Synthetic | Should -Not -Match 'deviceManagementConfigurationChoiceSettingValue'
    }
}

Describe 'Legacy endpoint security policy (type 17)' {
    BeforeAll {
        $script:Legacy = @($script:Source.Items | Where-Object TypeKey -eq 'EndpointSecurityIntent')[0]
        function New-LegacyPlan([string]$Mode, $Source = $script:Source) { New-TestPlan -TargetTenant $script:TargetTenant -Source $Source -PlanArgs @{ Mode = $Mode; IncludeKey = @($script:Legacy.Key) } }
        # Preview, then the run with the write policy of that preview, as the command line and the window do.
        function Invoke-LegacyRun($Planned, $Source = $script:Source) {
            $preview = @(Get-IbrPlanChangePreview -Plan $Planned.Plan -Source $Source -Map $Planned.Map)
            $writes = Get-IbrPlanWritePattern -Plan $Planned.Plan -Source $Source -Preview $preview
            $allowed = @($writes.Allowed); if ($allowed.Count -eq 0) { $allowed = @('^$') }
            $before = $script:IbrFakeStore.Writes.Count
            Set-IbrGraphWritePolicy -AllowedPattern $allowed -CreatePattern $writes.Create -Confirm:$false
            try { $run = Invoke-TestRun -Planned $Planned -Source $Source; $tripped = (Get-IbrGraphWritePolicyState).Tripped }
            finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
            return [pscustomobject]@{ Run = $run; Item = @($run.Report.items)[0]; Tripped = $tripped; Preview = $preview[0]; Sent = @($script:IbrFakeStore.Writes | Select-Object -Skip $before | ForEach-Object { '{0} /beta{1}' -f $_.Method, $_.Path }) }
        }
    }

    It 'is backed up without its categories, that Graph refuses to list' {
        $script:Legacy | Should -Not -BeNullOrEmpty
        @($script:Legacy.Envelope.object.settings).Count | Should -Be 1
        $script:Legacy.Envelope.object.PSObject.Properties['categories'] | Should -BeNullOrEmpty
        @($script:Source.Manifest.types | Where-Object key -eq 'EndpointSecurityIntent')[0].failed | Should -Be 0
    }

    It 'announces every write it sends: template at the creation, settings at the update, then rolls both back' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $created = Invoke-LegacyRun (New-LegacyPlan 'MissingOnly')
        @($created.Preview.writes)[0] | Should -Be "POST /beta/deviceManagement/templates/$($script:Legacy.Envelope.object.templateId)/createInstance"
        $created.Sent[0] | Should -Be @($created.Preview.writes)[0]
        $created.Tripped | Should -BeFalse
        $created.Item.validation.status | Should -Not -Be 'Failed'
        $id = [string]$created.Item.targetId
        (Invoke-LegacyRun (New-LegacyPlan 'MissingAndUpdate')).Sent.Count | Should -Be 0 -Because 'the same restore again writes nothing'

        $changed = Import-IbrRestoreSource -Path $script:BackupPath -Catalog $script:Catalog
        $setting = @(@($changed.Items | Where-Object Key -eq $script:Legacy.Key)[0].Envelope.object.settings)[0]
        $setting.value = $false; $setting.valueJson = 'false'
        $updated = Invoke-LegacyRun (New-LegacyPlan 'MissingAndUpdate' $changed) $changed
        $updated.Tripped | Should -BeFalse -Because 'the second write of the update is announced too'
        @($updated.Preview.writes) | Should -Be $updated.Sent -Because 'the preview names each request as it is sent'
        $updated.Sent | Should -Be @("PATCH /beta/deviceManagement/intents/$id", "POST /beta/deviceManagement/intents/$id/updateSettings")
        $updated.Item.validation.status | Should -Not -Be 'Failed'

        foreach ($run in @($updated, $created)) {
            $announced = @(Get-IbrRollbackPreview -RunFolder $run.Run.RunFolder -Catalog $script:Catalog)
            Set-IbrGraphWritePolicy -AllowedPattern @(Get-IbrRollbackWritePattern -Preview $announced) -Confirm:$false
            try { $rollback = Invoke-IbrRestoreRollback -RunFolder $run.Run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false }
            finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
            $rollback.Status | Should -Be 'Completed'
            @($rollback.Items | ForEach-Object verification | Select-Object -Unique) | Should -Be @('Verified')
        }
    }
}

Describe 'Change preview, idempotence and verified rollback (scenarios S2 to S4)' {
    BeforeAll {
        # The assigned fixture policy: a string setting and a secret setting (kept from the target on update).
        $script:ScItem = @($script:Source.Items | Where-Object { $_.TypeKey -eq 'SettingsCatalogPolicy' -and @($_.Assignments).Count -gt 0 }) | Select-Object -First 1
        $script:ScKey = $script:ScItem.Key
        function Get-ChangedSource {
            # Same backup with one non-secret value changed (scenario S2).
            $changed = Import-IbrRestoreSource -Path $script:BackupPath -Catalog $script:Catalog
            $item = @($changed.Items | Where-Object Key -eq $script:ScKey)[0]
            $instance = @($item.Envelope.object.settings | Where-Object { [string]$_.settingInstance.simpleSettingValue.'@odata.type' -like '*StringSettingValue' })[0].settingInstance
            $instance.simpleSettingValue.value = [string]$instance.simpleSettingValue.value + '/changed'
            return $changed
        }
        function New-ScPlan([string]$Mode, $Source = $script:Source) { New-TestPlan -TargetTenant $script:TargetTenant -Source $Source -PlanArgs @{ Mode = $Mode; IncludeKey = @($script:ScKey) } }
        function Get-Preview($Planned, $Source = $script:Source) { @(Get-IbrPlanChangePreview -Plan $Planned.Plan -Source $Source -Map $Planned.Map) }
        function Invoke-PolicedRun($Planned, $Preview, $Source = $script:Source) {
            $writes = Get-IbrPlanWritePattern -Plan $Planned.Plan -Source $Source -Preview $Preview
            $allowed = @($writes.Allowed); if ($allowed.Count -eq 0) { $allowed = @('^$') }
            Set-IbrGraphWritePolicy -AllowedPattern $allowed -CreatePattern $writes.Create -Confirm:$false
            try { $run = Invoke-TestRun -Planned $Planned -Source $Source; $tripped = (Get-IbrGraphWritePolicyState).Tripped }
            finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
            return [pscustomobject]@{ Run = $run; Tripped = $tripped }
        }
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $script:CreateRun = Invoke-TestRun -Planned (New-ScPlan -Mode MissingOnly)
        $script:TargetId = [string]@($script:CreateRun.Report.items | Where-Object action -eq 'Create')[0].targetId
    }
    AfterEach { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }

    It 'previews nothing to write for an identical restore and sends no write (idempotence)' {
        $planned = New-ScPlan -Mode MissingAndUpdate
        $preview = Get-Preview $planned
        $preview.status | Should -Be @('NoChange')
        @($preview[0].writes).Count | Should -Be 0
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-PolicedRun $planned $preview
        $result.Tripped | Should -BeFalse
        $script:IbrFakeStore.Writes.Count | Should -Be $before
        @($result.Run.Report.items)[0].operations | Should -Contain 'UPDATE (already up to date)'
    }

    It 'previews the changed property, writes only it, then puts the initial value back (update)' {
        $changed = Get-ChangedSource
        $planned = New-ScPlan -Mode MissingAndUpdate -Source $changed
        $preview = Get-Preview $planned $changed
        $preview.status | Should -Be @('WillWrite')
        @($preview[0].objectChanges | Where-Object { $_ -like 'settings*SettingValue.value (Changed)' }).Count | Should -Be 1
        @($preview[0].writes) | Should -Be @("PUT /beta/deviceManagement/configurationPolicies/$($script:TargetId)")
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-PolicedRun $planned $preview $changed
        $result.Tripped | Should -BeFalse
        @($script:IbrFakeStore.Writes | Select-Object -Skip $before | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) | Should -Be @("PUT /deviceManagement/configurationPolicies/$($script:TargetId)")
        @($result.Run.Report.items)[0].validation.status | Should -Not -Be 'Failed'
        (Get-Preview (New-ScPlan -Mode MissingAndUpdate -Source $changed) $changed).status | Should -Be @('NoChange') -Because 'a second identical restore writes nothing'
        $script:UpdateRunFolder = $result.Run.RunFolder

        $back = New-ScPlan -Mode MissingAndUpdate
        $backPreview = Get-Preview $back
        $backPreview.status | Should -Be @('WillWrite')
        $backResult = Invoke-PolicedRun $back $backPreview
        $backResult.Tripped | Should -BeFalse
        (Get-Preview (New-ScPlan -Mode MissingAndUpdate)).status | Should -Be @('NoChange') -Because 'the initial value is back'
    }

    It 'previews the assignments to add, applies them and writes nothing the second time (assignments)' {
        $null = Invoke-IbrGraphRequest -Method POST -Uri "/deviceManagement/configurationPolicies/$($script:TargetId)/assign" -Api beta -Body @{ assignments = @() }
        $planned = New-ScPlan -Mode AssignmentsOnly
        $preview = Get-Preview $planned
        $preview.status | Should -Be @('WillWrite')
        @($preview[0].assignmentsAdded).Count | Should -Be @($script:ScItem.Assignments).Count
        @($preview[0].assignmentsRemoved).Count | Should -Be 0
        @($preview[0].writes) | Should -Be @("POST /beta/deviceManagement/configurationPolicies/$($script:TargetId)/assign")
        $result = Invoke-PolicedRun $planned $preview
        $result.Tripped | Should -BeFalse
        @($result.Run.Report.items)[0].validation.status | Should -Not -Be 'Failed'
        $script:AssignRunFolder = $result.Run.RunFolder
        $again = Get-Preview (New-ScPlan -Mode AssignmentsOnly)
        $again.status | Should -Be @('NoChange')
        @($again[0].assignmentsKept).Count | Should -Be @($script:ScItem.Assignments).Count
    }

    It 'refuses an assignment write that the preview did not find needed' {
        $planned = New-ScPlan -Mode AssignmentsOnly
        $preview = Get-Preview $planned
        $writes = Get-IbrPlanWritePattern -Plan $planned.Plan -Source $script:Source -Preview $preview
        @($writes.Allowed).Count | Should -Be 0
        Set-IbrGraphWritePolicy -AllowedPattern @('^$') -Confirm:$false
        { Invoke-IbrGraphRequest -Method POST -Uri "/deviceManagement/configurationPolicies/$($script:TargetId)/assign" -Api beta -Body @{ assignments = @() } } | Should -Throw '*write policy*'
    }

    It 'previews a rollback without writing, then rolls back and verifies each operation (rollback)' {
        $before = $script:IbrFakeStore.Writes.Count
        $assignPreview = @(Get-IbrRollbackPreview -RunFolder $script:AssignRunFolder -Catalog $script:Catalog)
        $script:IbrFakeStore.Writes.Count | Should -Be $before
        $assignPreview[0].operation | Should -Be 'ASSIGN'
        $assignPreview[0].status | Should -Be 'WillWrite'
        @($assignPreview[0].changes | Where-Object { $_ -like 'assignment removed:*' }).Count | Should -Be @($script:ScItem.Assignments).Count
        @(Get-IbrRollbackWritePattern -Preview $assignPreview) | Should -Be @('^POST ' + [regex]::Escape("/beta/deviceManagement/configurationPolicies/$($script:TargetId)/assign") + '$')
        $rollback = Invoke-IbrRestoreRollback -RunFolder $script:AssignRunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        $rollback.Status | Should -Be 'Completed'
        @($rollback.Items)[0].verification | Should -Be 'Verified'

        $createPreview = @(Get-IbrRollbackPreview -RunFolder $script:CreateRun.RunFolder -Catalog $script:Catalog)
        ($createPreview | Where-Object operation -eq 'CREATE').writes | Should -Be @("DELETE /beta/deviceManagement/configurationPolicies/$($script:TargetId)")
        $deleteRollback = Invoke-IbrRestoreRollback -RunFolder $script:CreateRun.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        $deleteRollback.Status | Should -Be 'Completed'
        @($deleteRollback.Items | Where-Object operation -eq 'CREATE')[0].verification | Should -Be 'Verified'
        (@(Get-IbrRollbackPreview -RunFolder $script:CreateRun.RunFolder -Catalog $script:Catalog) | Where-Object operation -eq 'CREATE').status | Should -Be 'AlreadyRolledBack'
    }

    It 'reports a rollback whose verification finds the target different' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $created = Invoke-TestRun -Planned (New-ScPlan -Mode MissingOnly)
        # The DELETE is accepted but the object stays (replication delay that never ends).
        $fake = & (Get-Module SmartM365.IntuneBackupRecovery.Graph) { $script:IbrGraphTransport }
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) if ($Method -eq 'DELETE') { return '' }; & $fake $Method $Uri $Body }.GetNewClosure()
        try { $rollback = Invoke-IbrRestoreRollback -RunFolder $created.RunFolder -Catalog $script:Catalog -VerifyAttempts 2 -VerifyDelaySeconds 0 -Confirm:$false }
        finally { Set-IbrGraphTransport -Transport $fake }
        $item = @($rollback.Items | Where-Object operation -eq 'CREATE')[0]
        $item.verification | Should -Be 'Failed'
        $item.verificationDetails | Should -Contain 'the object still exists'
        $rollback.Status | Should -Be 'CompletedWithErrors'
    }

    It 'verifies a deleted policy when Intune answers HTTP 400 ResourceNotFound instead of 404' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $created = Invoke-TestRun -Planned (New-ScPlan -Mode MissingOnly)
        $targetId = [string](@(Read-IbrRestoreJournal -RunFolder $created.RunFolder | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Succeeded' })[0].targetId)
        $fake = & (Get-Module SmartM365.IntuneBackupRecovery.Graph) { $script:IbrGraphTransport }
        $newError = ${function:New-IbrFakeHttpException}
        $deleted = [ref]$false
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if ($Method -eq 'DELETE') { $deleted.Value = $true; return (& $fake $Method $Uri $Body) }
            if ($deleted.Value -and $Method -eq 'GET' -and ([Uri]$Uri).AbsolutePath -like "*/configurationPolicies/$targetId") { throw (& $newError -StatusCode 400 -Message '{"error":{"code":"ResourceNotFound","message":"An error has occurred"}}') }
            & $fake $Method $Uri $Body
        }.GetNewClosure()
        try { $rollback = Invoke-IbrRestoreRollback -RunFolder $created.RunFolder -Catalog $script:Catalog -VerifyAttempts 2 -VerifyDelaySeconds 0 -Confirm:$false }
        finally { Set-IbrGraphTransport -Transport $fake }
        $item = @($rollback.Items | Where-Object operation -eq 'CREATE')[0]
        $item.status | Should -Be 'RolledBack'
        $item.verification | Should -Be 'Verified'
        $rollback.Status | Should -Be 'Completed'
        @(Read-IbrRestoreJournal -RunFolder $created.RunFolder | Where-Object { $_.operation -eq 'VERIFY_ROLLBACK_CREATE' }).status | Should -Be 'Verified'
    }

    It 'keeps any other HTTP 400 after a delete as a real error, never as a deleted object' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $created = Invoke-TestRun -Planned (New-ScPlan -Mode MissingOnly)
        $targetId = [string](@(Read-IbrRestoreJournal -RunFolder $created.RunFolder | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Succeeded' })[0].targetId)
        $fake = & (Get-Module SmartM365.IntuneBackupRecovery.Graph) { $script:IbrGraphTransport }
        $newError = ${function:New-IbrFakeHttpException}
        $deleted = [ref]$false
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if ($Method -eq 'DELETE') { $deleted.Value = $true; return (& $fake $Method $Uri $Body) }
            if ($deleted.Value -and $Method -eq 'GET' -and ([Uri]$Uri).AbsolutePath -like "*/configurationPolicies/$targetId") { throw (& $newError -StatusCode 400 -Message '{"error":{"code":"BadRequest","message":"Invalid request"}}') }
            & $fake $Method $Uri $Body
        }.GetNewClosure()
        try { $rollback = Invoke-IbrRestoreRollback -RunFolder $created.RunFolder -Catalog $script:Catalog -VerifyAttempts 2 -VerifyDelaySeconds 0 -Confirm:$false }
        finally { Set-IbrGraphTransport -Transport $fake }
        $item = @($rollback.Items | Where-Object operation -eq 'CREATE')[0]
        $item.verification | Should -Be 'Failed'
        $item.status | Should -Be 'RolledBack' -Because 'the DELETE itself succeeded'
        $item.verificationDetails[0] | Should -BeLike 'the verification read failed:*HTTP 400*'
        $rollback.Status | Should -Be 'CompletedWithErrors'
        $journal = @(Read-IbrRestoreJournal -RunFolder $created.RunFolder | Where-Object { $_.operation -like '*ROLLBACK_CREATE' })
        @($journal | ForEach-Object { '{0} {1}' -f $_.operation, $_.status }) | Should -Be @('ROLLBACK_CREATE Started', 'ROLLBACK_CREATE Succeeded', 'VERIFY_ROLLBACK_CREATE Failed')
        $journal[2].message | Should -BeLike '*HTTP 400*'
        $state = @(Get-IbrRollbackVerificationState -RunFolder $created.RunFolder | Where-Object operation -eq 'ROLLBACK_CREATE')[0]
        $state.rollback | Should -Be 'Succeeded'
        $state.verification | Should -Be 'Failed'
        $state.reconciled | Should -BeFalse
    }

    It 'records a failed DELETE as ROLLBACK_CREATE Failed, without any verification entry' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $created = Invoke-TestRun -Planned (New-ScPlan -Mode MissingOnly)
        $fake = & (Get-Module SmartM365.IntuneBackupRecovery.Graph) { $script:IbrGraphTransport }
        $newError = ${function:New-IbrFakeHttpException}
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) if ($Method -eq 'DELETE') { throw (& $newError -StatusCode 403 -Message 'Forbidden') }; & $fake $Method $Uri $Body }.GetNewClosure()
        try { $rollback = Invoke-IbrRestoreRollback -RunFolder $created.RunFolder -Catalog $script:Catalog -VerifyAttempts 1 -VerifyDelaySeconds 0 -Confirm:$false }
        finally { Set-IbrGraphTransport -Transport $fake }
        $item = @($rollback.Items | Where-Object operation -eq 'CREATE')[0]
        $item.status | Should -Be 'Failed'
        $item.verification | Should -Be ''
        @(Read-IbrRestoreJournal -RunFolder $created.RunFolder | Where-Object { $_.operation -like '*ROLLBACK_CREATE' } | ForEach-Object { '{0} {1}' -f $_.operation, $_.status }) | Should -Be @('ROLLBACK_CREATE Started', 'ROLLBACK_CREATE Failed')
        (@(Get-IbrRollbackVerificationState -RunFolder $created.RunFolder)[0]).rollback | Should -Be 'Failed'
    }

    It 'reconciles a failed verification by appending one entry, never changing the journal before it' {
        $folder = Join-Path $TestDrive 'reconcile\20261218-212400-aaaaaa'
        [void](New-Item -ItemType Directory -Path $folder -Force)
        $base = @{ runId = '20261218-212400-aaaaaa'; itemKey = 'SettingsCatalogPolicy|s1'; typeKey = 'SettingsCatalogPolicy'; sourceId = 's1'; displayName = 'IBR-TEST - S1'; endpoint = '/deviceManagement/configurationPolicies' }
        $lines = @(
            ($base + @{ seq = 1; operation = 'CREATE'; status = 'Started' }),
            ($base + @{ seq = 2; operation = 'CREATE'; status = 'Succeeded'; targetId = 't1'; refSeq = 1 }),
            ($base + @{ seq = 3; operation = 'ROLLBACK_CREATE'; status = 'Started'; targetId = 't1'; refSeq = 2 }),
            ($base + @{ seq = 4; operation = 'ROLLBACK_CREATE'; status = 'Succeeded'; targetId = 't1'; refSeq = 2 }),
            ($base + @{ seq = 5; operation = 'ROLLBACK_CREATE'; status = 'Failed'; targetId = 't1'; refSeq = 2; message = 'GET failed (HTTP 400): ResourceNotFound' })
        ) | ForEach-Object { [pscustomobject]$_ | ConvertTo-Json -Compress }
        $journalPath = Join-Path $folder 'journal.jsonl'
        [IO.File]::WriteAllText($journalPath, (($lines -join "`n") + "`n"), [Text.UTF8Encoding]::new($false))
        $before = [IO.File]::ReadAllBytes($journalPath)
        $state = @(Get-IbrRollbackVerificationState -RunFolder $folder)[0]
        $state.rollback | Should -Be 'Succeeded'
        $state.verification | Should -Be 'Failed' -Because 'a ROLLBACK_CREATE Failed after Succeeded is a failed verification of an older engine'
        @($state.failedVerifications) | Should -Be @(5)

        $written = Add-IbrRollbackReconciliation -RunFolder $folder -RefSeq 2 -Evidence 'GET -> HTTP 400 ResourceNotFound' -Confirm:$false
        $written | Should -Be 6
        $after = [IO.File]::ReadAllBytes($journalPath)
        [Linq.Enumerable]::SequenceEqual([byte[]]$before, [byte[]]($after[0..($before.Length - 1)])) | Should -BeTrue -Because 'the five entries are kept byte for byte'
        $entry = @(Read-IbrRestoreJournal -RunFolder $folder)[-1]
        $entry.seq | Should -Be 6
        $entry.operation | Should -Be 'VERIFY_ROLLBACK_CREATE'
        $entry.status | Should -Be 'Verified'
        $entry.refSeq | Should -Be 2
        $entry.reconciles | Should -Be 5
        $entry.targetId | Should -Be 't1'
        $entry.message | Should -BeLike '*seq 5 (ROLLBACK_CREATE Failed)*kept as recorded*HTTP 400 ResourceNotFound*'
        $state = @(Get-IbrRollbackVerificationState -RunFolder $folder)[0]
        $state.verification | Should -Be 'Verified'
        $state.reconciled | Should -BeTrue
        $state.reconciledBySeq | Should -Be 6
        $state.reconciles | Should -Be 5
        @($state.failedVerifications) | Should -Be @(5) -Because 'the failure stays visible'
        { Add-IbrRollbackReconciliation -RunFolder $folder -RefSeq 2 -Evidence 'again' -Confirm:$false } | Should -Throw '*no failed verification to reconcile*'
        @(Read-IbrRestoreJournal -RunFolder $folder).Count | Should -Be 6
    }

    It 'refuses a reconciliation without a succeeded rollback, and writes nothing under WhatIf' {
        $folder = Join-Path $TestDrive 'reconcile\20261218-212400-bbbbbb'
        [void](New-Item -ItemType Directory -Path $folder -Force)
        $base = @{ runId = '20261218-212400-bbbbbb'; typeKey = 'SettingsCatalogPolicy'; endpoint = '/deviceManagement/configurationPolicies'; targetId = 't2' }
        $lines = @(
            ($base + @{ seq = 1; operation = 'CREATE'; status = 'Succeeded' }),
            ($base + @{ seq = 2; operation = 'ROLLBACK_CREATE'; status = 'Started'; refSeq = 1 }),
            ($base + @{ seq = 3; operation = 'ROLLBACK_CREATE'; status = 'Failed'; refSeq = 1; message = 'DELETE failed (HTTP 403)' })
        ) | ForEach-Object { [pscustomobject]$_ | ConvertTo-Json -Compress }
        [IO.File]::WriteAllText((Join-Path $folder 'journal.jsonl'), (($lines -join "`n") + "`n"), [Text.UTF8Encoding]::new($false))
        { Add-IbrRollbackReconciliation -RunFolder $folder -RefSeq 1 -Evidence 'x' -Confirm:$false } | Should -Throw '*did not succeed*'
        { Add-IbrRollbackReconciliation -RunFolder $folder -RefSeq 9 -Evidence 'x' -Confirm:$false } | Should -Throw '*No rollback of seq 9*'
        $lines2 = @($lines[0], ($base + @{ seq = 2; operation = 'ROLLBACK_CREATE'; status = 'Succeeded'; refSeq = 1 } | ForEach-Object { [pscustomobject]$_ | ConvertTo-Json -Compress }), ($base + @{ seq = 3; operation = 'VERIFY_ROLLBACK_CREATE'; status = 'Failed'; refSeq = 1 } | ForEach-Object { [pscustomobject]$_ | ConvertTo-Json -Compress }))
        [IO.File]::WriteAllText((Join-Path $folder 'journal.jsonl'), (($lines2 -join "`n") + "`n"), [Text.UTF8Encoding]::new($false))
        Add-IbrRollbackReconciliation -RunFolder $folder -RefSeq 1 -Evidence 'x' -WhatIf | Should -BeNullOrEmpty
        @(Read-IbrRestoreJournal -RunFolder $folder).Count | Should -Be 3
    }

    It 'gives the rollback a dry run, a run folder tenant check and a write policy in the CLI' {
        $cli = Get-Content -LiteralPath (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.ps1') -Raw
        $cli | Should -Match '\[switch\]\$DryRun'
        $cli | Should -Match 'if \(\$Action -eq ''Plan'' -or \$DryRun\) \{'
        $cli | Should -Match 'The run folder belongs to tenant'
        $cli.IndexOf('Get-IbrRollbackPreview') | Should -BeLessThan $cli.IndexOf('Invoke-IbrRestoreRollback -RunFolder')
        $cli.IndexOf('Get-IbrRollbackWritePattern') | Should -BeLessThan $cli.IndexOf('Invoke-IbrRestoreRollback -RunFolder')
        $cli | Should -Match 'Get-IbrPlanWritePattern -Plan \$plan -Source \$source -Preview \$changePreview'
    }

    It 'writes the S2 and S3 synthetic scenarios with IBR-TEST objects only' {
        $synthetic = Get-Content -LiteralPath (Join-Path $script:AppRoot 'Tools\SyntheticBackups\SmartM365-IntuneBackupRecovery-New-SyntheticBackup.ps1') -Raw
        $synthetic | Should -Match "ValidateSet\('S1', 'S2', 'S3', 'S5', 'S6', 'S7', 'S11', 'S12', 'G1', 'G2', 'G3', 'G4', 'G5', 'G6', 'G7', 'G8'\)"
        $synthetic | Should -Match 'allowcortana_1'
        $synthetic | Should -Match "displayName = 'IBR-TEST - Devices'"
        $synthetic | Should -Match "displayName = 'IBR-TEST - Exclusion'"
        $synthetic | Should -Match 'exclusionGroupAssignmentTarget'
        @([regex]::Matches($synthetic, "displayName = '([^']+)'") | ForEach-Object { $_.Groups[1].Value } | Where-Object { $_ -notlike 'IBR-TEST - *' -and $_ -ne 'Default' }).Count | Should -Be 0 -Because 'only IBR-TEST objects, and the built-in Default scope tag (never written)'
    }
}

Describe 'Restore to the same tenant' {
    It 'writes nothing when the tenant already matches the backup' {
        Initialize-IbrFakeWritableGraph
        $planned = New-TestPlan -TargetTenant $script:SourceTenant
        $planned.Plan.summary.Create | Should -Be 0
        (Get-PlanItem $planned.Plan 'PowerShellScript' 'Contoso set wallpaper').match | Should -Be 'Id'
        $run = Invoke-TestRun -Planned $planned
        $script:IbrFakeStore.Writes.Count | Should -Be 0
        $run.Report.counts.Failed | Should -Be 0
    }

    It 'recreates a deleted object with its assignment' {
        Initialize-IbrFakeWritableGraph -Mutate { param($store) $store.Collections['beta /deviceManagement/deviceManagementScripts'].Remove('95000001-e4f5-4a6b-97c8-d9e0f1a2b301') }
        $planned = New-TestPlan -TargetTenant $script:SourceTenant
        $planned.Plan.summary.Create | Should -Be 1
        $run = Invoke-TestRun -Planned $planned
        $script = Get-RunItem $run 'PowerShellScript' 'Contoso set wallpaper'
        $script.status | Should -Be 'Succeeded'
        $script.validation.status | Should -Be 'Verified'
        $assignments = @(Get-IbrFakeChild -CollectionPath '/deviceManagement/deviceManagementScripts' -Id $script.targetId -Suffix 'assignments')
        $assignments[0].target.'@odata.type' | Should -Be '#microsoft.graph.allDevicesAssignmentTarget'
    }

    It 'puts back a changed object, keeps a snapshot and rolls it back on request' {
        $id = 'dc000004-3a4b-4c5d-8e9f-0a1b2c3d4ea4'
        Initialize-IbrFakeWritableGraph -Mutate { param($store) $store.Collections['beta /deviceManagement/deviceConfigurations'][$id]['featureUpdatesDeferralPeriodInDays'] = 7 }
        $run = Invoke-TestRun -Planned (New-TestPlan -TargetTenant $script:SourceTenant -PlanArgs @{ Mode = 'MissingAndUpdate' })
        $ring = Get-RunItem $run 'WindowsUpdateRing' 'Contoso ring pilot'
        $ring.operations | Should -Contain 'UPDATE'
        $ring.validation.status | Should -Be 'Verified'
        $script:IbrFakeStore.Collections['beta /deviceManagement/deviceConfigurations'][$id]['featureUpdatesDeferralPeriodInDays'] | Should -Be 30
        @($run.Items | Where-Object { $_.operations -contains 'UPDATE' }).Count | Should -Be 1 -Because 'unchanged objects are not written'
        $snapshot = @(Get-ChildItem -LiteralPath (Join-Path $run.RunFolder 'snapshot') -Filter '*WindowsUpdateRing*')[0]
        (Read-IbrJsonFile -Path $snapshot.FullName).object.featureUpdatesDeferralPeriodInDays | Should -Be 7
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -Confirm:$false
        $rollback.Status | Should -Be 'Completed'
        $script:IbrFakeStore.Collections['beta /deviceManagement/deviceConfigurations'][$id]['featureUpdatesDeferralPeriodInDays'] | Should -Be 7
    }

    It 'keeps the secret settings of the target when it updates a Settings Catalog policy' {
        $id = '5c000001-7d8e-4f90-a1b2-c3d4e5f6a701'
        Initialize-IbrFakeWritableGraph -Mutate { param($store) $store.Collections['beta /deviceManagement/configurationPolicies'][$id]['description'] = 'changed' }
        $run = Invoke-TestRun -Planned (New-TestPlan -TargetTenant $script:SourceTenant -PlanArgs @{ Mode = 'MissingAndUpdate' })
        $edge = Get-RunItem $run 'SettingsCatalogPolicy' 'Contoso Edge baseline'
        $edge.operations | Should -Contain 'UPDATE'
        $settings = @(Get-IbrFakeChild -CollectionPath '/deviceManagement/configurationPolicies' -Id $id -Suffix 'settings')
        @($settings | Where-Object { $_.settingInstance.settingDefinitionId -eq 'device_vendor_msft_policy_config_contoso_apikey' }).Count | Should -Be 1
        $edge.limitations | Should -Contain "Setting device_vendor_msft_policy_config_contoso_apikey holds a secret value that was not exported: the target's current value was kept."
    }

    It 'creates suffixed copies and leaves the originals unchanged' {
        Initialize-IbrFakeWritableGraph
        $run = Invoke-TestRun -Planned (New-TestPlan -TargetTenant $script:SourceTenant -PlanArgs @{ Mode = 'Copy'; CopySuffix = ' - copy' })
        $run.Report.counts.Failed | Should -Be 0
        $names = @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceManagementScripts' | ForEach-Object { $_['displayName'] })
        $names | Should -Contain 'Contoso set wallpaper'
        $names | Should -Contain 'Contoso set wallpaper - copy'
        @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like '*/assign' }).Count | Should -Be 0
    }

    It 'restores removed assignments and keeps or replaces the others' {
        $id = 'dc000001-3a4b-4c5d-8e9f-0a1b2c3d4ea1'
        $extra = @{ id = 'extra-1'; target = @{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget' } }
        $mutate = { param($store) $store.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments'].Clear(); $store.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments'].Add($extra) }.GetNewClosure()
        Initialize-IbrFakeWritableGraph -Mutate $mutate
        $run = Invoke-TestRun -Planned (New-TestPlan -TargetTenant $script:SourceTenant -PlanArgs @{ Mode = 'AssignmentsOnly' })
        (Get-RunItem $run 'DeviceConfiguration' 'Contoso OMA custom').validation.status | Should -Be 'Verified'
        $targets = @(Get-IbrFakeChild -CollectionPath '/deviceManagement/deviceConfigurations' -Id $id -Suffix 'assignments' | ForEach-Object { $_.target.'@odata.type' })
        $targets | Should -Contain '#microsoft.graph.allLicensedUsersAssignmentTarget'
        $targets | Should -Contain '#microsoft.graph.groupAssignmentTarget'

        Initialize-IbrFakeWritableGraph -Mutate $mutate
        $run = Invoke-TestRun -Planned (New-TestPlan -TargetTenant $script:SourceTenant -PlanArgs @{ Mode = 'AssignmentsOnly'; AssignmentMode = 'Replace' })
        $targets = @(Get-IbrFakeChild -CollectionPath '/deviceManagement/deviceConfigurations' -Id $id -Suffix 'assignments' | ForEach-Object { $_.target.'@odata.type' })
        $targets | Should -Be @('#microsoft.graph.groupAssignmentTarget')
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -Confirm:$false
        $rollback.Status | Should -Be 'Completed'
        $targets = @(Get-IbrFakeChild -CollectionPath '/deviceManagement/deviceConfigurations' -Id $id -Suffix 'assignments' | ForEach-Object { $_.target.'@odata.type' })
        $targets | Should -Be @('#microsoft.graph.allLicensedUsersAssignmentTarget')
    }

    It 'only assigns apps whose content is not in the backup' {
        Initialize-IbrFakeWritableGraph -Mutate { param($store) $store.Children['beta /deviceAppManagement/mobileApps/a0000002-c8d9-4e0f-b1a2-b3c4d5e6f702'] = @{} }
        $copy = Join-Path $TestDrive 'lob-assigned'
        Copy-Item -LiteralPath $script:BackupPath -Destination $copy -Recurse
        $source = Import-IbrRestoreSource -Path $copy -Catalog $script:Catalog
        $lob = @($source.Items | Where-Object { $_.TypeKey -eq 'AppWithContent' })[0]
        $lob.Assignments = @([pscustomobject]@{ intent = 'available'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget' } })
        $plan = (New-TestPlan -TargetTenant $script:SourceTenant -Source $source -PlanArgs @{ Mode = 'MissingAndUpdate' }).Plan
        $item = Get-PlanItem $plan 'AppWithContent' 'Contoso LOB tool'
        $item.action | Should -Be 'Assign'
        $item.reasons[0] | Should -BeLike '*only its assignments*'
    }

    It 'never creates, updates or deletes an app with content, whatever the mode (type 27, outside validation mode)' {
        $lobId = 'a0000002-c8d9-4e0f-b1a2-b3c4d5e6f702'
        $copy = Join-Path $TestDrive 'lob-every-mode'
        Copy-Item -LiteralPath $script:BackupPath -Destination $copy -Recurse
        $source = Import-IbrRestoreSource -Path $copy -Catalog $script:Catalog
        $lob = @($source.Items | Where-Object { $_.TypeKey -eq 'AppWithContent' })[0]
        $lob.Envelope.object.installCommandLine = 'changed.exe'
        $lob.Assignments = @([pscustomobject]@{ intent = 'available'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget' } })
        $assign = "POST /deviceAppManagement/mobileApps/$lobId/assign"
        $expected = @{ MissingOnly = 'Skip'; MissingAndUpdate = 'Assign'; AssignmentsOnly = 'Assign'; Copy = 'Blocked' }
        foreach ($mode in $expected.Keys) {
            foreach ($assignmentMode in @('Merge', 'Replace')) {
                $because = "$mode $assignmentMode"
                Initialize-IbrFakeWritableGraph -Mutate { param($store) $store.Children["beta /deviceAppManagement/mobileApps/$lobId"] = @{} }.GetNewClosure()
                $planned = New-TestPlan -TargetTenant $script:SourceTenant -Source $source -Strict -PlanArgs @{ Mode = $mode; AssignmentMode = $assignmentMode; IncludeKey = @($lob.Key) }
                (Get-PlanItem $planned.Plan 'AppWithContent' 'Contoso LOB tool').action | Should -Be $expected[$mode] -Because $because
                $run = Invoke-TestRun -Planned $planned -Source $source
                $sent = @($script:IbrFakeStore.Writes | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path })
                if ($expected[$mode] -ne 'Assign') { $sent.Count | Should -Be 0 -Because $because; continue }
                $sent | Should -Be @($assign) -Because $because
                (Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -Confirm:$false).Status | Should -Be 'Completed' -Because $because
                @($script:IbrFakeStore.Writes | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) | Should -Be @($assign, $assign) -Because "the rollback of $because only removes assignments"
            }
        }

        foreach ($mode in $expected.Keys) {
            Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
            $planned = New-TestPlan -TargetTenant $script:TargetTenant -Source $source -Strict -PlanArgs @{ Mode = $mode; IncludeKey = @($lob.Key) }
            (Get-PlanItem $planned.Plan 'AppWithContent' 'Contoso LOB tool').action | Should -BeIn @('Blocked', 'Skip') -Because "the app is absent, $mode"
            $null = Invoke-TestRun -Planned $planned -Source $source
            @($script:IbrFakeStore.Writes).Count | Should -Be 0 -Because "the app is absent, $mode"
        }
    }

    It 'restores only the assignments of a store-synced app, never the app itself (type 28)' {
        $vppId = 'a0000003-c8d9-4e0f-b1a2-b3c4d5e6f703'
        Initialize-IbrFakeWritableGraph -Mutate { param($store) $store.Children["beta /deviceAppManagement/mobileApps/$vppId"] = @{} }.GetNewClosure()
        $copy = Join-Path $TestDrive 'vpp-assigned'
        Copy-Item -LiteralPath $script:BackupPath -Destination $copy -Recurse
        $source = Import-IbrRestoreSource -Path $copy -Catalog $script:Catalog
        $vpp = @($source.Items | Where-Object { $_.TypeKey -eq 'AppStoreSynced' })[0]
        $vpp.Assignments = @([pscustomobject]@{ intent = 'required'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' }; settings = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.iosVppAppAssignmentSettings'; useDeviceLicensing = $true; vpnConfigurationId = $null } })
        foreach ($mode in @('MissingAndUpdate', 'AssignmentsOnly')) {
            $item = Get-PlanItem (New-TestPlan -TargetTenant $script:SourceTenant -Source $source -PlanArgs @{ Mode = $mode; IncludeKey = @($vpp.Key) }).Plan 'AppStoreSynced' 'Contoso Viewer'
            $item.action | Should -Be 'Assign' -Because $mode
        }
        (Get-PlanItem (New-TestPlan -TargetTenant $script:SourceTenant -Source $source -PlanArgs @{ Mode = 'Copy'; IncludeKey = @($vpp.Key) }).Plan 'AppStoreSynced' 'Contoso Viewer').action | Should -Be 'Blocked'
        $before = $script:IbrFakeStore.Writes.Count
        $run = Invoke-TestRun -Planned (New-TestPlan -TargetTenant $script:SourceTenant -Source $source -PlanArgs @{ Mode = 'AssignmentsOnly'; IncludeKey = @($vpp.Key) }) -Source $source
        @($script:IbrFakeStore.Writes | Select-Object -Skip $before | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) | Should -Be @("POST /deviceAppManagement/mobileApps/$vppId/assign")
        $body = @($script:IbrFakeStore.Writes)[-1].Body
        @($body.mobileAppAssignments).Count | Should -Be 1
        @($body.mobileAppAssignments)[0].settings.useDeviceLicensing | Should -BeTrue
        @($run.Report.items)[0].action | Should -Be 'Assign'

        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $empty = Get-PlanItem (New-TestPlan -TargetTenant $script:TargetTenant -Source $source -PlanArgs @{ Mode = 'MissingAndUpdate'; IncludeKey = @($vpp.Key) }).Plan 'AppStoreSynced' 'Contoso Viewer'
        $empty.action | Should -Be 'Blocked' -Because 'the app must come from the store sync of the target'
        ($empty.reasons -join ' ') | Should -BeLike '*cannot be created by the tool*'
    }

    It 'never sends the VPN profile id of app assignment settings unless the profile is mapped' {
        $assignment = [pscustomobject]@{ intent = 'required'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' }; settings = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.iosVppAppAssignmentSettings'; vpnConfigurationId = 'd9000001-0000-4000-8000-000000000001' } }
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $other = Get-TestMap -TargetTenant $script:TargetTenant
        $same = [pscustomobject]@{ SameTenant = $true; Entries = @{} }
        $result = & (Get-Module SmartM365.IntuneBackupRecovery.Restore) {
            param($Assignment, $Other, $Same)
            $limitations = [Collections.Generic.List[string]]::new()
            $crossTenant = @(Get-IbrMappedAssignment -Assignment @($Assignment) -Map $Other -Limitations $limitations)
            [pscustomobject]@{ Cross = $crossTenant; Limitations = @($limitations); Same = @(Get-IbrMappedAssignment -Assignment @($Assignment) -Map $Same -Limitations ([Collections.Generic.List[string]]::new())) }
        } $assignment $other $same
        $result.Cross.Count | Should -Be 0
        $result.Limitations | Should -Be @('Assignment 0 skipped: the VPN profile of its settings is not mapped.')
        $result.Same.Count | Should -Be 1
        $result.Same[0].settings.vpnConfigurationId | Should -Be 'd9000001-0000-4000-8000-000000000001'
    }
}

Describe 'Mapping to another tenant' {
    It 'chooses the group with the same properties among groups with the same name' {
        $groups = @($script:TargetGroups) + @(@{ id = 'b2000003-0000-4000-8000-000000000003'; displayName = 'Contoso-Paris-Admins'; mailNickname = 'other'; securityEnabled = $true; mailEnabled = $true; groupTypes = @('Unified') })
        Initialize-IbrFakeWritableGraph -Empty -Groups $groups
        $entry = Get-IbrMapEntry -Map (Get-TestMap -TargetTenant $script:TargetTenant) -Kind Group -Id 'a1000001-6b7c-4d8e-9fa0-1b2c3d4e5f01'
        $entry.status | Should -Be 'Mapped'
        $entry.method | Should -Be 'NameAndProperties'
        $entry.targetId | Should -Be 'b2000001-0000-4000-8000-000000000001'
        $entry.candidates | Should -Be 2
    }

    It 'maps a single group with the same name but other properties and says why' {
        $groups = @(@{ id = 'b2000001-0000-4000-8000-000000000001'; displayName = 'Contoso-Paris-Admins'; mailNickname = 'renamed'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() })
        Initialize-IbrFakeWritableGraph -Empty -Groups $groups
        $entry = Get-IbrMapEntry -Map (Get-TestMap -TargetTenant $script:TargetTenant) -Kind Group -Id 'a1000001-6b7c-4d8e-9fa0-1b2c3d4e5f01'
        $entry.method | Should -Be 'Name'
        $entry.reason | Should -BeLike '*mailNickname*'
    }

    It 'blocks an object whose assignment group is ambiguous, unless unresolved assignments are skipped' {
        $groups = @($script:TargetGroups) + @(@{ id = 'b2000004-0000-4000-8000-000000000004'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership') })
        Initialize-IbrFakeWritableGraph -Empty -Groups $groups
        $planned = New-TestPlan -TargetTenant $script:TargetTenant
        (Get-IbrMapEntry -Map $planned.Map -Kind Group -Id 'a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02').status | Should -Be 'Ambiguous'
        $oma = Get-PlanItem $planned.Plan 'DeviceConfiguration' 'Contoso OMA custom'
        $oma.action | Should -Be 'Blocked'
        $oma.reasons[0] | Should -BeLike "*Group 'Contoso-Devices-Pilot'*Ambiguous*"

        $planned = New-TestPlan -TargetTenant $script:TargetTenant -PlanArgs @{ SkipUnresolvedAssignments = $true }
        $oma = Get-PlanItem $planned.Plan 'DeviceConfiguration' 'Contoso OMA custom'
        $oma.action | Should -Be 'Create'
        $oma.droppedAssignments | Should -Be @(0)
        $run = Invoke-TestRun -Planned $planned
        $created = Get-RunItem $run 'DeviceConfiguration' 'Contoso OMA custom'
        $created.status | Should -Be 'Succeeded'
        @(Get-IbrFakeChild -CollectionPath '/deviceManagement/deviceConfigurations' -Id $created.targetId -Suffix 'assignments').Count | Should -Be 0
    }

    It 'uses a mapping file and checks its targets' {
        Initialize-IbrFakeWritableGraph -Empty -Groups @($script:TargetGroups[0])
        $map = Get-TestMap -TargetTenant $script:TargetTenant
        (Get-IbrMapEntry -Map $map -Kind Group -Id 'a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02').status | Should -Be 'Missing'
        $path = Join-Path $TestDrive 'mapping.json'
        Export-IbrReferenceMap -Map $map -Path $path -Confirm:$false
        $document = Read-IbrJsonFile -Path $path
        (@($document.entries | Where-Object { $_.kind -eq 'Group' -and $_.sourceId -eq 'a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02' })[0]).targetId = 'b2000001-0000-4000-8000-000000000001'
        (@($document.entries | Where-Object { $_.kind -eq 'Group' -and $_.sourceId -eq 'a1000003-6b7c-4d8e-9fa0-1b2c3d4e5f03' })[0]).targetId = 'b2000009-0000-4000-8000-000000000009'
        Save-IbrJsonFile -Path $path -InputObject $document -Confirm:$false
        $file = Import-IbrMappingFile -Path $path -SourceTenantId $script:SourceTenant -TargetTenantId $script:TargetTenant
        $map = Get-TestMap -TargetTenant $script:TargetTenant -MappingFile $file
        $manual = Get-IbrMapEntry -Map $map -Kind Group -Id 'a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02'
        $manual.status | Should -Be 'Mapped'
        $manual.method | Should -Be 'Manual'
        $invalid = Get-IbrMapEntry -Map $map -Kind Group -Id 'a1000003-6b7c-4d8e-9fa0-1b2c3d4e5f03'
        $invalid.status | Should -Be 'Missing'
        $invalid.reason | Should -BeLike '*mapping file does not exist in the target*'
    }

    It 'refuses a mapping file made for other tenants or another schema' {
        $path = Join-Path $TestDrive 'other-mapping.json'
        Save-IbrJsonFile -Path $path -InputObject ([pscustomobject]@{ mappingSchemaVersion = 1; sourceTenantId = $script:SourceTenant; targetTenantId = 'another'; entries = @() }) -Confirm:$false
        { Import-IbrMappingFile -Path $path -TargetTenantId $script:TargetTenant } | Should -Throw '*another target tenant*'
        Save-IbrJsonFile -Path $path -InputObject ([pscustomobject]@{ mappingSchemaVersion = 7; entries = @() }) -Confirm:$false
        { Import-IbrMappingFile -Path $path } | Should -Throw '*schema version 7*'
    }

    It 'blocks an object that matches several target objects, except for a copy' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups -Mutate {
            param($store)
            $store.Collections['beta /deviceManagement/roleScopeTags'] = [ordered]@{ '7' = [ordered]@{ id = '7'; displayName = 'Contoso-Paris' }; '8' = [ordered]@{ id = '8'; displayName = 'contoso-paris' } }
        }
        $plan = (New-TestPlan -TargetTenant $script:TargetTenant).Plan
        (Get-PlanItem $plan 'ScopeTag' 'Contoso-Paris').action | Should -Be 'Blocked'
        (Get-PlanItem $plan 'ScopeTag' 'Contoso-Paris').reasons[0] | Should -BeLike 'Several target objects match*'
        (Get-PlanItem $plan 'DeviceConfiguration' 'Contoso OMA custom').reasons[0] | Should -BeLike '*ScopeTag*cannot be resolved*'
        $copy = (New-TestPlan -TargetTenant $script:TargetTenant -PlanArgs @{ Mode = 'Copy' }).Plan
        (Get-PlanItem $copy 'ScopeTag' 'Contoso-Paris').action | Should -Be 'Create'
    }

    It 'builds case-insensitive match values with sorted arrays' {
        $one = [pscustomobject]@{ displayName = 'Contoso Edge'; platforms = @('windows10', 'macOS') }
        $two = [pscustomobject]@{ displayName = 'contoso edge '; platforms = @('MacOS', 'Windows10') }
        Get-IbrMatchValue -InputObject $one -MatchKey @('displayName', 'platforms') | Should -Be (Get-IbrMatchValue -InputObject $two -MatchKey @('displayName', 'platforms'))
        Get-IbrMatchValue -InputObject ([pscustomobject]@{ other = 1 }) -MatchKey @('displayName') | Should -BeNullOrEmpty
    }
}

Describe 'Resume' {
    It 'continues an interrupted run without repeating what was done' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $script:IbrFakeStore.ErrorPatterns['^POST beta /deviceManagement/deviceManagementScripts/[^/]+/assign$'] = 503
        $planned = New-TestPlan -TargetTenant $script:TargetTenant
        $first = Invoke-TestRun -Planned $planned
        $first.Status | Should -Be 'CompletedWithErrors'
        $failed = Get-RunItem $first 'PowerShellScript' 'Contoso set wallpaper'
        $failed.status | Should -Be 'Failed'
        $failed.operations | Should -Contain 'CREATE'
        $script:IbrFakeStore.ErrorPatterns.Clear()
        $postsBefore = @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Path -notlike '*/*/*/*' }).Count

        $second = Invoke-TestRun -Planned ([pscustomobject]@{ Map = (Get-TestMap -TargetTenant $script:TargetTenant); Plan = $planned.Plan }) -ResumeRunFolder $first.RunFolder
        $second.RunFolder | Should -Be $first.RunFolder
        $second.Report.resumed | Should -BeTrue
        $resumed = Get-RunItem $second 'PowerShellScript' 'Contoso set wallpaper'
        $resumed.status | Should -Be 'Succeeded'
        $resumed.operations | Should -Contain 'CREATE (done before resume)'
        $resumed.operations | Should -Contain 'ASSIGN'
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Path -notlike '*/*/*/*' }).Count | Should -Be $postsBefore -Because 'no object is created twice'
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceManagementScripts').Count | Should -Be 1
    }

    It 'adopts an object whose creation was started but not confirmed' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $planned = New-TestPlan -TargetTenant $script:TargetTenant -PlanArgs @{ IncludeType = @('PowerShellScript') }
        $first = Invoke-TestRun -Planned $planned
        $journalPath = Join-Path $first.RunFolder 'journal.jsonl'
        $lines = @([IO.File]::ReadAllLines($journalPath))
        [IO.File]::WriteAllLines($journalPath, [string[]]@($lines[0]))
        $second = Invoke-TestRun -Planned ([pscustomobject]@{ Map = (Get-TestMap -TargetTenant $script:TargetTenant); Plan = $planned.Plan }) -ResumeRunFolder $first.RunFolder
        (Get-RunItem $second 'PowerShellScript' 'Contoso set wallpaper').operations | Should -Contain 'CREATE (found on resume)'
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceManagementScripts').Count | Should -Be 1
    }

    It 'does not adopt a near twin for a creation that was not confirmed: a rollback would delete it' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $planned = New-TestPlan -TargetTenant $script:TargetTenant -PlanArgs @{ IncludeType = @('PowerShellScript') }
        $first = Invoke-TestRun -Planned $planned
        $journalPath = Join-Path $first.RunFolder 'journal.jsonl'
        $lines = @([IO.File]::ReadAllLines($journalPath))
        [IO.File]::WriteAllLines($journalPath, [string[]]@($lines[0]))
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceManagementScripts')[0].displayName = 'CONTOSO set wallpaper'
        $script:IbrFakeStore.Writes.Clear()
        $second = Invoke-TestRun -Planned ([pscustomobject]@{ Map = (Get-TestMap -TargetTenant $script:TargetTenant); Plan = $planned.Plan }) -ResumeRunFolder $first.RunFolder
        $item = Get-RunItem $second 'PowerShellScript' 'Contoso set wallpaper'
        $item.status | Should -Be 'Failed'
        $item.error | Should -BeLike '*outcome is unknown*'
        $item.operations | Should -Not -Contain 'CREATE (found on resume)'
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }

    It 'skips objects whose dependency failed' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $script:IbrFakeStore.ErrorPatterns['^POST beta /deviceAppManagement/mobileApps$'] = 400
        $run = Invoke-TestRun -Planned (New-TestPlan -TargetTenant $script:TargetTenant)
        (Get-RunItem $run 'AppWithoutContent' 'Contoso Company Portal').status | Should -Be 'Failed'
        $esp = Get-RunItem $run 'EnrollmentStatusPage' 'Contoso ESP'
        $esp.status | Should -Be 'Skipped'
        $esp.error | Should -BeLike 'A dependency was not restored*'
        $journal = @(Read-IbrRestoreJournal -RunFolder $run.RunFolder)
        @($journal | Where-Object { $_.status -eq 'Failed' -and $_.operation -eq 'CREATE' }).Count | Should -Be 1
    }
}

Describe 'Backup and run lists, selective rollback' {
    It 'lists the backups of a root with their manifest summary' {
        $list = @(Get-IbrBackupList -BackupRoot (Split-Path (Split-Path $script:BackupPath -Parent) -Parent))
        $list.Count | Should -BeGreaterOrEqual 1
        $entry = @($list | Where-Object { $_.Path -eq $script:BackupPath })[0]
        $entry.TenantId | Should -Be $script:SourceTenant
        $entry.Objects | Should -Be 42
        @(Get-IbrBackupList -BackupRoot (Join-Path $TestDrive 'nothing-here')).Count | Should -Be 0
    }

    It 'rolls back only the selected operations and lists what is left' {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $run = Invoke-TestRun -Planned (New-TestPlan -TargetTenant $script:TargetTenant -PlanArgs @{ IncludeType = @('PowerShellScript', 'AssignmentFilter') })
        $runs = @(Get-IbrRestoreRunList -RunRoot (Join-Path $TestDrive 'runs'))
        @($runs | Where-Object { $_.Folder -eq $run.RunFolder }).Count | Should -Be 1
        # The selection model (used by the GUI and the live tools) replaces Get-IbrRollbackCandidate.
        $model = @(Get-IbrRollbackSelectionModel -RunFolder $run.RunFolder)
        $candidates = @($model | Where-Object { $_.operation -eq 'CREATE' })
        @($model | Where-Object { $_.operation -ne 'CREATE' -and -not $_.coveredBySeq }).Count | Should -Be 0 -Because 'assignments of created objects are undone by the deletion'
        $script = @($candidates | Where-Object { $_.typeKey -eq 'PowerShellScript' })[0]
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -Seq @($script.seq) -Confirm:$false
        @($rollback.Items | Where-Object { $_.status -eq 'RolledBack' }).Count | Should -Be 1
        @($rollback.Items | Where-Object { $_.status -eq 'NotSelected' -and $_.operation -eq 'CREATE' }).Count | Should -Be 1
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceManagementScripts').Count | Should -Be 0
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/assignmentFilters').Count | Should -Be 1
        $left = @(Get-IbrRollbackSelectionModel -RunFolder $run.RunFolder | Where-Object { $_.operation -eq 'CREATE' -and -not $_.alreadyRolledBack })
        $left.Count | Should -Be 1
        $left[0].typeKey | Should -Be 'AssignmentFilter'
    }
}
# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCEtLZiNHuNPhNC
# PNKkJLPPP/5TUS9/FEa1EYFSTWvsY6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEID1jBimSMfTey955L5biC8xW3It4sl2mWikFHYEiXbv6MA0GCSqG
# SIb3DQEBAQUABIIBgKyipJVzCu1WdSqcAyrtrzZqb+tYc/uWrWOWSuXCG3dzs+Vp
# CTN+NOnWXS5ynO0WjQ4roILCXf0452ddF5PTCHVOZ6gMnP3CR9QoGWDl+gltlXox
# vy+BambDxwq/g2v7S+pNGs9WbEreBTOVM0pPGBa+qiVz4CuCqnJ1Yl4X6RFvApiW
# LWDyGX1H3hErBkqnYKgR5q7QbiW644QB/YtFZOZEopuKrF2wdJu9qzTlRrGzG3AX
# 71g4jzL0Dg9hT+Ixw0OD+6mEf2CjQXM1bQrrvu2aL9gBKxnOlr+bxXKsutiG9WMe
# AcbhzGHiQLzqzlguiE/x8lMQCQ4Mi1VFixYG0GUpxsCHwl7R3yxNNqR9GKU6flaY
# WryQmB9gwbty7pJGlO6ZeD0xxg1m4/6VknieoKxUfHI8eXM6ACOTxtQ5+2fPWgO/
# xEnhu7iLT3rR4eP1dxZ7tLb6DanN5GvwpIwKuHfalCZjre2i5CR0tCqjqkfchiXW
# x2Pnuakko0nDzeYE96GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTdaMC8GCSqGSIb3DQEJBDEiBCDEUskt+EcbSUOyIX/fRdp/FGRAZu9jjRShprlY
# Xk99TDANBgkqhkiG9w0BAQEFAASCAgC0+JGvf7+8lmUV0emQK6EIrtnQLNHSeR/V
# J3lcPZqngaGvqDD3L0FR+lI0DXOzrxGFCdwGiyIJbYHieRlSmZXQjcoYHkdBBRtb
# pz/0FcY3pMjUiVJJ53xEVR66OlfYbWe64p2a9R1rHINSZ2qc/SE8hoBxYds/XHPQ
# x/C3TQor4l/fHCy9uwz6bssEogRw6zVWkaY9h7i1ZqBvqWQqcFfIr9Qxt08g1W5o
# mHHRE45nm0xemQ5bUqa89gy2b0ZMfCa9enS3kl/2jgcq9IRrln8brUXZRT1Bc6D4
# q/4v+2MN/LB5aZ/jontfOhGRNOWQd4SSR7wJoyRxXLAm/zxErVVLT3Iot7k4D71g
# 3C0RhSRmRHxV0nMt53Sz5TRhHIxXx0upg2mRUCMd0S0Izbh5TmY+EykbqKE++wLJ
# rNk5Hpk1L7bcjGU4hkvOcUT/C70YBOG+BHwIcj8ZjxxTQXjYM04PemM6scy61Bej
# /FWfKp65UirN9PeUF+mFu1WhyiyKOPF/0KZ0FAsNcR5epgsotvo2QxnHm6rIdZCf
# dlVQV5ey6omR14hCKrdX+HLUpMxNeH/jJL25Jq/XecIyNaMT1XK5zGMRrg6njGjq
# 6xiKiUjhkh/IdTPtd9ElAlrBGg9AsYDwAj43xwrkP4OYHIWFoy27xh3NvCju3BqJ
# f8ZnIUtjTw==
# SIG # End signature block
