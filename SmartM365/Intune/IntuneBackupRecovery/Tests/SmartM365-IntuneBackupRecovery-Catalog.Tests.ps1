#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the catalog: validation rules, consistency with COVERAGE-MATRIX.md,
    partitions, exclusions and flags.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    $script:CatalogPath = Get-IbrTestCatalogPath
    $script:Catalog = Import-IbrCatalog -Path $script:CatalogPath -KnownAdapters (Get-IbrAdapterName)
    function Get-BrokenCatalog { Read-IbrJsonFile -Path $script:CatalogPath }
}

Describe 'Shipped catalog' {
    It 'is valid with the registered adapters' {
        @(Test-IbrCatalog -Catalog $script:Catalog -KnownAdapters (Get-IbrAdapterName)) | Should -BeNullOrEmpty
    }

    It 'has the 41 types of the coverage matrix' {
        @($script:Catalog.types).Count | Should -Be 41
        (@($script:Catalog.types | ForEach-Object matrixId | Sort-Object)) | Should -Be (1..41)
    }

    It 'declares ExportOnly for 3 types (6, 28, 32), Partial for 17 types and Full for 21 types only (1, 2, 5, 7, 8, 9, 10, 11, 12, 14, 15, 18, 19, 20, 21, 22, 25, 29, 31, 35, 37), each with its evidence' {
        $validated = @($script:Catalog.types)
        @($validated.key | Sort-Object) | Should -Be @('AdministrativeTemplate', 'AppCategory', 'AppProtectionPolicy', 'AppStoreSynced', 'AppWithContent', 'AppWithoutContent', 'AssignmentFilter', 'AutopilotDevicePreparationPolicy', 'AutopilotProfile', 'CompanyPortalBranding', 'CompliancePolicy', 'CustomAttributeScript', 'DeviceCategory', 'DeviceComplianceScript', 'DeviceConfiguration', 'DriverUpdateProfile', 'EndpointSecurityIntent', 'EndpointSecurityPolicy', 'EnrollmentRestriction', 'EnrollmentSetting', 'EnrollmentStatusPage', 'FeatureUpdateProfile', 'ImportedAdmxFile', 'ManagedAppConfiguration', 'ManagedDeviceAppConfiguration', 'NotificationMessageTemplate', 'PolicySet', 'PowerShellScript', 'QualityUpdatePolicy', 'QualityUpdateProfile', 'Remediation', 'ReusableSetting', 'RoleDefinition', 'ScopeTag', 'SettingsCatalogCompliancePolicy', 'SettingsCatalogPolicy', 'ShellScript', 'TenantSetting', 'TermsAndConditions', 'WindowsInformationProtection', 'WindowsUpdateRing')
        @($validated | Where-Object supportValidated -eq 'Full' | ForEach-Object key | Sort-Object) | Should -Be @('AdministrativeTemplate', 'AppCategory', 'AppProtectionPolicy', 'AssignmentFilter', 'AutopilotProfile', 'CompliancePolicy', 'CustomAttributeScript', 'DeviceCategory', 'DeviceComplianceScript', 'DriverUpdateProfile', 'FeatureUpdateProfile', 'ManagedAppConfiguration', 'NotificationMessageTemplate', 'PowerShellScript', 'QualityUpdatePolicy', 'QualityUpdateProfile', 'Remediation', 'ScopeTag', 'ShellScript', 'TermsAndConditions', 'WindowsUpdateRing')
        @($validated | Where-Object supportValidated -eq 'Partial').Count | Should -Be 17
        # Types 6 and 32 have no restore; type 28 has one that needs validation mode (support gate of the plan).
        $exportOnly = @($validated | Where-Object supportValidated -eq 'ExportOnly')
        @($exportOnly.key | Sort-Object) | Should -Be @('AppStoreSynced', 'ImportedAdmxFile', 'WindowsInformationProtection')
        foreach ($type in $exportOnly) { if ($type.key -eq 'AppStoreSynced') { $type.restore.allowedActions | Should -Be @('AssignOnly') } elseif ($type.key -in 'ImportedAdmxFile', 'WindowsInformationProtection') { $type.restore | Should -BeNullOrEmpty -Because $type.key } }
        foreach ($type in @($validated | Where-Object supportValidated -eq 'Full')) { [string]$type.validationEvidence | Should -Match 'F1:.*F2:.*F3:.*F4:.*F5:.*F6:' -Because "$($type.key): a Full level records each F criterion" }
        foreach ($type in $validated) { [string]$type.validationEvidence | Should -Match '^2026-12-\d\d, tool (0\.3\.0|0\.4\.0 with the engine prepared for 1\.0\.0|1\.0\.0|1\.1\.0),' -Because $type.key }
    }

    It 'matches the summary table of COVERAGE-MATRIX.md (type id, adapter, target level)' {
        $matrix = Get-Content -LiteralPath (Join-Path $script:AppRoot 'Docs\COVERAGE-MATRIX.md')
        $rows = @($matrix | Where-Object { $_ -match '^\| (\d+) \| [^|]+ \| [^|]+ \| [^|]+ \| ([^|]+) \| ([^|]+) \| (-|ExportOnly|Partial|Full) \| (Doc|Endpoint|Gap|Read) \|$' })
        $rows.Count | Should -Be 41
        foreach ($row in $rows) {
            $cells = @($row.Trim('|').Split('|') | ForEach-Object Trim)
            $type = $script:Catalog.types | Where-Object { $_.matrixId -eq [int]$cells[0] }
            $type | Should -Not -BeNullOrEmpty
            $cells[4] | Should -BeLike ($type.adapter + '*') -Because "matrix row $($cells[0]) adapter"
            $cells[5] | Should -BeLike ($type.supportTarget + '*') -Because "matrix row $($cells[0]) target level"
            $cells[6] | Should -Be $(if ($type.supportValidated -eq 'None') { '-' } else { $type.supportValidated }) -Because "matrix row $($cells[0]) validated level"
        }
    }

    It 'writes the accepted limitations of the preview in the catalog, the release notes and the coverage matrix' {
        $notes = Get-Content -LiteralPath (Join-Path $script:AppRoot 'Docs\RELEASE-NOTES-1.1.0.md') -Raw
        $coverage = Get-Content -LiteralPath (Join-Path $script:AppRoot 'Docs\COVERAGE-MATRIX.md') -Raw
        $limits = { param([string]$Key) @(($script:Catalog.types | Where-Object key -eq $Key).knownLimitations) -join ' ' }
        foreach ($key in @('SettingsCatalogPolicy', 'AdministrativeTemplate', 'EndpointSecurityPolicy')) { & $limits $key | Should -Match 'Restore risk: .*missing in the target' -Because $key }
        foreach ($key in @('SettingsCatalogPolicy', 'SettingsCatalogCompliancePolicy', 'EndpointSecurityPolicy')) { & $limits $key | Should -Match 'uses a reusable setting .*blocked before any write' -Because $key }
        & $limits 'AdministrativeTemplate' | Should -Match 'imported ADMX are not validated'
        # Custom profiles of visionOS and tvOS: Intune neither lists nor changes them.
        & $limits 'ReusableSetting' | Should -Match 'does not list the custom profiles.*never changed'
        foreach ($text in @($notes, $coverage)) { $text | Should -Match 'custom profiles of visionOS' }
        # Type 15 is Full on the condition that these limitations stay written.
        & $limits 'NotificationMessageTemplate' | Should -Match 'keep the description.*never deletes a translation'
        # Types 12 and 15 are Full on the condition that what was not tested stays written.
        & $limits 'CompliancePolicy' | Should -Match 'Android and macOS policies.*delivery of the notification e-mail'
        $coverage | Should -Match 'Android and macOS policies.*delivery of the notification e-mail'
        foreach ($text in @($notes, $coverage)) { foreach ($pattern in @('keep the description', 'never deletes a translation')) { $text | Should -Match $pattern } }
        & $limits 'EnrollmentStatusPage' | Should -Match 'Exclusion assignments are refused'
        & $limits 'AppWithoutContent' | Should -Match 'publishing state is not published'
        @($script:Catalog.generalLimitations) -join ' ' | Should -Match 'letter case.*ambiguous'
        # Type 20 is Full on the condition that this limitation stays written everywhere.
        @(($script:Catalog.types | Where-Object key -eq 'Remediation').knownLimitations) -join ' ' | Should -Match 'runRemediationScript.*ends Failed.*never ignored'
        foreach ($file in 'Docs\RELEASE-NOTES-1.1.0.md', 'Docs\COVERAGE-MATRIX.md') { Get-Content -LiteralPath (Join-Path $script:AppRoot $file) -Raw | Should -Match 'runRemediationScript' -Because $file }
        foreach ($text in @($notes, $coverage)) {
            foreach ($pattern in @('Restore risk', 'letter case', '[Rr]eference.* inside', '[Ii]mported ADMX', '[Nn]otification', '[Ee]xclusion', 'published')) { $text | Should -Match $pattern }
        }
        # Type 9 is Full and type 30 is Partial on the condition that these limitations stay written.
        & $limits 'QualityUpdateProfile' | Should -Match 'removed from the Microsoft catalog was blocked as expected.*a device that receives the expedited update'
        & $limits 'ManagedDeviceAppConfiguration' | Should -Match 'Android.*real device were not tested'
        # Type 23 is Partial and type 8 is Full on the condition that these limitations stay written.
        & $limits 'AutopilotDevicePreparationPolicy' | Should -Match 'not in the backup and is not restored.*a device that receives the policy'
        & $limits 'FeatureUpdateProfile' | Should -Match 'blocks a version that is no longer offered.*create that profile by hand'
        # Type 22 is Full on the condition that these limitations stay written everywhere.
        & $limits 'AutopilotProfile' | Should -Match 'preprovisioningAllowed.*runs made before this version: remove their assignments by hand'
        foreach ($text in @((& $limits 'AutopilotProfile'), $notes, $coverage)) {
            foreach ($pattern in @('hyphen', 'preprovisioningAllowed', 'a device that receives the profile, several profiles in one run, resume after an interruption .tested offline')) { $text | Should -Match $pattern }
        }
        # Type 27 is Partial, on the condition that these limitations stay written everywhere.
        foreach ($text in @((& $limits 'AppWithContent'), $notes, $coverage)) {
            foreach ($pattern in @('Without a saved package, the app is never created|without a saved package, the app is never created', 'content is never changed', 'catalog check refuses any other operation', 'app must be published', 'restart settings', 'file name and exact size only', 'restart settings on an app that allows them, install and deadline times, the uninstall intent, an exclude filter, genuine files of publishers .*installation of the app on a device')) { $text | Should -Match $pattern }
        }
        Get-Content -LiteralPath (Join-Path $script:AppRoot 'README.md') -Raw | Should -Match 'Without a saved package, the app is never created'
        & $limits 'AutopilotProfile' | Should -Match 'managementServiceAppId in an update'
        & $limits 'AutopilotProfile' | Should -Match 'hyphen'
        & $limits 'NotificationMessageTemplate' | Should -Match 'defaultLocale'
        foreach ($text in @($notes, $coverage)) { foreach ($pattern in @('removed from the Microsoft catalog', 'Android(,| and) the effect on a real device', 'creation')) { $text | Should -Match $pattern } }
        $refused = [regex]::Match($notes, '\*\*Not validated, not operational\*\*[^\r\n]+').Value
        foreach ($type in @($script:Catalog.types | Where-Object supportValidated -in 'Full', 'Partial')) { $refused | Should -Not -Match ('\({0}[,)]' -f $type.matrixId) -Because "$($type.key) has a validated level" }
        $refused | Should -Match '\(28\).*refused outside validation mode'
        foreach ($type in @($script:Catalog.types | Where-Object supportValidated -eq 'None')) { $notes.Substring($notes.IndexOf('**Not validated, not operational**'), 900) | Should -Match ('\({0}[,)]' -f $type.matrixId) -Because $type.key }
    }

    It 'keeps store-synced apps export only and apps with content Partial' {
        $content = $script:Catalog.types | Where-Object key -eq 'AppWithContent'
        $content.supportTarget | Should -Be 'Partial'
        $content.supportValidated | Should -Be 'Partial'
        ($script:Catalog.types | Where-Object key -eq 'AppStoreSynced').supportTarget | Should -Be 'ExportOnly'
    }

    It 'restores only the assignments of apps with content and store-synced apps (AssignmentsOnly)' {
        foreach ($key in @('AppWithContent', 'AppStoreSynced')) {
            $restore = ($script:Catalog.types | Where-Object key -eq $key).restore
            @($restore.allowedActions) | Should -Be @('AssignOnly') -Because $key
            $restore.update | Should -Be 'None' -Because $key
            $restore.assign.bodyProperty | Should -Be 'mobileAppAssignments' -Because $key
        }
        (($script:Catalog.types | Where-Object key -eq 'AppStoreSynced').knownLimitations -join ' ') | Should -BeLike 'Assignments only:*never by the tool*'
    }

    It 'requests read permissions plus Group.Read.All' {
        $permissions = Get-IbrRequiredReadPermission -Types @($script:Catalog.types)
        $permissions | Should -Contain 'Group.Read.All'
        $permissions | Should -Contain 'DeviceManagementConfiguration.Read.All'
        @($permissions | Where-Object { $_ -like '*ReadWrite*' }) | Should -BeNullOrEmpty
    }
}

Describe 'Catalog validation rules' {
    It 'rejects <Case>' -ForEach @(
        @{ Case = 'a duplicate key'; Change = { param($c) $c.types[1].key = $c.types[0].key }; Expected = '*duplicate key*' }
        @{ Case = 'an optional match key that is not a match key'; Change = { param($c) ($c.types | Where-Object key -EQ 'EnrollmentRestriction').matchKeyOptional = @('version') }; Expected = "*matchKeyOptional 'version' must be a match key*" }
        @{ Case = 'a type whose name is an optional match key'; Change = { param($c) ($c.types | Where-Object key -EQ 'EnrollmentRestriction').matchKeyOptional = @('displayName') }; Expected = '*other than displayName*' }
        @{ Case = 'an unknown adapter'; Change = { param($c) $c.types[0].adapter = 'Nope' }; Expected = '*unknown adapter*' }
        @{ Case = 'a validated level without evidence'; Change = { param($c) ($c.types | Where-Object key -eq 'EndpointSecurityIntent').validationEvidence = '' }; Expected = '*requires validationEvidence*' }
        @{ Case = 'a validated level above the target'; Change = { param($c) $t = $c.types | Where-Object key -eq 'DeviceConfiguration'; $t.supportValidated = 'Full'; $t | Add-Member validationEvidence 'test' -Force }; Expected = '*above supportTarget*' }
        @{ Case = 'an unknown reference kind'; Change = { param($c) $c.types[1].references[0].kind = 'Unknown' }; Expected = '*reference kind*' }
        @{ Case = 'a shared endpoint without partition'; Change = { param($c) ($c.types | Where-Object key -eq 'WindowsUpdateRing').PSObject.Properties.Remove('partition') }; Expected = '*needs a partition*' }
        @{ Case = 'an overlapping partition value'; Change = { param($c) ($c.types | Where-Object key -eq 'AppStoreSynced').partition.include += '#microsoft.graph.winGetApp' }; Expected = '*included by*' }
        @{ Case = 'an endpoint with a query'; Change = { param($c) $c.types[0].endpoints[0].path = '/deviceManagement/roleScopeTags?$top=1' }; Expected = '*contain no query*' }
        @{ Case = 'an invalid catalog version'; Change = { param($c) $c.catalogVersion = '1' }; Expected = '*catalogVersion*' }
        @{ Case = 'evidence without date and tool version'; Change = { param($c) $c.types[0] | Add-Member validationEvidence 'tested' -Force }; Expected = '*start with the test date*' }
        @{ Case = 'evidence that names a tenant id'; Change = { param($c) $c.types[0] | Add-Member validationEvidence '2026-12-19, tool 0.3.0, tenant 3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64' -Force }; Expected = '*names a tenant, an object id or a path*' }
        @{ Case = 'evidence that names a tenant domain'; Change = { param($c) $c.types[0] | Add-Member validationEvidence '2026-12-19, tool 0.3.0, contoso.onmicrosoft.com' -Force }; Expected = '*names a tenant, an object id or a path*' }
        @{ Case = 'evidence with a local path'; Change = { param($c) $c.types[0] | Add-Member validationEvidence '2026-12-19, tool 0.3.0, see C:\Evidence' -Force }; Expected = '*names a tenant, an object id or a path*' }
    ) {
        $catalog = Get-BrokenCatalog
        & $Change $catalog
        $errors = @(Test-IbrCatalog -Catalog $catalog -KnownAdapters (Get-IbrAdapterName))
        ($errors -join "`n") | Should -BeLike $Expected
    }
}

Describe 'Apps with content: the catalog restores their assignments only, whatever the level' {
    BeforeAll {
        $script:ContentRule = '*the catalog may restore only the assignments of an app with content*'
        function Get-ContentCatalog([string]$Target = 'Partial', [string]$Validated = 'Partial') {
            $catalog = Get-BrokenCatalog
            $type = $catalog.types | Where-Object key -eq 'AppWithContent'
            $type.supportTarget = $Target
            $type.supportValidated = $Validated
            return $catalog
        }
        function Get-ContentError($Catalog) { @(Test-IbrCatalog -Catalog $Catalog -KnownAdapters (Get-IbrAdapterName)) }
    }

    Context 'target <Target>, validated <Validated>' -ForEach @(
        @{ Target = 'Full'; Validated = 'Full' }
        @{ Target = 'Full'; Validated = 'None' }
        @{ Target = 'Partial'; Validated = 'Partial' }
        @{ Target = 'Partial'; Validated = 'ExportOnly' }
        @{ Target = 'Partial'; Validated = 'None' }
        @{ Target = 'ExportOnly'; Validated = 'ExportOnly' }
        @{ Target = 'ExportOnly'; Validated = 'None' }
    ) {
        It 'accepts the assignments alone' {
            Get-ContentError (Get-ContentCatalog $Target $Validated) | Should -BeNullOrEmpty
        }

        It 'accepts a type that restores nothing only as an export' {
            $catalog = Get-ContentCatalog $Target $Validated
            ($catalog.types | Where-Object key -eq 'AppWithContent').restore = $null
            $found = Get-ContentError $catalog
            $found -join ' ' | Should -Not -BeLike $script:ContentRule
            if ($Target -eq 'ExportOnly') { $found | Should -BeNullOrEmpty } else { $found -join ' ' | Should -BeLike '*restore block is required*' }
        }

        It 'rejects <Name>' -ForEach @(
            @{ Name = 'the creation'; Change = { param($r) $r.allowedActions = @('Create', 'AssignOnly') } }
            @{ Name = 'the update'; Change = { param($r) $r.allowedActions = @('Update', 'AssignOnly') } }
            @{ Name = 'a deletion'; Change = { param($r) $r.allowedActions = @('Delete', 'AssignOnly') } }
            @{ Name = 'an empty list of actions (every action by default)'; Change = { param($r) $r.allowedActions = @() } }
            @{ Name = 'no list of actions (every action by default)'; Change = { param($r) $r.PSObject.Properties.Remove('allowedActions') } }
            @{ Name = 'an update method'; Change = { param($r) $r.update = 'PATCH' } }
            @{ Name = 'an update by the adapter'; Change = { param($r) $r.update = 'Adapter' } }
            @{ Name = 'a creation path'; Change = { param($r) $r | Add-Member createPath '/deviceAppManagement/mobileApps' } }
            @{ Name = 'children written after a creation'; Change = { param($r) $r | Add-Member childrenAfterCreate @([pscustomobject]@{ name = 'relationships'; matchKey = @('targetId') }) } }
            @{ Name = 'relationships written later'; Change = { param($r) $r | Add-Member deferredReferencePaths @('relationships') } }
            @{ Name = 'a removal before a deletion'; Change = { param($r) $r | Add-Member unassignBeforeDelete ([pscustomobject]@{ reason = 'test' }) } }
            @{ Name = 'another path than the assign action'; Change = { param($r) $r.assign = [pscustomobject]@{ method = 'PerAssignment'; path = 'categories' } } }
            @{ Name = 'another property than the assignments'; Change = { param($r) $r.assign.bodyProperty = 'mobileApp' } }
            @{ Name = 'no assignment write'; Change = { param($r) $r.PSObject.Properties.Remove('assign') } }
        ) {
            $catalog = Get-ContentCatalog $Target $Validated
            & $Change ($catalog.types | Where-Object key -eq 'AppWithContent').restore
            (Get-ContentError $catalog) -join "`n" | Should -BeLike "*Type AppWithContent: $($script:ContentRule.Trim('*'))*"
        }
    }

    It 'follows the apps, not the name of the type: <Name>' -ForEach @(
        @{ Name = 'the type renamed'; Change = { param($c) $t = $c.types | Where-Object key -eq 'AppWithContent'; $t.key = 'AppRenamed'; $t.restore.allowedActions = @('Create', 'AssignOnly') }; Key = 'AppRenamed' }
        @{ Name = 'a Win32 app moved to the apps without content'; Change = { param($c) $w = $c.types | Where-Object key -eq 'AppWithContent'; $w.partition.include = @($w.partition.include | Where-Object { $_ -ne '#microsoft.graph.win32LobApp' }); ($c.types | Where-Object key -eq 'AppWithoutContent').partition.include += '#microsoft.graph.win32LobApp' }; Key = 'AppWithoutContent' }
        @{ Name = 'a wildcard that takes them'; Change = { param($c) ($c.types | Where-Object key -eq 'AppWithoutContent').partition.include += '#microsoft.graph.win32*' }; Key = 'AppWithoutContent' }
        @{ Name = 'apps selected by another property'; Change = { param($c) ($c.types | Where-Object key -eq 'AppWithoutContent').partition.path = 'publisher' }; Key = 'AppWithoutContent' }
    ) {
        $catalog = Get-BrokenCatalog
        & $Change $catalog
        (Get-ContentError $catalog) -join "`n" | Should -BeLike "*Type ${Key}: $($script:ContentRule.Trim('*'))*"
    }

    It 'knows every app type with content of the catalog' {
        $include = @(($script:Catalog.types | Where-Object key -eq 'AppWithContent').partition.include)
        @(Get-IbrContentAppType | Sort-Object) | Should -Be @($include | Sort-Object)
    }

    It 'concerns no other type of the shipped catalog' {
        @($script:Catalog.types | Where-Object { Test-IbrAppContentNotBackedUp -Type $_ } | ForEach-Object key) | Should -Be @('AppWithContent')
        foreach ($type in @($script:Catalog.types | Where-Object { $_.key -ne 'AppWithContent' })) {
            $copy = Copy-IbrJsonValue $type
            if ($null -ne $copy.restore) { $copy.restore | Add-Member allowedActions @('Create', 'Update', 'AssignOnly') -Force }
            (Test-IbrRestoreSpec -Type $copy) -join ' ' | Should -Not -BeLike $script:ContentRule -Because $type.key
        }
    }

    It 'stops the load of the catalog, so every operation' {
        $catalog = Get-ContentCatalog
        ($catalog.types | Where-Object key -eq 'AppWithContent').restore.allowedActions = @('Create', 'AssignOnly')
        $path = Join-Path $TestDrive 'content-create.json'
        Set-Content -LiteralPath $path -Value (ConvertTo-Json -InputObject $catalog -Depth 50) -Encoding utf8NoBOM
        { Import-IbrCatalog -Path $path -KnownAdapters (Get-IbrAdapterName) } | Should -Throw $script:ContentRule
    }
}

Describe 'Settings Catalog evidence' {
    BeforeAll {
        # Written here on purpose: a change of this evidence in the catalog must be a decision, not a side effect.
        $script:Evidence = '2026-12-19, tool 0.3.0, test tenant (delegated, Test profile), synthetic backups. P1-P7 met: create, update and ROLLBACK_UPDATE, AssignmentsOnly Merge NoChange and Replace with ROLLBACK_ASSIGN, ROLLBACK_CREATE, read-only check; validation Verified, idempotence NoChange after each write, prerequisites unchanged, no secret in evidence. F1, F2, F4 partly met, F5 not tested.'
    }

    It 'is the evidence held by the catalog for the Partial level' {
        $script:Evidence | Should -BeLike '2026-12-19, tool 0.3.0,*'
        $type = @($script:Catalog.types | Where-Object key -eq 'SettingsCatalogPolicy')[0]
        $type.supportValidated | Should -Be 'Partial'
        $type.validationEvidence | Should -Be $script:Evidence
        @($script:Catalog.types | Where-Object { $_.PSObject.Properties['validationEvidence'] } | ForEach-Object key | Sort-Object) | Should -Be @('AdministrativeTemplate', 'AppCategory', 'AppProtectionPolicy', 'AppStoreSynced', 'AppWithContent', 'AppWithoutContent', 'AssignmentFilter', 'AutopilotDevicePreparationPolicy', 'AutopilotProfile', 'CompanyPortalBranding', 'CompliancePolicy', 'CustomAttributeScript', 'DeviceCategory', 'DeviceComplianceScript', 'DeviceConfiguration', 'DriverUpdateProfile', 'EndpointSecurityIntent', 'EndpointSecurityPolicy', 'EnrollmentRestriction', 'EnrollmentSetting', 'EnrollmentStatusPage', 'FeatureUpdateProfile', 'ImportedAdmxFile', 'ManagedAppConfiguration', 'ManagedDeviceAppConfiguration', 'NotificationMessageTemplate', 'PolicySet', 'PowerShellScript', 'QualityUpdatePolicy', 'QualityUpdateProfile', 'Remediation', 'ReusableSetting', 'RoleDefinition', 'ScopeTag', 'SettingsCatalogCompliancePolicy', 'SettingsCatalogPolicy', 'ShellScript', 'TenantSetting', 'TermsAndConditions', 'WindowsInformationProtection', 'WindowsUpdateRing')
    }

    It 'passes the catalog rules with supportValidated None and with Partial' {
        foreach ($level in @('None', 'Partial')) {
            $catalog = Get-BrokenCatalog
            $type = @($catalog.types | Where-Object key -eq 'SettingsCatalogPolicy')[0]
            $type | Add-Member validationEvidence $script:Evidence -Force
            $type.supportValidated = $level
            @(Test-IbrCatalog -Catalog $catalog -KnownAdapters (Get-IbrAdapterName)) | Should -BeNullOrEmpty -Because $level
        }
    }
}

Describe 'Catalog rules on objects' {
    BeforeAll {
        function Get-Type([string]$Key) { $script:Catalog.types | Where-Object key -eq $Key }
    }

    It 'assigns each Settings Catalog family to exactly one type' -ForEach @(
        @{ Family = 'none'; Expected = 'SettingsCatalogPolicy' }
        @{ Family = 'endpointSecurityFirewall'; Expected = 'EndpointSecurityPolicy' }
        @{ Family = 'baseline'; Expected = 'EndpointSecurityPolicy' }
        @{ Family = 'enrollmentConfiguration'; Expected = 'AutopilotDevicePreparationPolicy' }
        @{ Family = 'deviceConfigurationScripts'; Expected = 'SettingsCatalogPolicy' }
    ) {
        $item = ConvertFrom-IbrJson ('{"id":"x","templateReference":{"templateFamily":"' + $Family + '"}}')
        $claims = @($script:Catalog.types | Where-Object { $_.endpoints.path -contains '/deviceManagement/configurationPolicies' -and (Test-IbrPartitionMatch -Type $_ -Item $item) })
        ($claims | ForEach-Object key) | Should -Be @($Expected)
    }

    It 'separates update rings from other device configurations' {
        $ring = ConvertFrom-IbrJson '{"id":"x","@odata.type":"#microsoft.graph.windowsUpdateForBusinessConfiguration"}'
        Test-IbrPartitionMatch -Type (Get-Type 'WindowsUpdateRing') -Item $ring | Should -BeTrue
        Test-IbrPartitionMatch -Type (Get-Type 'DeviceConfiguration') -Item $ring | Should -BeFalse
    }

    It 'excludes Microsoft built-in managed apps with a reason' {
        $app = ConvertFrom-IbrJson '{"id":"x","@odata.type":"#microsoft.graph.managedIOSStoreApp","appAvailability":"global"}'
        Get-IbrExclusionReason -Type (Get-Type 'AppWithoutContent') -Item $app | Should -Be 'Microsoft built-in managed app'
    }

    It 'flags built-in and default objects' {
        Get-IbrItemFlag -Type (Get-Type 'ScopeTag') -Item (ConvertFrom-IbrJson '{"id":"0","isBuiltIn":true}') | Should -Be @('BuiltIn')
        Get-IbrItemFlag -Type (Get-Type 'EnrollmentStatusPage') -Item (ConvertFrom-IbrJson '{"id":"x","priority":0}') | Should -Be @('Default')
        @(Get-IbrItemFlag -Type (Get-Type 'EnrollmentStatusPage') -Item (ConvertFrom-IbrJson '{"id":"x","priority":1}')) | Should -BeNullOrEmpty
    }

    It 'selects types by key and domain and rejects unknown names' {
        @(Select-IbrCatalogType -Catalog $script:Catalog -Domain 'Scripts').Count | Should -Be 4
        @(Select-IbrCatalogType -Catalog $script:Catalog -Key 'ScopeTag' -Domain 'Scripts').Count | Should -Be 5
        { Select-IbrCatalogType -Catalog $script:Catalog -Key 'Nope' } | Should -Throw '*Unknown type*'
        { Select-IbrCatalogType -Catalog $script:Catalog -Domain 'Nope' } | Should -Throw '*Unknown domain*'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAQL9Y8Rq8hKnlQ
# BR13J+QBorYy7mDbNxqGKXqlyMeYlaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIBcdxzOAFbt13o+gePYvIawOeO/eKx6T5LfvPLU/On4FMA0GCSqG
# SIb3DQEBAQUABIIBgK/fDM3bMMqSe+9SzcPW+7nOQy6XOe+4tfndRZCjK4KI+Q4C
# rG1Zk+RbFVoJtwq97lMz7e6RocU7S4LAfRdMCIVrP6vz9YzXvpvtYoMbF1w8Ffr6
# kIX5Omr9W563YHzdbA+42I5TIkqBS7IJy2kHTSetNsU+kKfjw6zt+/AvsgN+W7Wg
# AJkfYHoi4LHiN23Y3wVnug7KXyL0l69D8vhZ6ZQHEjbu0kzeCkDeRBW4U4GaiIQX
# czBGUh9qWnLuF6YbTZXy1v3pEFVGAxqEN7p0RdhripBTIeBzjsiq/qXoQNYaDfqR
# Ld6BWlcmWTXl7WOdElRyzawuq252SWcojW2aUIq9pGVEAsmL7iMq7Su2jssItzqO
# Zn0HgfKjfmMvtyjbsjBSLUCMM88oiJgNH0j7Mv4oW1h7QGEFECXY+N7/9lB4O+lG
# 4VUPOEuj+rA89aeGRUNl04Kv0higsQTl4/mCtJQwOgVDJaqopRKn0fkOpceiQo9q
# byRfM9loN2rJUH/eCKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MjNaMC8GCSqGSIb3DQEJBDEiBCB61qGSM1nwsCYQZ4NbGQL0eIKBf9Xjitb3pH6Y
# VCSpSDANBgkqhkiG9w0BAQEFAASCAgAFRpRZ1JblFXcuyuVv04wQ5BALfC6vne4N
# SP0w9EgTkFGuNj4PfBSOUGmnfPKhzZ8qWVIXi3MPXlzpDDTPlj2caA1HR8yFQ/Zh
# piBpx6h9Vg98SzKQNq6ZGlxaZzr/9x5lIvY9AwYnYOZItWlONchXeilglRJKnzkf
# 5t7z+3hpTn/vhKddDbWqNs2H6ppFPNGb/+2hV1zFSUcmzKsw1VSXIX4vJ0BXrT7F
# 5B5eiZDpK4l/OszMuqLkwhhO4E9VMAWgwxhKoBa+ErzsRmiHAg4PS130mXrc5IGq
# 4SyT2nyx5rCVLSD7hSW0oOOShrckcT5oSQB8Db+nVXZkrI4bJsMbd4S3jBwPv96o
# DKNo/QIDes8xbxePQmKDKyG9v14nZKRxm7VCg1SgpiEW8YRX+o7gShzyvrRHtucn
# f7YZitN1CxQv1U2OYU4jo4xHDo4GwA0OvtgGxMVajc9d9Pm0afKa2V8VPoim2rsK
# wt+bQxTENkvssIRooX/57c+BFVWLab6mnj+qNOTgWe/zRv93xE479kMS+VieJKIp
# wNzRuzlAPIRCFwwdBlFtlrwv4YK+T/D2Tf0UH/TLnW2GI3vb0pb44lDR9nA6jUkA
# eYpgVqx7BWTMiGZ2zEU33Stqw+HlfKexd1hLvDGx97e62q5o+FvW+IMe0DG6Tqk0
# w9T+eoSlUA==
# SIG # End signature block
