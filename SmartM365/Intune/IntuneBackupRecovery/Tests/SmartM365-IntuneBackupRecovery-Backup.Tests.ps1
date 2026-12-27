#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline end-to-end tests of the backup engine and the adapters against the anonymized
    fake tenant (Tests\Fixtures\FakeTenant.json). No network request is sent.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 2 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:Stamp = [datetime]::new(2026, 12, 18, 10, 0, 0, [DateTimeKind]::Utc)

    function Invoke-TestBackup {
        param([string[]]$Key = @(), [string]$Root = (Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))))
        $types = @(Select-IbrCatalogType -Catalog $script:Catalog -Key $Key)
        return Invoke-IbrBackup -Catalog $script:Catalog -Types $types -BackupRoot $Root -TenantId $script:TenantId -TenantDisplayName 'Contoso test' -Identity 'admin@contoso.example' -Timestamp $script:Stamp
    }
    function Get-Envelope([string]$BackupPath, [string]$TypeKey, [string]$NameLike) {
        $file = Get-ChildItem -LiteralPath (Join-Path $BackupPath $TypeKey) -Filter '*.json' | Where-Object { $_.Name -notlike '*.assignments.json' -and $_.Name -like $NameLike } | Select-Object -First 1
        if (-not $file) { throw "No envelope $NameLike in $TypeKey" }
        return Read-IbrJsonFile -Path $file.FullName
    }
    function Get-TypeResult($Manifest, [string]$Key) { $Manifest.types | Where-Object key -eq $Key }

    Initialize-IbrFakeGraph
    $script:Full = Invoke-TestBackup
    $script:Manifest = $script:Full.Manifest
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Full backup of the fake tenant' {
    It 'renames the work folder and leaves no .partial folder' {
        $script:Full.Path | Should -Match '20261218-100000$'
        Test-Path -LiteralPath $script:Full.Path | Should -BeTrue
        @(Get-ChildItem -LiteralPath (Split-Path $script:Full.Path -Parent) -Directory -Filter '*.partial') | Should -BeNullOrEmpty
    }

    It 'is Incomplete because one endpoint returns 403, and records the failed type' {
        $script:Full.Status | Should -Be 'Incomplete'
        $failed = Get-TypeResult $script:Manifest 'QualityUpdatePolicy'
        $failed.status | Should -Be 'Failed'
        ($failed.errors -join ' ') | Should -BeLike '*HTTP 403*'
    }

    It 'still exports every other type' {
        @($script:Manifest.types | Where-Object { $_.status -ne 'Exported' } | ForEach-Object key) | Should -Be @('QualityUpdatePolicy')
    }

    It 'writes the manifest metadata' {
        $script:Manifest.backupSchemaVersion | Should -Be 3
        $script:Manifest.intuneServiceReleaseStatus | Should -Be 'Unknown'
        $script:Manifest.catalogVersion | Should -Be '0.2.0'
        $script:Manifest.tenantId | Should -Be $script:TenantId
        $script:Manifest.secretsIncluded | Should -BeFalse
        $script:Manifest.createdUtc | Should -Be '2026-12-18T10:00:00Z'
        @($script:Manifest.types).Count | Should -Be 41
    }

    It 'exports the expected number of objects per type' -ForEach @(
        @{ Key = 'ScopeTag'; Count = 2 }
        @{ Key = 'AssignmentFilter'; Count = 1 }
        @{ Key = 'DeviceConfiguration'; Count = 3 }
        @{ Key = 'WindowsUpdateRing'; Count = 1 }
        @{ Key = 'SettingsCatalogPolicy'; Count = 1 }
        @{ Key = 'EndpointSecurityPolicy'; Count = 1 }
        @{ Key = 'AutopilotDevicePreparationPolicy'; Count = 1 }
        @{ Key = 'AdministrativeTemplate'; Count = 1 }
        @{ Key = 'ImportedAdmxFile'; Count = 1 }
        @{ Key = 'CompliancePolicy'; Count = 1 }
        @{ Key = 'DeviceComplianceScript'; Count = 1 }
        @{ Key = 'NotificationMessageTemplate'; Count = 1 }
        @{ Key = 'EndpointSecurityIntent'; Count = 1 }
        @{ Key = 'PowerShellScript'; Count = 1 }
        @{ Key = 'Remediation'; Count = 2 }
        @{ Key = 'AutopilotProfile'; Count = 1 }
        @{ Key = 'EnrollmentStatusPage'; Count = 2 }
        @{ Key = 'AppCategory'; Count = 1 }
        @{ Key = 'AppWithoutContent'; Count = 1 }
        @{ Key = 'AppWithContent'; Count = 1 }
        @{ Key = 'AppStoreSynced'; Count = 1 }
        @{ Key = 'AppProtectionPolicy'; Count = 1 }
        @{ Key = 'ManagedDeviceAppConfiguration'; Count = 1 }
        @{ Key = 'QualityUpdateProfile'; Count = 0 }
        @{ Key = 'RoleDefinition'; Count = 2 }
        @{ Key = 'CompanyPortalBranding'; Count = 2 }
        @{ Key = 'TermsAndConditions'; Count = 1 }
        @{ Key = 'PolicySet'; Count = 1 }
        @{ Key = 'DeviceCategory'; Count = 1 }
        @{ Key = 'EnrollmentRestriction'; Count = 2 }
        @{ Key = 'EnrollmentSetting'; Count = 1 }
        @{ Key = 'TenantSetting'; Count = 2 }
        @{ Key = 'ReusableSetting'; Count = 1 }
    ) {
        (Get-TypeResult $script:Manifest $Key).count | Should -Be $Count
    }

    It 'counts excluded objects with their reason instead of exporting them' {
        $apps = Get-TypeResult $script:Manifest 'AppWithoutContent'
        $apps.excluded | Should -Be 1
        $apps.excludedItems[0].reason | Should -Be 'Microsoft built-in managed app'
    }

    It 'exports unclaimed objects under _Unclassified instead of dropping them' {
        @($script:Manifest.unclassified).Count | Should -Be 1
        ($script:Manifest.unclassified | ForEach-Object odataType | Sort-Object) | Should -Be @('#microsoft.graph.contosoFutureApp')
        @(Get-ChildItem -LiteralPath (Join-Path $script:Full.Path '_Unclassified') -Recurse -Filter '*.json').Count | Should -Be 1
    }

    It 'passes the integrity check' {
        $check = Test-IbrBackupIntegrity -Path $script:Full.Path
        $check.Valid | Should -BeTrue
        $check.Errors | Should -BeNullOrEmpty
    }

    It 'announces every step once, in order, with the objects saved so far' {
        $script:Seen = [Collections.Generic.List[object]]::new()
        $types = @(Select-IbrCatalogType -Catalog $script:Catalog)
        $result = Invoke-IbrBackup -Catalog $script:Catalog -Types $types -BackupRoot (Join-Path $TestDrive 'steps') -TenantId $script:TenantId -Timestamp $script:Stamp -Progress {
            param($Steps, $Index, $Detail, $Objects)
            $script:Seen.Add([pscustomobject]@{ Steps = @($Steps); Index = $Index; Detail = $Detail; Objects = $Objects })
        }
        $names = $script:Seen[0].Steps
        # The quality update policies cannot be read in this tenant: their step is announced too.
        @($script:Seen | ForEach-Object Index | Select-Object -Unique) | Should -Be @(0..($names.Count - 1))
        @($names | Select-Object -Unique).Count | Should -Be $names.Count
        $names[-3..-1] | Should -Be @('Objects read by their id', 'Names of the groups and linked objects', 'Writing the backup')
        @($script:Seen | Where-Object Detail -Match '^object 1 of \d+$').Count | Should -BeGreaterThan 5
        $script:Seen[-1].Objects | Should -Be (@($result.Manifest.types) | Measure-Object -Property count -Sum).Sum
        $result.Status | Should -Be $script:Full.Status
    }

    It 'saves the objects without changing timestamps' {
        $envelope = Get-Envelope $script:Full.Path 'AssignmentFilter' '*'
        $envelope.object.lastModifiedDateTime | Should -Be '2026-11-02T08:15:30.1234567Z'
        $envelope.ibr.sourceId | Should -Be 'f1000001-2b3c-4d5e-8f90-0a1b2c3d4e01'
    }
}

Describe 'Adapters on the fake tenant' {
    It 'DeviceConfiguration reports the encrypted OMA-URI value as a secret not exported' {
        $envelope = Get-Envelope $script:Full.Path 'DeviceConfiguration' 'Contoso_OMA*'
        $envelope.ibr.secretsNotExported | Should -Be @('omaSettings[1].value (encrypted)')
    }

    It 'DeviceConfiguration reads the certificate navigation reference and warns on an unreadable one' {
        $envelope = Get-Envelope $script:Full.Path 'DeviceConfiguration' 'Contoso_Wi-Fi*'
        ($envelope.ibr.navigationReferences | Where-Object navigation -eq 'rootCertificatesForServerValidation').ids | Should -Be @('dc000003-3a4b-4c5d-8e9f-0a1b2c3d4ea3')
        ($envelope.ibr.references | Where-Object kind -eq 'DeviceConfiguration').id | Should -Be 'dc000003-3a4b-4c5d-8e9f-0a1b2c3d4ea3'
        ($envelope.ibr.warnings -join ' ') | Should -BeLike '*identityCertificateForClientAuthentication*HTTP 404*'
        $envelope.ibr.secretsNotExported | Should -Be @('preSharedKey')
    }

    It 'SettingsCatalog reads every settings page and reports secret settings' {
        $envelope = Get-Envelope $script:Full.Path 'SettingsCatalogPolicy' '*'
        @($envelope.object.settings).Count | Should -Be 3
        $envelope.ibr.warnings | Should -BeNullOrEmpty
        $envelope.ibr.secretsNotExported | Should -Be @('settings[1].settingInstance.simpleSettingValue (valueState=encryptedValueToken)')
    }

    It 'SettingsCatalog warns when fewer settings were read than settingCount' {
        $envelope = Get-Envelope $script:Full.Path 'AutopilotDevicePreparationPolicy' '*'
        ($envelope.ibr.warnings -join ' ') | Should -BeLike '*settingCount is 2 but 1 settings were read*'
    }

    It 'Compliance keeps scheduled actions and records template, script and CC group references' {
        $envelope = Get-Envelope $script:Full.Path 'CompliancePolicy' '*'
        @($envelope.object.scheduledActionsForRule[0].scheduledActionConfigurations).Count | Should -Be 2
        $kinds = @($envelope.ibr.references | ForEach-Object kind | Sort-Object -Unique)
        $kinds | Should -Contain 'NotificationMessageTemplate'
        $kinds | Should -Contain 'DeviceComplianceScript'
        $kinds | Should -Contain 'Group'
        @($envelope.ibr.references | Where-Object { $_.id -eq '00000000-0000-0000-0000-000000000000' }) | Should -BeNullOrEmpty
    }

    It 'Scripts writes the decoded script content and warns on empty content' {
        $folder = Join-Path $script:Full.Path 'PowerShellScript'
        $script = Get-ChildItem -LiteralPath $folder -Filter '*.ps1'
        [IO.File]::ReadAllText($script.FullName) | Should -Be "Write-Output 'Contoso wallpaper'"
        $global = Get-Envelope $script:Full.Path 'Remediation' 'Restart*'
        $global.ibr.flags | Should -Contain 'BuiltIn'
        ($global.ibr.warnings -join ' ') | Should -BeLike '*detectionScriptContent is empty*'
        @(Get-ChildItem -LiteralPath (Join-Path $script:Full.Path 'Remediation') -Filter 'Contoso_clear_temp*.ps1').Count | Should -Be 2
    }

    It 'does not warn for a detection-only remediation, but warns when the remediation script is not returned' -ForEach @(
        @{ Case = 'empty string (detection only)'; Remove = $false; Warn = $false }
        @{ Case = 'property not returned'; Remove = $true; Warn = $true }
    ) {
        $route = 'GET beta /deviceManagement/deviceHealthScripts/ae000001-f5a6-4b7c-88d9-e0f1a2b3c401'
        Initialize-IbrFakeGraph -Mutate {
            param($tenant)
            $item = $tenant.routes[$route]
            if ($Remove) { $item.Remove('remediationScriptContent') } else { $item['remediationScriptContent'] = '' }
        }.GetNewClosure()
        try {
            $result = Invoke-TestBackup -Key 'Remediation'
            $envelope = Get-Envelope $result.Path 'Remediation' 'Contoso_clear_temp*'
            $warned = @($envelope.ibr.warnings | Where-Object { $_ -like '*remediationScriptContent*' }).Count -gt 0
            $warned | Should -Be $Warn -Because $Case
            @(Get-ChildItem -LiteralPath (Join-Path $result.Path 'Remediation') -Filter 'Contoso_clear_temp*.detection.ps1').Count | Should -Be 1
            @(Get-ChildItem -LiteralPath (Join-Path $result.Path 'Remediation') -Filter 'Contoso_clear_temp*.remediation.ps1').Count | Should -Be 0
        }
        finally { Initialize-IbrFakeGraph }
    }

    It 'Apps flags apps with content and store-synced apps, and writes the icon and rule scripts' {
        (Get-Envelope $script:Full.Path 'AppWithContent' '*').ibr.flags | Should -Contain 'ContentNotExportable'
        (Get-Envelope $script:Full.Path 'AppStoreSynced' '*').ibr.flags | Should -Contain 'StoreSynced'
        @(Get-ChildItem -LiteralPath (Join-Path $script:Full.Path 'AppWithoutContent') -Filter '*.icon.png').Count | Should -Be 1
        @(Get-ChildItem -LiteralPath (Join-Path $script:Full.Path 'AppWithContent') -Filter '*.rule.ps1').Count | Should -Be 1
        $relationship = (Get-Envelope $script:Full.Path 'AppWithContent' '*').ibr.references | Where-Object kind -eq 'App'
        $relationship.id | Should -Be 'a0000001-c8d9-4e0f-b1a2-b3c4d5e6f701'
    }

    It 'never requests the language files of an imported ADMX as a navigation (always HTTP 400)' {
        @($script:IbrFakeRequests | Where-Object { $_ -like '*groupPolicyUploadedLanguageFiles*' }) | Should -BeNullOrEmpty
        $envelope = Get-Envelope $script:Full.Path 'ImportedAdmxFile' '*'
        @($envelope.ibr.warnings) | Should -BeNullOrEmpty -Because 'a missing content is a known limitation, not a technical error'
        @(Get-ChildItem -LiteralPath (Join-Path $script:Full.Path 'ImportedAdmxFile') -Filter '*.admx').Count | Should -Be 1
    }

    It 'records an imported ADMX without its ADML files as a known limitation' {
        $envelope = Get-Envelope $script:Full.Path 'ImportedAdmxFile' '*'
        $envelope.ibr.flags | Should -Contain 'ContentNotReturned'
        @($envelope.ibr.limitations).Count | Should -Be 1
        $envelope.ibr.limitations[0] | Should -BeLike '*ADML*keep the original ADML files separately*'
        $result = Get-TypeResult $script:Manifest 'ImportedAdmxFile'
        $result.limitedItems | Should -Be 1
        $result.status | Should -Be 'Exported'
    }

    It 'never reports a backup with an ADMX without content as Complete, and Verify shows the limitation' {
        $route = 'GET beta /deviceManagement/groupPolicyUploadedDefinitionFiles'
        Initialize-IbrFakeGraph -Mutate { param($tenant) foreach ($item in $tenant.routes[$route].value) { $item['content'] = $null; $item['groupPolicyUploadedLanguageFiles'] = $null } }.GetNewClosure()
        try {
            $result = Invoke-TestBackup -Key 'ImportedAdmxFile'
            $result.Status | Should -Be 'CompletedWithWarnings'
            $envelope = Get-Envelope $result.Path 'ImportedAdmxFile' '*'
            @($envelope.ibr.limitations).Count | Should -Be 2
            ($envelope.ibr.limitations -join ' ') | Should -BeLike '*ADMX file content not returned*keep the original ADMX file separately*'
            @(Get-ChildItem -LiteralPath (Join-Path $result.Path 'ImportedAdmxFile') -Filter '*.adm?').Count | Should -Be 0
            (Get-TypeResult $result.Manifest 'ImportedAdmxFile').limitedItems | Should -Be 1
            $check = Test-IbrBackupIntegrity -Path $result.Path
            $check.Valid | Should -BeTrue
            ($check.Warnings -join ' ') | Should -BeLike '*Known limitation, ImportedAdmxFile (1 object(s))*'
        }
        finally { Initialize-IbrFakeGraph }
    }

    It 'saves the ADMX and ADML files when Graph returns them, and the backup is Complete' {
        $route = 'GET beta /deviceManagement/groupPolicyUploadedDefinitionFiles'
        $adml = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('<policyDefinitionResources revision="1.0" schemaVersion="1.0"/>'))
        Initialize-IbrFakeGraph -Mutate { param($tenant) foreach ($item in $tenant.routes[$route].value) { $item['groupPolicyUploadedLanguageFiles'] = @(@{ languageCode = 'en-US'; fileName = 'contoso.adml'; content = $adml }) } }.GetNewClosure()
        try {
            $result = Invoke-TestBackup -Key 'ImportedAdmxFile'
            $result.Status | Should -Be 'Complete'
            $envelope = Get-Envelope $result.Path 'ImportedAdmxFile' '*'
            @($envelope.ibr.limitations) | Should -BeNullOrEmpty
            $envelope.ibr.flags | Should -Not -Contain 'ContentNotReturned'
            @(Get-ChildItem -LiteralPath (Join-Path $result.Path 'ImportedAdmxFile') -Filter '*.admx').Count | Should -Be 1
            $saved = Get-ChildItem -LiteralPath (Join-Path $result.Path 'ImportedAdmxFile') -Filter '*.adml'
            @($saved).Count | Should -Be 1
            [IO.File]::ReadAllText($saved.FullName) | Should -BeLike '<policyDefinitionResources*'
        }
        finally { Initialize-IbrFakeGraph }
    }

    It 'still records an optional child failure as a warning (generic children)' {
        $type = (Select-IbrCatalogType -Catalog $script:Catalog -Key 'ImportedAdmxFile') | ConvertTo-Json -Depth 20 | ConvertFrom-Json -Depth 20
        $type.children = @([pscustomobject]@{ name = 'groupPolicyUploadedLanguageFiles'; path = 'groupPolicyUploadedLanguageFiles'; optional = $true })
        $type.contentFiles = @()
        $list = Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/groupPolicyUploadedDefinitionFiles' -Api beta
        $item = Export-IbrItem -Type $type -ListItem @($list.value)[0] -EndpointPath '/deviceManagement/groupPolicyUploadedDefinitionFiles'
        ($item.Meta.warnings -join ' ') | Should -BeLike '*Optional child groupPolicyUploadedLanguageFiles not read*'
    }

    It 'writes assignments in a separate file referenced by the envelope' {
        $envelope = Get-Envelope $script:Full.Path 'DeviceConfiguration' 'Contoso_OMA*'
        $assignments = Read-IbrJsonFile -Path (Join-Path (Join-Path $script:Full.Path 'DeviceConfiguration') $envelope.ibr.assignmentsFile)
        $assignments.assignments[0].target.groupId | Should -Be 'a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02'
        ($envelope.ibr.references | Where-Object kind -eq 'AssignmentFilter').id | Should -Be 'f1000001-2b3c-4d5e-8f90-0a1b2c3d4e01'
    }

    It 'flags the default Enrollment Status Page and keeps blocking app references' {
        $default = Get-Envelope $script:Full.Path 'EnrollmentStatusPage' 'All_users*'
        $default.ibr.flags | Should -Contain 'Default'
        $custom = Get-Envelope $script:Full.Path 'EnrollmentStatusPage' 'Contoso_ESP*'
        ($custom.ibr.references | Where-Object kind -eq 'App').id | Should -Be 'a0000001-c8d9-4e0f-b1a2-b3c4d5e6f701'
    }
}

Describe 'References file' {
    BeforeAll { $script:References = Read-IbrJsonFile -Path (Join-Path $script:Full.Path 'references.json') }

    It 'resolves group names with their matching properties' {
        $script:References.Group.'a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02'.displayName | Should -Be 'Contoso-Devices-Pilot'
        $script:References.Group.'a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02'.membershipRule | Should -BeLike '*deviceOSType*'
    }

    It 'marks a deleted group as unresolved and warns in the manifest' {
        $script:References.Group.'a1000003-6b7c-4d8e-9fa0-1b2c3d4e5f03'.resolved | Should -BeFalse
        ($script:Manifest.warnings -join ' ') | Should -BeLike '*1 referenced group(s) were not found*'
    }

    It 'resolves Intune object names from the backup and marks the others' {
        $script:References.NotificationMessageTemplate.'70000001-c2d3-4e4f-b5a6-b7c8d9e0f101'.displayName | Should -Be 'Contoso noncompliance notice'
        $script:References.ScopeTag.'0'.displayName | Should -Be 'Default'
        $script:References.SettingsTemplate.'804339ad-1553-4478-a742-138fb5807418_1'.resolved | Should -BeFalse
    }
}

Describe 'Backup statuses and integrity' {
    It 'is Complete for a selection without warnings' {
        $result = Invoke-TestBackup -Key @('ScopeTag', 'AssignmentFilter')
        $result.Status | Should -Be 'Complete'
        $result.Manifest.groupResolution | Should -Be 'Resolved'
    }

    It 'is Incomplete when group names cannot be resolved' {
        Initialize-IbrFakeGraph -Mutate { param($tenant) $tenant.errors['GET v1.0 /groups?$filter=id in (''a1000001-6b7c-4d8e-9fa0-1b2c3d4e5f01'')&$select=id,displayName,mailNickname,securityEnabled,mailEnabled,groupTypes,membershipRule'] = @{ status = 403; message = 'Forbidden' } }
        try {
            $result = Invoke-TestBackup -Key @('ScopeTag')
            $result.Manifest.groupResolution | Should -Be 'Failed'
            $result.Status | Should -Be 'Incomplete'
        }
        finally { Initialize-IbrFakeGraph }
    }

    It 'records a failed object without stopping its type' {
        Initialize-IbrFakeGraph -Mutate { param($tenant) $tenant.errors['GET beta /deviceManagement/deviceManagementScripts/95000001-e4f5-4a6b-97c8-d9e0f1a2b301'] = @{ status = 500; message = 'Server error' } }
        try {
            $result = Invoke-TestBackup -Key @('PowerShellScript', 'ScopeTag')
            $type = Get-TypeResult $result.Manifest 'PowerShellScript'
            $type.status | Should -Be 'Partial'
            $type.failed | Should -Be 1
            $result.Status | Should -Be 'Incomplete'
            (Get-TypeResult $result.Manifest 'ScopeTag').count | Should -Be 2
        }
        finally { Initialize-IbrFakeGraph }
    }

    It 'never uses the same folder twice' {
        $root = Join-Path $TestDrive 'same-root'
        $first = Invoke-TestBackup -Key @('AppCategory') -Root $root
        $second = Invoke-TestBackup -Key @('AppCategory') -Root $root
        $second.Path | Should -Not -Be $first.Path
        $second.Path | Should -Match '20261218-100000-2$'
    }

    It 'detects a modified file, a missing file and an unlisted file' {
        $result = Invoke-TestBackup -Key @('ScopeTag', 'PowerShellScript')
        $script = Get-ChildItem -LiteralPath (Join-Path $result.Path 'PowerShellScript') -Filter '*.ps1' | Select-Object -First 1
        Add-Content -LiteralPath $script.FullName -Value '# tampered'
        $tag = Get-ChildItem -LiteralPath (Join-Path $result.Path 'ScopeTag') -Filter 'Default*.json' | Select-Object -First 1
        Remove-Item -LiteralPath $tag.FullName
        Set-Content -LiteralPath (Join-Path $result.Path 'extra.txt') -Value 'x'
        $check = Test-IbrBackupIntegrity -Path $result.Path
        $check.Valid | Should -BeFalse
        ($check.Errors -join ' ') | Should -BeLike '*Hash mismatch*'
        ($check.Errors -join ' ') | Should -BeLike '*Missing file*'
        ($check.Errors -join ' ') | Should -BeLike '*not listed in the manifest*extra.txt*'
    }

    It 'refuses a backup written by a newer schema version' {
        $result = Invoke-TestBackup -Key @('AppCategory')
        $manifestPath = Join-Path $result.Path 'manifest.json'
        $manifest = Read-IbrJsonFile -Path $manifestPath
        $manifest.backupSchemaVersion = 99
        Save-IbrJsonFile -Path $manifestPath -InputObject $manifest -Confirm:$false
        $check = Test-IbrBackupIntegrity -Path $result.Path
        $check.Valid | Should -BeFalse
        ($check.Errors -join ' ') | Should -BeLike '*newer than the supported*'
    }

    It 'refuses an interrupted .partial folder' {
        $partial = Join-Path $TestDrive 'x\20261218-100000.partial'
        New-Item -ItemType Directory -Path $partial -Force | Out-Null
        (Test-IbrBackupIntegrity -Path $partial).Errors[0] | Should -BeLike '*interrupted*'
    }

    It 'sends only GET requests to Graph' {
        @($script:IbrFakeRequests | Where-Object { $_ -notlike 'GET *' }) | Should -BeNullOrEmpty
    }
}

Describe 'Normalization for comparison' {
    It 'removes generated properties and links, sorts keys and unordered arrays' {
        $type = $script:Catalog.types | Where-Object key -eq 'SettingsCatalogPolicy'
        $a = ConvertFrom-IbrJson '{"id":"1","name":"P","settingCount":2,"roleScopeTagIds":["1","0"],"lastModifiedDateTime":"x","settings@odata.navigationLink":"y","b":1,"a":2}'
        $b = ConvertFrom-IbrJson '{"a":2,"b":1,"roleScopeTagIds":["0","1"],"name":"P","id":"2","settingCount":3}'
        $left = ConvertTo-IbrJson -InputObject (ConvertTo-IbrComparable -InputObject $a -Type $type) -Compress
        $right = ConvertTo-IbrJson -InputObject (ConvertTo-IbrComparable -InputObject $b -Type $type) -Compress
        $left | Should -Be $right
        $left | Should -Be '{"a":2,"b":1,"name":"P","roleScopeTagIds":["0","1"]}'
    }

    It 'checks a saved backup item envelope' {
        $type = $script:Catalog.types | Where-Object key -eq 'AssignmentFilter'
        Test-IbrBackupItem -Envelope (Get-Envelope $script:Full.Path 'AssignmentFilter' '*') -Type $type | Should -BeNullOrEmpty
        $broken = ConvertFrom-IbrJson '{"ibr":{"typeKey":"ScopeTag"},"object":{"displayName":"x"}}'
        (Test-IbrBackupItem -Envelope $broken -Type $type) -join ' ' | Should -BeLike '*does not match*no id*platform*'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCU1pPWm1Pphvec
# nkis/qzY8rxYwNPgTnuOdT+QlvTSAKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIF+r3slqj3aF+N5bfwemoZ34P19scHD6Mq3XEIcJVr6sMA0GCSqG
# SIb3DQEBAQUABIIBgCV++7SoiBE4cIZP+FDAtoJ3gnod90rQzK9oAM+SNrAKAqut
# vr6Q0hv6QeyuDyGWgDBHTKD5jVDcj1vW5k5l84B4lK+8wS6y5ZeguClkf4FCpCXk
# qCvl/bFxTkI8jbRht3uF+QOMxje5Cpv2KcqIvO7j5G8on5zrhEN1kp+X3oAoS1BK
# wFOfzlMk5nfalQlRh7thuwdGKFlMRwVqi0vcc20BrS3nV7aoqKKKSsWqXyGAkrio
# IHyfMRqli2olyrmCn3GCfs6Gg0LVqhx+/SYdFRRPetIoUNcEMZUdOmjHFTb2aiR5
# c0PtL5HASuwF1fBO1FUv6Oh2Lof5mfocn7q8ZGuTL4dWqx/77TFA9gIBBLsNB/2z
# 6HKHle1VtxNIEGAGjy6DYfGZfYv4gzpxCE0zzXPbkP96tK/3B77MhmMpkgLLpScr
# Gat/P0oxXfPbvgO8OsT8tOT620fKFXgIx0gfQWUQw08KUqgh3+t5iix5uhatiDhH
# mLhtZ70DAdP25vTetKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTRaMC8GCSqGSIb3DQEJBDEiBCCtHR3pqrh1W05Eu18RxKoNKACxres/HWFSc5Uh
# 8CLjnDANBgkqhkiG9w0BAQEFAASCAgCTHdEE742tA7icw1MznUSaRABkUzenpe5t
# 7did/LxHsPzsLMhx4D8ZHum1XAdDp3TBCy+Yc7alwwvGvi2TkExboTM/u7VeilNW
# yW8rhaNy3LVGTcuTow6Y1F3KORRdDUcRsR7vzUu2ZJUA+9HzfwWyz3+Hh2YOcuj7
# QHM/C1uXQ9CT4VihFpiWpODkveJrUnmhUCf8xNpumOScoHDk3Y4qidNW+AqsESHl
# UaOSWYe3pd29yaHrzjQg1BoN+1GUM6v4mIguHIYHF6Z1gk368KheiZFxTW5DTy2e
# EzG15Xwrg0VtkH21qpRmnBxfUjin+TehgToIyF3E0ASmjLfsEIKxMjtFrt/qor+D
# 7wiFVc/gYIIK39kmE7NG696zg1UzFsWMfF/BVI3FE8fwA8LIDMz6VcwxoAtDEAJf
# 4s7gGOST5vHYOeeb+uSVY//h1+uYng9u21g8SkMx6fNqfj7SjqcuULJoBcZrTiBZ
# S3fhnmS3QGKpdO/8KT7usM4cfm7mDOZZh3sMc7CSqW9hrRV5pCqKz2gSzwGPxOgd
# 5JR0ikozyFYuZR6gwDvgnjTE/uog91uzMNEwyz7L+P/A7HLL1icQl9uMKX6hJXbt
# 5tmGSsO29cDLeKq0FYBPwtiTvmKIGIRWrKgyy1Y799ePvhYxgFgjvBqdGzIKMAE/
# 4I6LYDEw0w==
# SIG # End signature block
