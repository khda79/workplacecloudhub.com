#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline end-to-end tests of the backup engine and the adapters against the anonymized
    fake tenant (Tests\Fixtures\FakeTenant.json). No network request is sent.

.VERSION
    0.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Catalog.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Graph.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Backup.psm1') -Force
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
        $script:Manifest.backupSchemaVersion | Should -Be 1
        $script:Manifest.catalogVersion | Should -Be '0.1.0'
        $script:Manifest.tenantId | Should -Be $script:TenantId
        $script:Manifest.secretsIncluded | Should -BeFalse
        $script:Manifest.createdUtc | Should -Be '2026-12-18T10:00:00Z'
        @($script:Manifest.types).Count | Should -Be 32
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
    ) {
        (Get-TypeResult $script:Manifest $Key).count | Should -Be $Count
    }

    It 'counts excluded objects with their reason instead of exporting them' {
        $apps = Get-TypeResult $script:Manifest 'AppWithoutContent'
        $apps.excluded | Should -Be 1
        $apps.excludedItems[0].reason | Should -Be 'Microsoft built-in managed app'
    }

    It 'exports unclaimed objects under _Unclassified instead of dropping them' {
        @($script:Manifest.unclassified).Count | Should -Be 2
        ($script:Manifest.unclassified | ForEach-Object odataType | Sort-Object) | Should -Be @('#microsoft.graph.contosoFutureApp', '#microsoft.graph.deviceEnrollmentLimitConfiguration')
        @(Get-ChildItem -LiteralPath (Join-Path $script:Full.Path '_Unclassified') -Recurse -Filter '*.json').Count | Should -Be 2
    }

    It 'passes the integrity check' {
        $check = Test-IbrBackupIntegrity -Path $script:Full.Path
        $check.Valid | Should -BeTrue
        $check.Errors | Should -BeNullOrEmpty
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

    It 'Apps flags apps with content and store-synced apps, and writes the icon and rule scripts' {
        (Get-Envelope $script:Full.Path 'AppWithContent' '*').ibr.flags | Should -Contain 'ContentNotExportable'
        (Get-Envelope $script:Full.Path 'AppStoreSynced' '*').ibr.flags | Should -Contain 'StoreSynced'
        @(Get-ChildItem -LiteralPath (Join-Path $script:Full.Path 'AppWithoutContent') -Filter '*.icon.png').Count | Should -Be 1
        @(Get-ChildItem -LiteralPath (Join-Path $script:Full.Path 'AppWithContent') -Filter '*.rule.ps1').Count | Should -Be 1
        $relationship = (Get-Envelope $script:Full.Path 'AppWithContent' '*').ibr.references | Where-Object kind -eq 'App'
        $relationship.id | Should -Be 'a0000001-c8d9-4e0f-b1a2-b3c4d5e6f701'
    }

    It 'Generic records an optional child failure as a warning' {
        $envelope = Get-Envelope $script:Full.Path 'ImportedAdmxFile' '*'
        ($envelope.ibr.warnings -join ' ') | Should -BeLike '*groupPolicyUploadedLanguageFiles*'
        @(Get-ChildItem -LiteralPath (Join-Path $script:Full.Path 'ImportedAdmxFile') -Filter '*.admx').Count | Should -Be 1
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
        ($check.Warnings -join ' ') | Should -BeLike '*extra.txt*'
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
