#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline unit tests: comparison and validation statuses, write bodies of the adapters,
    restore blocks of the catalog and concrete path setters.

.VERSION
    0.2.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    function Get-Type([string]$Key) { @($script:Catalog.types | Where-Object { $_.key -eq $Key })[0] }
    function ConvertFrom-TestJson([string]$Json) { ConvertFrom-IbrJson -Json $Json }
}

Describe 'Object comparison' {
    BeforeAll { $script:Type = Get-Type 'DeviceConfiguration' }

    It 'finds no difference between equal objects, whatever the order of unordered arrays' {
        $left = ConvertFrom-TestJson '{"id":"1","displayName":"A","roleScopeTagIds":["0","1"],"lastModifiedDateTime":"2026-01-01T00:00:00Z"}'
        $right = ConvertFrom-TestJson '{"id":"2","displayName":"A","roleScopeTagIds":["1","0"],"lastModifiedDateTime":"2026-12-01T00:00:00Z"}'
        @(Compare-IbrObject -ReferenceObject $left -DifferenceObject $right -Type $script:Type).Count | Should -Be 0
    }

    It 'treats null, empty and missing values as equal' {
        $left = ConvertFrom-TestJson '{"displayName":"A","description":null,"omaSettings":[]}'
        $right = ConvertFrom-TestJson '{"displayName":"A","description":""}'
        @(Compare-IbrObject -ReferenceObject $left -DifferenceObject $right -Type $script:Type).Count | Should -Be 0
    }

    It 'reports missing, extra and changed paths without their values' {
        $left = ConvertFrom-TestJson '{"displayName":"A","secret":"s3cr3t","nested":{"a":1}}'
        $right = ConvertFrom-TestJson '{"displayName":"B","nested":{"a":1,"b":2}}'
        $differences = @(Compare-IbrObject -ReferenceObject $left -DifferenceObject $right -Type $script:Type)
        ($differences | Where-Object path -eq 'displayName').kind | Should -Be 'Changed'
        ($differences | Where-Object path -eq 'secret').kind | Should -Be 'Missing'
        ($differences | Where-Object path -eq 'nested.b').kind | Should -Be 'Extra'
        (ConvertTo-Json -InputObject $differences -Depth 5) | Should -Not -Match 's3cr3t'
        foreach ($difference in $differences) { @($difference.PSObject.Properties.Name) | Should -Be @('path', 'kind') }
    }

    It 'compares arrays of objects as sets' {
        $left = ConvertFrom-TestJson '{"omaSettings":[{"omaUri":"a","value":"1"},{"omaUri":"b","value":"2"}]}'
        $right = ConvertFrom-TestJson '{"omaSettings":[{"omaUri":"b","value":"2"},{"omaUri":"a","value":"1"}]}'
        @(Compare-IbrObject -ReferenceObject $left -DifferenceObject $right -Type $script:Type).Count | Should -Be 0
        $right.omaSettings[0].value = '3'
        @(Compare-IbrObject -ReferenceObject $left -DifferenceObject $right -Type $script:Type).Count | Should -BeGreaterThan 0
    }

    It 'ignores the given paths' {
        $left = ConvertFrom-TestJson '{"displayName":"A","settings":[{"id":"0","v":1}]}'
        $right = ConvertFrom-TestJson '{"displayName":"A","settings":[{"id":"9","v":1}]}'
        @(Compare-IbrObject -ReferenceObject $left -DifferenceObject $right -Type $script:Type -IgnorePath @('settings[].id')).Count | Should -Be 0
    }
}

Describe 'Optional @odata.type annotations' {
    BeforeAll {
        $script:ScType = Get-Type 'SettingsCatalogPolicy'
        function New-ScSetting([string]$ValueType, [string]$InstanceType = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance', [string]$Value = 'x_0') {
            $choice = [ordered]@{ value = $Value; children = @() }
            if ($ValueType) { $choice = [ordered]@{ '@odata.type' = $ValueType } + $choice }
            $instance = [ordered]@{ settingDefinitionId = 'x' ; choiceSettingValue = $choice }
            if ($InstanceType) { $instance = [ordered]@{ '@odata.type' = $InstanceType } + $instance }
            return ([pscustomobject]@{ name = 'P'; settings = @([pscustomobject]@{ settingInstance = $instance }) } | ConvertTo-Json -Depth 10 | ConvertFrom-Json)
        }
        $script:Declared = '#microsoft.graph.deviceManagementConfigurationChoiceSettingValue'
    }

    It 'treats an absent annotation as the declared type of a non-polymorphic property, and lists it' {
        $normalized = [Collections.Generic.List[string]]::new()
        $differences = @(Compare-IbrObject -ReferenceObject (New-ScSetting -ValueType $script:Declared) -DifferenceObject (New-ScSetting -ValueType '') -Type $script:ScType -Normalized $normalized)
        $differences.Count | Should -Be 0
        @($normalized) | Should -Be @('settings.settingInstance.choiceSettingValue.@odata.type')
    }

    It 'normalizes nothing when both sides carry the same annotation' {
        $normalized = [Collections.Generic.List[string]]::new()
        @(Compare-IbrObject -ReferenceObject (New-ScSetting -ValueType $script:Declared) -DifferenceObject (New-ScSetting -ValueType $script:Declared) -Type $script:ScType -Normalized $normalized).Count | Should -Be 0
        $normalized.Count | Should -Be 0
    }

    It 'reports two different annotations' {
        $differences = @(Compare-IbrObject -ReferenceObject (New-ScSetting -ValueType $script:Declared) -DifferenceObject (New-ScSetting -ValueType '#microsoft.graph.deviceManagementConfigurationStringSettingValue') -Type $script:ScType)
        @($differences | ForEach-Object path) | Should -Be @('settings.settingInstance.choiceSettingValue.@odata.type')
        $differences[0].kind | Should -Be 'Changed'
    }

    It 'reports an annotation absent on one side when it is not the declared type' {
        $differences = @(Compare-IbrObject -ReferenceObject (New-ScSetting -ValueType '#microsoft.graph.deviceManagementConfigurationStringSettingValue') -DifferenceObject (New-ScSetting -ValueType '') -Type $script:ScType)
        @($differences | ForEach-Object path) | Should -Be @('settings.settingInstance.choiceSettingValue.@odata.type')
        $differences[0].kind | Should -Be 'Missing'
    }

    It 'never normalizes the annotation of a polymorphic property (setting instance)' {
        $normalized = [Collections.Generic.List[string]]::new()
        $differences = @(Compare-IbrObject -ReferenceObject (New-ScSetting -ValueType $script:Declared) -DifferenceObject (New-ScSetting -ValueType $script:Declared -InstanceType '') -Type $script:ScType -Normalized $normalized)
        @($differences | ForEach-Object path) | Should -Be @('settings.settingInstance.@odata.type')
        $normalized.Count | Should -Be 0
    }

    It 'still reports a real value difference next to a normalized annotation' {
        $normalized = [Collections.Generic.List[string]]::new()
        $differences = @(Compare-IbrObject -ReferenceObject (New-ScSetting -ValueType $script:Declared -Value 'x_0') -DifferenceObject (New-ScSetting -ValueType '' -Value 'x_1') -Type $script:ScType -Normalized $normalized)
        @($differences | ForEach-Object path) | Should -Be @('settings.settingInstance.choiceSettingValue.value')
        $normalized.Count | Should -Be 1
    }

    It 'still reports a missing structure under a value whose annotation is normalized' {
        $left = New-ScSetting -ValueType $script:Declared
        $left.settings[0].settingInstance.choiceSettingValue.children = @([pscustomobject]@{ settingDefinitionId = 'child' })
        $differences = @(Compare-IbrObject -ReferenceObject $left -DifferenceObject (New-ScSetting -ValueType '') -Type $script:ScType)
        @($differences | ForEach-Object path) | Should -Be @('settings.settingInstance.choiceSettingValue.children')
    }
}

Describe 'Validation status' {
    It 'matches documented paths, generic indexes and trailing wildcards' {
        Test-IbrDocumentedPath -Path 'settings[3].settingInstance.value' -Pattern @('settings[].settingInstance') | Should -BeTrue
        Test-IbrDocumentedPath -Path 'omaSettings[1].value' -Pattern @('omaSettings[1].value') | Should -BeTrue
        Test-IbrDocumentedPath -Path 'apps[0].id' -Pattern @('apps*') | Should -BeTrue
        Test-IbrDocumentedPath -Path 'displayName' -Pattern @('description') | Should -BeFalse
    }

    It 'returns Verified, Partial or Failed' {
        (Get-IbrValidationStatus -Difference @()).status | Should -Be 'Verified'
        (Get-IbrValidationStatus -Difference @([pscustomobject]@{ path = 'preSharedKey'; kind = 'Missing' }) -DocumentedPath @('preSharedKey')).status | Should -Be 'Partial'
        $failed = Get-IbrValidationStatus -Difference @([pscustomobject]@{ path = 'ssid'; kind = 'Changed' }) -DocumentedPath @('preSharedKey')
        $failed.status | Should -Be 'Failed'
        $failed.undocumented | Should -Be @('ssid (Changed)')
        (Get-IbrValidationStatus -ObjectFound $false).status | Should -Be 'Failed'
    }

    It 'compares assignments by target, group, filter and intent' {
        $group = ConvertFrom-TestJson '{"id":"x","intent":"required","target":{"@odata.type":"#microsoft.graph.groupAssignmentTarget","groupId":"G1"}}'
        $same = ConvertFrom-TestJson '{"id":"y","intent":"Required","target":{"@odata.type":"#microsoft.graph.groupAssignmentTarget","groupId":"g1"}}'
        $all = ConvertFrom-TestJson '{"target":{"@odata.type":"#microsoft.graph.allDevicesAssignmentTarget"}}'
        Get-IbrAssignmentKey -Assignment $group | Should -Be (Get-IbrAssignmentKey -Assignment $same)
        $result = Compare-IbrAssignmentSet -Expected @($group, $all) -Actual @($same)
        @($result.missing).Count | Should -Be 1
        @($result.extra).Count | Should -Be 0
    }
}

Describe 'Write bodies' {
    It 'removes generated, read-only, child and link properties but keeps the OData type' {
        $type = Get-Type 'SettingsCatalogPolicy'
        $object = ConvertFrom-TestJson '{"@odata.type":"#microsoft.graph.deviceManagementConfigurationPolicy","@odata.context":"x","id":"1","name":"N","createdDateTime":"d","settingCount":2,"isAssigned":true,"settings":[{"id":"0"}],"assignments":[{"id":"a"}],"templateReference":{"templateId":"t","templateDisplayName":"n"},"settings@odata.navigationLink":"x"}'
        $body = ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Create
        @($body.PSObject.Properties.Name) | Should -Be @('@odata.type', 'name', 'settings', 'templateReference')
        @($body.templateReference.PSObject.Properties.Name) | Should -Be @('templateId')
        $object.PSObject.Properties['id'] | Should -Not -BeNullOrEmpty -Because 'the source object is not changed'
    }

    It 'drops children that are not sent in the body and removes update-only properties' {
        $filter = Get-Type 'AssignmentFilter'
        $body = ConvertTo-IbrWriteBody -InputObject (ConvertFrom-TestJson '{"id":"1","displayName":"F","platform":"windows10AndLater","rule":"r","payloads":[]}') -Type $filter -Operation Update
        @($body.PSObject.Properties.Name) | Should -Be @('displayName', 'rule')
        $notification = Get-Type 'NotificationMessageTemplate'
        $body = ConvertTo-IbrWriteBody -InputObject (ConvertFrom-TestJson '{"id":"1","displayName":"T","localizedNotificationMessages":[{"locale":"en-us"}]}') -Type $notification
        $body.PSObject.Properties['localizedNotificationMessages'] | Should -BeNullOrEmpty
    }

    It 'cleans assignments and adds the assignment type Graph needs for apps' {
        $type = Get-Type 'AppWithoutContent'
        $assignment = ConvertFrom-TestJson '{"id":"a","source":"direct","sourceId":"s","intent":"required","target":{"@odata.type":"#microsoft.graph.groupAssignmentTarget","groupId":"g"}}'
        $clean = @(ConvertTo-IbrAssignmentWriteBody -Assignment @($assignment) -Type $type)
        @($clean[0].PSObject.Properties.Name) | Should -Be @('intent', 'target', '@odata.type')
        $clean[0].'@odata.type' | Should -Be '#microsoft.graph.mobileAppAssignment'
    }

    It 'sends null instead of the empty settings Intune returns for an uninstall assignment, and keeps real settings (rr-edge)' {
        $type = Get-Type 'AppWithoutContent'
        $empty = ConvertFrom-TestJson '{"intent":"uninstall","settings":{},"target":{"@odata.type":"#microsoft.graph.groupAssignmentTarget","groupId":"g"}}'
        $real = ConvertFrom-TestJson '{"intent":"required","settings":{"@odata.type":"#microsoft.graph.iosStoreAppAssignmentSettings","isRemovable":null},"target":{"@odata.type":"#microsoft.graph.groupAssignmentTarget","groupId":"g"}}'
        $none = ConvertFrom-TestJson '{"intent":"available","settings":null,"target":{"@odata.type":"#microsoft.graph.groupAssignmentTarget","groupId":"g"}}'
        $clean = @(ConvertTo-IbrAssignmentWriteBody -Assignment @($empty, $real, $none) -Type $type)
        $clean[0].PSObject.Properties['settings'] | Should -Not -BeNullOrEmpty
        $clean[0].settings | Should -BeNullOrEmpty
        (ConvertTo-Json $clean[0] -Compress -Depth 5) | Should -BeLike '*"settings":null*'
        $clean[1].settings.'@odata.type' | Should -Be '#microsoft.graph.iosStoreAppAssignmentSettings'
        $clean[2].settings | Should -BeNullOrEmpty
        @($empty.settings.PSObject.Properties).Count | Should -Be 0
        ($null -ne $empty.settings) | Should -BeTrue -Because 'the source is not changed'
    }

    It 'changes no other part of an assignment, for every type that writes assignments' {
        $types = @($script:Catalog.types | Where-Object { $_.PSObject.Properties['restore'] -and $_.restore -and $_.restore.PSObject.Properties['assign'] -and $_.restore.assign })
        $types.Count | Should -BeGreaterThan 15
        foreach ($type in $types) {
            $plain = ConvertFrom-TestJson '{"target":{"@odata.type":"#microsoft.graph.groupAssignmentTarget","groupId":"g","deviceAndAppManagementAssignmentFilterId":null},"runRemediationScript":true,"runSchedule":{"interval":1,"time":"01:00:00"},"other":{}}'
            $clean = @(ConvertTo-IbrAssignmentWriteBody -Assignment @($plain) -Type $type)[0]
            $clean.PSObject.Properties['settings'] | Should -BeNullOrEmpty -Because "$($type.key) has no settings to send"
            $clean.PSObject.Properties.Remove('@odata.type')
            # Portal: an empty filter is left out, the shape that Intune accepted (test tenant, 2026-12-26). Nothing else changes.
            if ($type.key -eq 'CompanyPortalBranding') { $clean.target.PSObject.Properties['deviceAndAppManagementAssignmentFilterId'] | Should -BeNullOrEmpty; $plain.target.PSObject.Properties.Remove('deviceAndAppManagementAssignmentFilterId') }
            (ConvertTo-Json $clean -Compress -Depth 9) | Should -Be (ConvertTo-Json $plain -Compress -Depth 9) -Because $type.key
        }
    }

    It 'lists ignore paths without the properties written by the adapters' {
        $paths = @(Get-IbrRestoreIgnorePath -Type (Get-Type 'AppProtectionPolicy'))
        $paths | Should -Contain 'deployedAppCount'
        $paths | Should -Not -Contain 'apps'
    }
}

Describe 'Catalog restore blocks' {
    It 'accepts the shipped catalog and lists write permissions' {
        @(Test-IbrCatalog -Catalog $script:Catalog -KnownAdapters (Get-IbrAdapterName)) | Should -BeNullOrEmpty
        $permissions = @(Get-IbrRequiredWritePermission -Types @($script:Catalog.types))
        $permissions | Should -Contain 'Group.Read.All'
        $permissions | Should -Contain 'DeviceManagementConfiguration.ReadWrite.All'
        $permissions | Should -Contain 'DeviceManagementApps.ReadWrite.All'
    }

    It 'reports invalid restore blocks' -ForEach @(
        @{ Name = 'update method'; Change = { param($t) $t.restore.update = 'POST' }; Expected = '*must be PATCH, PUT, None or Adapter*' }
        @{ Name = 'export only creates'; Change = { param($t) $t.supportTarget = 'ExportOnly' }; Expected = '*ExportOnly type may only allow AssignOnly*' }
        @{ Name = 'assign without assignments'; Change = { param($t) $t.assignments = $null }; Expected = '*exports no assignments*' }
        @{ Name = 'side written not removed'; Change = { param($t) $t.restore | Add-Member -NotePropertyName sideWritten -NotePropertyValue @('displayName') }; Expected = '*sideWritten*removeOnWrite*' }
        @{ Name = 'missing restore'; Change = { param($t) $t.restore = $null }; Expected = '*restore block is required*' }
    ) {
        $type = Copy-IbrJsonValue (Get-Type 'DeviceConfiguration')
        & $Change $type
        (Test-IbrRestoreSpec -Type $type) -join ' ' | Should -BeLike $Expected
    }

    It 'accepts AnyOf match keys only when one key is present' {
        $type = Get-Type 'AppStoreSynced'
        $envelope = ConvertFrom-TestJson ('{"ibr":{"typeKey":"AppStoreSynced","endpoint":"' + [string]$type.endpoints[0].path + '"},"object":{"id":"1","displayName":"V","bundleId":"b"}}')
        @(Test-IbrBackupItem -Envelope $envelope -Type $type).Count | Should -Be 0
        $strict = Get-Type 'AssignmentFilter'
        $envelope = ConvertFrom-TestJson '{"ibr":{"typeKey":"AssignmentFilter"},"object":{"id":"1","displayName":"F"}}'
        (Test-IbrBackupItem -Envelope $envelope -Type $strict) -join ' ' | Should -BeLike "*'platform' is missing*"
    }
}

Describe 'Concrete path setters' {
    It 'sets values at indexed paths and adds a missing last property' {
        $object = ConvertFrom-TestJson '{"roleScopeTagIds":["0","1"],"rules":[{"actions":[{"id":"a"}]}]}'
        Set-IbrPathValue -InputObject $object -Path 'roleScopeTagIds[1]' -Value '7' | Should -BeTrue
        Set-IbrPathValue -InputObject $object -Path 'rules[0].actions[0].id' -Value 'b' | Should -BeTrue
        Set-IbrPathValue -InputObject $object -Path 'rules[0].name' -Value 'n' | Should -BeTrue
        $object.roleScopeTagIds | Should -Be @('0', '7')
        $object.rules[0].actions[0].id | Should -Be 'b'
        $object.rules[0].name | Should -Be 'n'
    }

    It 'refuses paths that do not exist' {
        $object = ConvertFrom-TestJson '{"list":["a"]}'
        Set-IbrPathValue -InputObject $object -Path 'list[3]' -Value 'x' | Should -BeFalse
        Set-IbrPathValue -InputObject $object -Path 'missing.child' -Value 'x' | Should -BeFalse
    }

    It 'removes catalog paths inside arrays' {
        $object = ConvertFrom-TestJson '{"a":[{"id":1,"keep":true},{"id":2,"keep":false}],"top":1}'
        Remove-IbrObjectProperty -InputObject $object -Path @('a[].id', 'top') -Confirm:$false
        $object.PSObject.Properties['top'] | Should -BeNullOrEmpty
        @($object.a | Where-Object { $_.PSObject.Properties['id'] }).Count | Should -Be 0
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCArAzweMvEs+obL
# kLLwuw3r68Dq/vnAVzsrA8B8UTgIjaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIC3DbIrfY1A8GDsoIzNg+mAFs5yuRtLt1gDCmd+NsRgFMA0GCSqG
# SIb3DQEBAQUABIIBgDeXj5sv5YgGDa2edIt5HPJ/uo4C2rwItgLMbsu7nFRf5eH+
# g7Wd0PP3p0/W4nZfiA5Zr/XikgZLMqyZLrXINs9Ui2TQ2m6b+LZ9kotXFiaK1MAu
# 3efQGpBL1eJu7jmIoxuNUNaPdIPdzNpoW6vbW/Af7u0zg2qYgxOJnOMshX3zWWqv
# TuUHHianZqS8a94kspCZLhs0f1KDyZYnrEvmWTzHwBpSZywSXbynvn/nmY7T6HGW
# 7aLfCbE4dMT9aAMzWKqlyrG5q6qmpQm7LO59BFyGbkKVrug/R5uWBqxjhekIA296
# mX0KOm/ryVYEnfI87wsaPR8iqKQNwOq4ZTMPQr6jxgpIniJdS9lfnzWYV/aZwvzl
# Xfl4srlA0MwEHSCyg2RF2w9u2G1iDSprcMAEtQdUsL7nYcIrzuL252cCk2rbc1Ky
# LMOS8cpYRJHwxna3zwJhmR+rZOWVAA+QbvdlxLfnLBRUMn+YGXAK2MyU0I90KlOI
# LrkWaV7sMasINRruEaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTlaMC8GCSqGSIb3DQEJBDEiBCDLiUreQPDogJRpQN8sJC64d+FEQAWaweME0Qf9
# JPxAxDANBgkqhkiG9w0BAQEFAASCAgBKAXopMQOhimvkvRACYEpPhIE7I8kTTMmf
# Jf8cDbP/aLjsPEd6w/tg4ScDXaOMJd2yeUX3FEQcrTBsg17OmMtfa5M2pXCarIdy
# TZxu6u35JYao7e5x3cBFBg0lQ3+8R/BWP6VJKgZ0qNF0Am9BLXOBWLyAY6RFo2IP
# qdvFtoa0V1FPwty2OUvy32wsdFjk4CZGr1cOcvajBjzk9yxZYnRgR/pEVub6Ny0k
# 6cT1n4Ur8WkrbcTEe7RV7X21PMcO4uocSLERCEIRQet+3KA8LWUD5rIO2KbbE1RP
# AzrQ4di4VJu3WkPWoHXL/9ugqMXNUG1OxrGlDwd39zA696XBZH8bPkB6ohK/8whZ
# ukb8RSzxho40QN8ukWcosWfVbuGgRYNvl+zNDDYYtO4pdYPIGTNe4TQGs1YJ04Jr
# LDk9i81RSF7aZmvR5qz6we7tf47gsmhTjruvaGDrvTh9FRotxVdSrdN5HKNFzPCV
# ii+JnYvd4vF3/4xE1EOXzke4qI73cRcMG9jCxU0UEF3M68ReUwJxSmbUXFpODP7Z
# ypCKgI/AioioyfM47w9/dIhTwvTdLfaUwUP8p0XUaAtviFp9LJJjkMQq6JgJr6ju
# mzNVaGrhGeZariWOmzIU7Q3wC+4bvP/UTM16h7AAlkQYvZPLRY3UyvsP0fkTS/Os
# cHmc0dyLRg==
# SIG # End signature block
