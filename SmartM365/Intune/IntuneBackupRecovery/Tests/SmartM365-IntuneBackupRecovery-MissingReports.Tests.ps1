#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of three restore checks: the ids and the device group of a device preparation
    policy (type 23), and the release of an expedited quality update (type 9) or the version of a
    feature update profile (type 8) that Microsoft must still offer. Fictitious data only.

.VERSION
    1.0.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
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

Describe 'Feature update profile: version still offered by Microsoft (type 8)' {
    BeforeAll {
        function New-Feature([string]$Version, [string]$Description = '') { return [ordered]@{ id = 'c0000008-0000-4000-8000-00000000a008'; displayName = 'Contoso feature'; description = $Description; featureUpdateVersion = $Version; roleScopeTagIds = @('0') } }
        function New-Entry([string]$Id, [string]$Version, [string]$Kind = 'Feature') { return [ordered]@{ '@odata.type' = "#microsoft.graph.windows${Kind}UpdateCatalogItem"; id = $Id; displayName = $Version; version = $Version; releaseDateTime = '2025-09-30T00:00:00Z' } }
        $script:Versions = @((New-Entry 'v1' 'Windows 11, version 25H2'), (New-Entry 'v2' 'Windows 11, version 26H2'), (New-Entry 'q1' 'Windows 11, version 22H2' 'Quality'))
        function Get-CatalogRead($Result) { return @($Result.Reads | Where-Object { $_ -like '*windowsUpdateCatalogItems*' }).Count }
    }

    It 'plans <Expected>: <Case>' -ForEach @(
        @{ Case = 'version offered'; Version = 'Windows 11, version 25H2'; Expected = 'Create'; Text = '' }
        @{ Case = 'version withdrawn'; Version = 'Windows 11, version 21H2'; Expected = 'Blocked'; Text = '*no longer offers*Windows 11, version 21H2*' }
        @{ Case = 'name of a quality update'; Version = 'Windows 11, version 22H2'; Expected = 'Blocked'; Text = '*no longer offers*' }
        @{ Case = 'part of an offered name'; Version = '25H2'; Expected = 'Blocked'; Text = '*no longer offers*' }
        @{ Case = 'no version'; Version = ''; Expected = 'Blocked'; Text = '*has no version*' }
    ) {
        $result = Invoke-CheckRun -Key 'FeatureUpdateProfile' -Object (New-Feature $Version) -Release $script:Versions
        $result.Item.action | Should -Be $Expected
        if ($Text) { $result.Item.reasons -join ' ' | Should -BeLike $Text } else { @($result.Item.reasons) + @($result.Item.limitations) -join ' ' | Should -Not -Match 'offers' }
        @($result.Writes | Where-Object Method -eq 'POST').Count | Should -Be ([int]($Expected -eq 'Create'))
    }

    It 'never takes an update catalog that cannot be read for a version still offered: <Case>' -ForEach @(@{ Case = 'refused'; Code = 403; Items = $true }, @{ Case = 'no feature update'; Code = 0; Items = $false }) {
        $result = Invoke-CheckRun -Key 'FeatureUpdateProfile' -Object (New-Feature 'Windows 11, version 25H2') -Release $(if ($Items) { $script:Versions } else { @(New-Entry 'q1' 'x' 'Quality') }) -CatalogError $Code
        $result.Item.action | Should -Be 'Blocked'
        $result.Item.reasons -join ' ' | Should -BeLike '*cannot tell whether*'
        $result.Writes.Count | Should -Be 0
    }

    It 'updates a profile that already has a version no longer offered, and says it' {
        $result = Invoke-CheckRun -Key 'FeatureUpdateProfile' -Object (New-Feature 'Windows 11, version 21H2' 'new text') -Target @(New-Feature 'Windows 11, version 21H2' 'old text') -Release $script:Versions -Mode MissingAndUpdate
        $result.Item.action | Should -Be 'Update'
        $result.Item.notes -join ' ' | Should -BeLike '*no longer offers*already uses it*'
        @($result.Writes | Where-Object Method -eq 'PATCH').Count | Should -Be 1
    }

    It 'updates the same profile when the update catalog cannot be read' {
        (Invoke-CheckRun -Key 'FeatureUpdateProfile' -Object (New-Feature 'Windows 11, version 21H2' 'new text') -Target @(New-Feature 'Windows 11, version 21H2') -Release $script:Versions -Mode MissingAndUpdate -CatalogError 403).Item.action | Should -Be 'Update'
    }

    It 'blocks an update that would bring back a version no longer offered, and a copy' {
        $old = New-Feature 'Windows 11, version 21H2'
        $update = Invoke-CheckRun -Key 'FeatureUpdateProfile' -Object $old -Target @(New-Feature 'Windows 11, version 25H2') -Release $script:Versions -Mode MissingAndUpdate
        $update.Item.action | Should -Be 'Blocked'
        $update.Writes.Count | Should -Be 0
        (Invoke-CheckRun -Key 'FeatureUpdateProfile' -Object $old -Target @(New-Feature 'Windows 11, version 21H2') -Release $script:Versions -Mode Copy).Item.action | Should -Be 'Blocked'
    }

    It 'reads the update catalog once, and not at all for assignments only' {
        Get-CatalogRead (Invoke-CheckRun -Key 'FeatureUpdateProfile' -Object (New-Feature 'Windows 11, version 25H2') -Release $script:Versions) | Should -Be 1
        $assign = Invoke-CheckRun -Key 'FeatureUpdateProfile' -Object (New-Feature 'Windows 11, version 21H2') -Target @(New-Feature 'Windows 11, version 25H2') -Release $script:Versions -Mode AssignmentsOnly
        $assign.Item.action | Should -Not -Be 'Blocked'
        Get-CatalogRead $assign | Should -Be 0
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBrN+DjEwIbvJ8j
# u1zVh6LoFRdsSSTBpFFfVcUKot558qCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINM067Umq+bQ3dv1jMZO2n7JnsgH7th/ZkVEa7qzkWluMA0GCSqG
# SIb3DQEBAQUABIIBgAe00/xnexm+oZvjz7TK+RWkWCjoQntYcvzy28LKSPLfPMnF
# G4hPH4RJqbaSGIGRpQGVxmttlmenUMxZd/Zp2O5F2+GnCA8fU1Rk1j46h23tJ03e
# YqJkSS5YHRI9JCsv1dYNd4AXuhe11ORSJZqSMxYhkqNZnbRY8Fb59khdHPrW+WcW
# fuzvCaZtNB9ryw2yDx4f7UOLW1AiCxQdw9IP2zhBxKDOR7n2Xf2IlVlVV3So9YO1
# 48Hp+6hq57xAxsI+8uKPUlaOCY9sqhhWOMpfySgItpMWCBTrzy4NFhlZbFLve+om
# Py2oyjHi6fdziuux42pEnMvMjqEUTiVyKw1oZUGtfpIyYazs0Rr59/yKwbizmU84
# HMHxaTla5gZWl3dOk4bkRcCIcYsZv0uGe2QGlxBsbDvQ3Xa6D04vOKDHX20SOzZu
# z0tnJdmpOFfQ6csfZ+X56EGqDmupdKtqzwWrB09SBs85h2l10saGIfs6D95JXrCX
# ey2xD1HPOUTy5FgHQaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjUxNDM2
# NTZaMC8GCSqGSIb3DQEJBDEiBCBK64mSn1gyVfaozHNgKXl5+SV6efCOwu5skpig
# 1+KLmzANBgkqhkiG9w0BAQEFAASCAgAMeAkiVQSECa6pl2znE//tORb6ZvnyXTMf
# GvQD+gOvOr68rD4RWCj1M4QHFmwKxbc3bAmxkO6XNONMqyz7OsHY7m1xqViE7eiY
# fDN0+1f56XsEfRKtAhX0ZvOJ49Rg+Au0RBfTtb8a1eNpNGlutzWs9qJycE6gY6qA
# 9GPubZIsuc4qgijmle5/5H7GsAsTEjQi2HHAnKSTH7XzXE7GXmfv19Xj82XeutHp
# p+Hx6C+awtGMNTnzvtD2ORk29tRVo8qdl0PmU3zxXRwyMrSFWOj3J5a6cYB1azTQ
# FFcIrfdyjm+e7KiPXlkAXPJdTJsExWOYO+0CqSNHBbfeyqeVd+85CcdzKY/wXgbq
# OOq0/yByH7oqtoxkeF1fwlihMaDMz2CPFtx/5IZ1ZblOHINhCx2oSytNhkKoWmBy
# 3vfWolKEB/PncX3NLF82HvGo5HzvuUI6QLeszCBUKNLXbclkdd9zpdGNnLoAd++Q
# OBzR+qs3RUuNgb8Jz1oj0qP/q7qOe6KxN8xQYt+QeEH5hpJYtETsDyfPDbDAZc1g
# c8tbaINDs6Vp/n5lt6Am5hr6X8Vqvo/51tfmYyOXFHsLO7z8tQ4leWs5uy7aNJKC
# k/ORu19F/CZGOoG4RIWQm6R/EgwGTGVDnARsPwgve0Lar7hzdyMSNCYo7x48q20b
# 7g0Oxc02NA==
# SIG # End signature block
