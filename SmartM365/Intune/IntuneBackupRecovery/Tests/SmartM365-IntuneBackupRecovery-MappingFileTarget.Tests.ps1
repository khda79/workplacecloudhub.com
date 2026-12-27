#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the object chosen in a mapping file (method Manual) when the list of the
    target does not show it yet: Intune lists lag behind a creation, so the object is read by its
    id. Found: it is the target. Not found: Missing, as before. Not readable or of another type:
    Unconfirmed, and the plan never creates a second object. No network request is sent.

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
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:Collection = '/deviceManagement/deviceComplianceScripts'

    function New-MtScript([string]$Name, [string[]]$Tag = @('0')) {
        $body = @{ displayName = $Name; description = 'Fictitious'; publisher = 'Contoso'; runAsAccount = 'system'; enforceSignatureCheck = $false; runAs32Bit = $false; roleScopeTagIds = $Tag; detectionScriptContent = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('return 1')) }
        return [string](Invoke-IbrGraphRequest -Method POST -Uri $script:Collection -Body $body).id
    }
    function New-MtBackup([string]$Tenant, [string[]]$Key = @('DeviceComplianceScript')) {
        $root = Join-Path $TestDrive ('backup-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
        return Import-IbrRestoreSource -Path (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog -Key $Key) -BackupRoot $root -TenantId $Tenant).Path -Catalog $script:Catalog
    }
    function New-MtFile([string]$Kind, [string]$SourceId, [string]$TargetId) { [pscustomobject]@{ entries = @([pscustomobject]@{ kind = $Kind; sourceId = $SourceId; targetId = $TargetId }) } }
    function New-MtPlan($Source, $File, [string]$Mode = 'MissingAndUpdate', [string]$Tenant = $script:TargetTenant, [string[]]$Include = @('DeviceComplianceScript')) {
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog -Key @('DeviceComplianceScript', 'ScopeTag'))
        $map = New-IbrReferenceMap -Source $Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $Tenant -MappingFile $File -RunRoot (Join-Path $TestDrive ('runs-' + [guid]::NewGuid().ToString('N')))
        # The plan marks an object to create as PendingCreate: the results of the lookup are kept apart.
        $matched = @{}
        foreach ($key in @($map.Entries.Keys)) { $matched[$key] = $map.Entries[$key].PSObject.Copy() }
        $plan = New-IbrRestorePlan -Source $Source -Catalog $script:Catalog -Map $map -Mode $Mode -IncludeType $Include -TargetEnvironment Test
        return [pscustomobject]@{ Map = $map; Matched = $matched; Plan = $plan; Item = @($plan.items | Where-Object typeKey -eq 'DeviceComplianceScript')[0] }
    }
    function Get-MtEntry($Planned, [string]$Kind, [string]$Id) { $Planned.Matched['{0}|{1}' -f $Kind, $Id] }
}

AfterAll { Clear-IbrFakeGraph }

Describe 'The object chosen in the mapping file, not yet in the list of the target' {
    BeforeEach {
        Initialize-IbrFakeWritableGraph -Empty
        $script:SourceId = New-MtScript 'Contoso new name'
        $script:Source = New-MtBackup $script:SourceTenant
        Initialize-IbrFakeWritableGraph -Empty
        $script:TargetId = New-MtScript 'Contoso old name'
        $script:IbrFakeStore.Writes.Clear()
        $script:File = New-MtFile 'DeviceComplianceScript' $script:SourceId $script:TargetId
        $script:ItemRequest = 'GET beta {0}/{1}' -f $script:Collection, $script:TargetId
    }

    It 'is updated, never created a second time' {
        [void]$script:IbrFakeStore.HiddenFromList.Add($script:TargetId)
        $planned = New-MtPlan $script:Source $script:File
        $planned.Item.action | Should -Be 'Update' -Because (@($planned.Item.reasons) -join ' ')
        $planned.Item.targetId | Should -Be $script:TargetId
        $entry = Get-MtEntry $planned 'DeviceComplianceScript' $script:SourceId
        $entry.status | Should -Be 'Mapped'
        $entry.method | Should -Be 'Manual'
        $entry.targetName | Should -Be 'Contoso old name'
        $entry.reason | Should -BeLike '*mapping file*read by its id*'
        [void](Invoke-IbrRestorePlan -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunRoot (Join-Path $TestDrive 'runs') -Confirm:$false)
        @($script:IbrFakeStore.Writes | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) | Should -Be @('PATCH {0}/{1}' -f $script:Collection, $script:TargetId)
        [string](Invoke-IbrGraphRequest -Method GET -Uri ('{0}/{1}' -f $script:Collection, $script:TargetId)).displayName | Should -Be 'Contoso new name'
    }

    It 'is left as it is by a restore of the missing objects' {
        [void]$script:IbrFakeStore.HiddenFromList.Add($script:TargetId)
        (New-MtPlan $script:Source $script:File 'MissingOnly').Item.action | Should -Be 'Skip'
    }

    It 'is found the same way in the same tenant' {
        [void]$script:IbrFakeStore.HiddenFromList.Add($script:TargetId)
        $planned = New-MtPlan $script:Source $script:File 'MissingAndUpdate' $script:SourceTenant
        $planned.Item.action | Should -Be 'Update'
        $planned.Item.targetId | Should -Be $script:TargetId
    }

    It 'blocks the object when its read by id answers HTTP <Status>' -ForEach @(@{ Status = 400 }, @{ Status = 403 }, @{ Status = 500 }) {
        [void]$script:IbrFakeStore.HiddenFromList.Add($script:TargetId)
        $script:IbrFakeStore.Errors[$script:ItemRequest] = $Status
        $planned = New-MtPlan $script:Source $script:File
        $planned.Item.action | Should -Be 'Blocked' -Because 'the object may exist: a creation could make a second one'
        @($planned.Item.reasons) -join ' ' | Should -BeLike '*mapping file*read by id failed*'
        @($planned.Item.reasons) -join ' ' | Should -Not -BeLike '*earlier restore*'
        (Get-MtEntry $planned 'DeviceComplianceScript' $script:SourceId).status | Should -Be 'Unconfirmed'
    }

    It 'stays missing when it does not exist: neither in the list nor by its id' {
        $file = New-MtFile 'DeviceComplianceScript' $script:SourceId '00000000-0000-4000-8000-00000000dead'
        $planned = New-MtPlan $script:Source $file
        $planned.Item.action | Should -Be 'Create'
        $entry = Get-MtEntry $planned 'DeviceComplianceScript' $script:SourceId
        $entry.status | Should -Be 'Missing'
        $entry.reason | Should -BeLike '*mapping file does not exist in the target*'
    }

    It 'is not read by its id when the list shows it' {
        $script:IbrFakeStore.Requests.Clear()
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog -Key 'DeviceComplianceScript')
        $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant -MappingFile $script:File
        (Get-IbrMapEntry -Map $map -Kind 'DeviceComplianceScript' -Id $script:SourceId).status | Should -Be 'Mapped'
        @($script:IbrFakeStore.Requests | Where-Object { $_ -like "*$($script:TargetId)*" }).Count | Should -Be 0
    }

    It 'never leaves the collection of the type, whatever the id written in the file' {
        $file = New-MtFile 'DeviceComplianceScript' $script:SourceId '../roleScopeTags/0'
        $script:IbrFakeStore.Requests.Clear()
        $planned = New-MtPlan $script:Source $file
        $planned.Item.action | Should -Not -Be 'Update'
        @($script:IbrFakeStore.Requests | Where-Object { $_ -match 'roleScopeTags/0' -and $_ -notmatch 'deviceComplianceScripts' }).Count | Should -Be 0
    }
}

Describe 'A scope tag chosen in the mapping file, not yet in the list of the target' {
    BeforeEach {
        Initialize-IbrFakeWritableGraph -Empty
        $script:SourceTag = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/roleScopeTags' -Body @{ displayName = 'Contoso source tag'; description = ''; isBuiltIn = $false }).id
        $script:SourceId = New-MtScript 'Contoso script' @('0', $script:SourceTag)
        $script:Source = New-MtBackup $script:SourceTenant
        Initialize-IbrFakeWritableGraph -Empty
        $script:TargetTag = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/roleScopeTags' -Body @{ displayName = 'Contoso target tag'; description = ''; isBuiltIn = $false }).id
        [void]$script:IbrFakeStore.HiddenFromList.Add($script:TargetTag)
        $script:File = New-MtFile 'ScopeTag' $script:SourceTag $script:TargetTag
    }

    It 'is used by the object that refers to it' {
        $planned = New-MtPlan $script:Source $script:File
        $planned.Item.action | Should -Be 'Create' -Because (@($planned.Item.reasons) -join ' ')
        Resolve-IbrMappedId -Map $planned.Map -Kind 'ScopeTag' -Id $script:SourceTag | Should -Be $script:TargetTag
    }

    It 'blocks the object that refers to it when it cannot be read' {
        $script:IbrFakeStore.Errors['GET beta /deviceManagement/roleScopeTags/' + $script:TargetTag] = 500
        (New-MtPlan $script:Source $script:File).Item.action | Should -Be 'Blocked'
    }
}

Describe 'A policy chosen in the mapping file that is not of the type of the backup' {
    It 'is never taken as the target' {
        # Compliance and endpoint security policies share one collection: only the template family tells them apart.
        $key = 'SettingsCatalogPolicy'
        Initialize-IbrFakeWritableGraph -Empty
        $policy = { param($Name, $Family) @{ name = $Name; description = ''; platforms = 'windows10'; technologies = 'mdm'; roleScopeTagIds = @('0'); templateReference = @{ templateId = ''; templateFamily = $Family }; settings = @() } }
        $sourceId = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/configurationPolicies' -Body (& $policy 'Contoso catalog' 'none')).id
        $source = New-MtBackup $script:SourceTenant @($key)
        Initialize-IbrFakeWritableGraph -Empty
        $other = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/configurationPolicies' -Body (& $policy 'Contoso antivirus' 'endpointSecurityAntivirus')).id
        $kind = [string]@($script:Catalog.types | Where-Object key -eq $key)[0].referenceKind
        $types = @(Select-IbrCatalogType -Catalog $script:Catalog -Key @($key))
        $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types $types) -TargetTenantId $script:TargetTenant -MappingFile (New-MtFile $kind $sourceId $other)
        $entry = Get-IbrMapEntry -Map $map -Kind $kind -Id $sourceId
        $entry.status | Should -Be 'Unconfirmed'
        $entry.reason | Should -BeLike '*not of the expected type*'
        (New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode MissingAndUpdate -IncludeType $key -TargetEnvironment Test).items[0].action | Should -Be 'Blocked'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAWMEBHHdmeVhB7
# qijhh/DT7VifVKyL6+d4ZO2f7hdKfKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDn+aF/7DV/36Mgei4OSpuhqnvK/qW3tdFE6VOe14iJaMA0GCSqG
# SIb3DQEBAQUABIIBgIgOEYenErY7YLi9QwTBSuNYV+crTvz4Z54fY72WoLOUdov9
# JdHQy1z4y2q29vDbFPwvVCiW22aVBcL+4BxCstnynmCXlZvg4mTGOn2W+UFwiKVQ
# S3IXlRINbgIBdHzqgjEyEHFr+71dq4rYtbzt+qQH90Z3rm2uD9cQN80+Ae83CrBJ
# vPkedBhZBWThieqszXj/N9waXtbdltSJjNNZ46cQYnmVQohZzt4VYbpng4/gBv4Q
# W2ONv77r1quzF+I0WYoBGBkasXBA3J4SfXxcG2N87p7l7fNVQZCUf4eTS87tawSi
# gPn4jI9v8eeiRhzEz9u31tFH5PjIz7EQsAIP2JRpEmd99r6rJVdDI6feeqvZ8+ra
# AVrg37PlFqi84VK6Ad/doEBZ9xihH/jNxZGN4/B4c8SgHLKreo3kWd8+d24mcrae
# isPT9pfa3szm+TcR9qSqMi6YhFUhq8jGw3NtF1oVz7B8NeD5SXne5zvnJyC0Fcfa
# FeunIyjHl/5MJO71AaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MjhaMC8GCSqGSIb3DQEJBDEiBCCNoGM1QKYdzVwvx5wIcyugA2CUHiisTR7PLb9B
# zHEK9zANBgkqhkiG9w0BAQEFAASCAgBCiXVftO1BXHIVPQwA+4b0pKBvmCsKEN7t
# xEZFHOhfa+c7o58eLzAP7Fydz+IEVKETXPblx7pv7+7g55p9kUg619xH3ZdZfALv
# E0IZCOPsw2dthvJT+8nqaRJITj5OQQHINFLCYr6AEzfFOtZA7NpY9LlPBjlon1WQ
# jkONBjYKkp0AAT6iv8qZjWpeXuwRiKdy2r5DdVE3YjU3w7uG7/tBXe09Vf9ADats
# IJ4fiD15MlxFocX8fqxU4CHZzY4qvxiNZ+EhOog12hivhXv0DC6lLN+2gbKAhSmi
# /JaxnB/ZFk78LAQXCu8QGrKRoZDiPIww/ob6ufub56dCqmY1MD3/YWECw9W5MV0r
# EXiHaJtkXX4NEGPJKj+vtFzslZr5+34h/j2s2iQv5xLpVcwgiWoBUrDSKNEfdpCN
# VnO+xvkSVR4rEZIW2IoQls/i/NaQJjgH107P9AoKHT094zdPEyaeW/98ISjJksio
# F1tqBTaukSCHzRElmOX7r2+qJ2qXaDKB5L2Y3KKFHgqr9ODCdSjcvsoLD77YH5LF
# r2pkC5OJGn2ec7cIwhFTbJUJplrVqG3dl8HU88J2CoxBx1m+qbsOtQAKFs1zoqW8
# c6qHeVMk6Lhv4uQialpa2SQEXZ1ffyx7pSe4Z1UMbsscl2DXyq6bkyNwuzO0io+R
# Xb/PtR/HOA==
# SIG # End signature block
