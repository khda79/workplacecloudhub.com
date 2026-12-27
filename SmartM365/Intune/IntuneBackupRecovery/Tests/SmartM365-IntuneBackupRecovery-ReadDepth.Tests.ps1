#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Non-regression tests of two defects found by global-run9 on the test tenant (2026-12-21):
    1. Administrative templates: Graph refuses a nested $expand on the definitionValues collection
       (HTTP 400, depth 1 at most); the presentation values are read per definition value.
    2. Device configurations and update rings: Graph returns intent apply on every assignment; the
       synthetic backups of the global campaign must carry it, or the logical keys never match.
    No network request is sent.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1', 'Tools\GlobalCampaign\SmartM365.IntuneBackupRecovery.GlobalCampaign.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:CatalogPath = Get-IbrTestCatalogPath
    $script:Catalog = Import-IbrCatalog -Path $script:CatalogPath -KnownAdapters (Get-IbrAdapterName)
    $script:Admx = @($script:Catalog.types | Where-Object key -eq 'AdministrativeTemplate')[0]
    $script:AdmxId = '6f000001-8e9f-4a0b-b1c2-d3e4f5a6b701'
}

AfterAll {
    Set-IbrGraphTransport -Transport $null
}

Describe 'Administrative templates: definition values read at depth 1' {
    It 'reads the definition values with their definition, then the presentation values of each value with their presentation' {
        $child = @($script:Admx.children)[0]
        $child.name | Should -Be 'definitionValues'
        $child.path | Should -Be 'definitionValues?$expand=definition($select=id,classType,displayName,categoryPath)'
        @($child.perItem).Count | Should -Be 1
        $child.perItem[0].name | Should -Be 'presentationValues'
        $child.perItem[0].path | Should -Be 'presentationValues?$expand=presentation'
    }

    It 'refuses a child path that nests an $expand, in the child or in its per-value read' {
        $document = Get-Content -LiteralPath $script:CatalogPath -Raw | ConvertFrom-Json -AsHashtable
        $type = @($document.types | Where-Object { $_.key -eq 'AdministrativeTemplate' })[0]
        $type.children[0].path = 'definitionValues?$expand=definition,presentationValues($expand=presentation)'
        $bad = Join-Path $TestDrive 'catalog-nested.json'
        Set-Content -LiteralPath $bad -Value (ConvertTo-Json $document -Depth 30) -Encoding utf8NoBOM
        { Import-IbrCatalog -Path $bad -KnownAdapters (Get-IbrAdapterName) } | Should -Throw '*nests an $expand*'
        $type.children[0].path = 'definitionValues'
        $type.children[0].perItem = @(@{ name = 'presentationValues'; path = 'presentationValues?$expand=presentation($expand=x)' })
        Set-Content -LiteralPath $bad -Value (ConvertTo-Json $document -Depth 30) -Encoding utf8NoBOM
        { Import-IbrCatalog -Path $bad -KnownAdapters (Get-IbrAdapterName) } | Should -Throw '*nests an $expand*'
    }

    It 'the fake tenant refuses a nested $expand on a child collection, as Graph does' {
        Initialize-IbrFakeWritableGraph
        { Invoke-IbrGraphRequest -Method GET -Uri "/deviceManagement/groupPolicyConfigurations/$($script:AdmxId)/definitionValues?`$expand=definition,presentationValues(`$expand=presentation)" -Api beta -Step 'nested' -MaxRetries 0 } | Should -Throw '*too deep*'
    }

    It 'backs up a definition value with its definition and its presentation values, the presentation id included' {
        Initialize-IbrFakeWritableGraph
        $backup = (Invoke-IbrBackup -Catalog $script:Catalog -Types @($script:Admx) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64' -Timestamp ([datetime]::new(2026, 12, 21, 9, 0, 0, [DateTimeKind]::Utc))).Path
        $file = @(Get-ChildItem -LiteralPath (Join-Path $backup 'AdministrativeTemplate') -Filter '*.json' | Where-Object { $_.Name -notlike '*.assignments.json' })[0]
        $object = (Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json).object
        @($object.definitionValues).Count | Should -Be 1
        $object.definitionValues[0].definition.id | Should -Be 'd3f00001-9fa0-4b1c-82d3-e4f5a6b7c801'
        @($object.definitionValues[0].presentationValues).Count | Should -Be 1
        $object.definitionValues[0].presentationValues[0].presentation.id | Should -Be 'pr000001-0000-4000-8000-0000000000f1'
        $valueId = [string]$object.definitionValues[0].id
        $requests = @($script:IbrFakeStore.Requests)
        @($requests | Where-Object { $_ -like '*definitionValues*($expand=*' }).Count | Should -Be 0
        @($requests | Where-Object { $_ -like "GET beta /deviceManagement/groupPolicyConfigurations/$($script:AdmxId)/definitionValues/$valueId/presentationValues*" }).Count | Should -Be 1
    }

    It 'reads the restored target the same way: validation Verified, no nested $expand sent' {
        Initialize-IbrFakeWritableGraph
        $state = Get-IbrTargetObjectState -Type $script:Admx -EndpointPath '/deviceManagement/groupPolicyConfigurations' -TargetId $script:AdmxId
        $state.Body.definitionValues[0].presentationValues[0].presentation.id | Should -Be 'pr000001-0000-4000-8000-0000000000f1'
        @($script:IbrFakeStore.Requests | Where-Object { $_ -match '\(\$expand=' -and $_ -like '*definitionValues*' }).Count | Should -Be 0
    }

    It 'reads a template without definition value with one request and no per-value read' {
        Initialize-IbrFakeWritableGraph -Mutate { param($store) $list = Get-IbrFakeChildList -ItemKey "beta /deviceManagement/groupPolicyConfigurations/$($script:AdmxId)" -Suffix 'definitionValues'; if ($null -ne $list) { $list.Clear() } }
        $state = Get-IbrTargetObjectState -Type $script:Admx -EndpointPath '/deviceManagement/groupPolicyConfigurations' -TargetId $script:AdmxId
        @($state.Body.definitionValues).Count | Should -Be 0
        @($script:IbrFakeStore.Requests | Where-Object { $_ -like '*/presentationValues*' }).Count | Should -Be 0
    }
}

Describe 'Global campaign: assignment intent of device configurations and update rings' {
    It 'the synthetic assignments of types 3 and 7 carry intent apply, those of other types do not' {
        $definitions = @(Get-IbrGlobalTypeDefinition)
        foreach ($key in @('DeviceConfiguration', 'WindowsUpdateRing')) {
            $definition = @($definitions | Where-Object { $_.Key -eq $key })[0]
            $definition.AssignExtra['intent'] | Should -Be 'apply'
        }
        foreach ($key in @('SettingsCatalogPolicy', 'CompliancePolicy', 'FeatureUpdateProfile')) {
            $definition = @($definitions | Where-Object { $_.Key -eq $key })[0]
            ($definition.ContainsKey('AssignExtra') -and $definition.AssignExtra.ContainsKey('intent')) | Should -BeFalse
        }
    }

    It 'a synthetic assignment of a device configuration has the logical key of the assignment Graph returns' {
        $module = Get-Module 'SmartM365.IntuneBackupRecovery.GlobalCampaign'
        & $module { $script:IbrGlobalPrereq = @{ Devices = '7f49825f-0000-4000-8000-000000000001'; Users = '7f49825f-0000-4000-8000-000000000002'; Exclusion = 'c47429b1-0000-4000-8000-000000000003'; Filter = 'ec4f4189-0000-4000-8000-000000000004' } }
        $synthetic = @(New-IbrGlobalAssignment -Variant 'G3' -ObjectId 'a1b2c3d4-0020-4000-8000-1b7e57000203' -Kind 'DeviceFilter' -Extra @{ intent = 'apply' }) | ForEach-Object { [pscustomobject]$_ }
        # Shape read on the test tenant (global-run8 and global-run9 backups): source, sourceId and intent apply.
        $returned = @(
            [pscustomobject]@{ id = 'x_1'; source = 'direct'; sourceId = 'x'; intent = 'apply'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; deviceAndAppManagementAssignmentFilterId = 'ec4f4189-0000-4000-8000-000000000004'; deviceAndAppManagementAssignmentFilterType = 'include'; groupId = '7f49825f-0000-4000-8000-000000000001' } }
            [pscustomobject]@{ id = 'x_2'; source = 'direct'; sourceId = 'x'; intent = 'apply'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none'; groupId = 'c47429b1-0000-4000-8000-000000000003' } }
        )
        $expectedKeys = @($synthetic | ForEach-Object { Get-IbrAssignmentKey -Assignment ([pscustomobject]@{ intent = $_.intent; target = [pscustomobject]$_.target }) } | Sort-Object)
        $returnedKeys = @($returned | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ } | Sort-Object)
        $expectedKeys | Should -Be $returnedKeys
        # Without the intent the keys never match: the cause of the global-run7 to global-run9 assignment failures.
        $withoutIntent = @($synthetic | ForEach-Object { Get-IbrAssignmentKey -Assignment ([pscustomobject]@{ target = [pscustomobject]$_.target }) } | Sort-Object)
        @(Compare-Object $withoutIntent $returnedKeys).Count | Should -Be 4
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA9hxd+9spI+7YG
# 4tZsF4c5pDGtuzcwj8NmuELCMAW97KCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIBB+gtRa6sIkcfg5Bl3XBgx8uliEM+uQ29HhYi7pj3RDMA0GCSqG
# SIb3DQEBAQUABIIBgE+vruVJCBwj4zw6h4eDtHv2NVpuAfpZFShBdtWjhKyqWfCx
# zyFEghermjJrUzu9GsjifzLsV75BDfyNxajc3soVaikW8KxRu3Nx2kde9NZj8s3s
# aEb3CH/k7Rs5TT5Ti0C075oY0nt59tTYUdDragYT+Vr3EvAXFoSfLEoQ3HxjJ18U
# rlFS6s4Tbwzn6e7PvQWneetF1q2DT9YQEk6zN4DdikT+Fe3hPMM1HE87dIkro7rt
# LGuJHwKQFxa1UAeMr16wl6PMjpEVGJCuX4GK2/dR4lpxkxCUuT+V5Gwcxpu/FC4F
# AGy8ekRBzlKNJ12WjIStLDMtylzF+soOPitrESqm2B2+VKd3ZwgyN7yTRdxdC6xW
# xgiwSOXb+1uhzpnBVaz+9fHabE2G7i3+OypkCA9Tc7OKD4Pdq0mVGuNE0mF8X9vp
# qFxG02vL5nU+r1/21q1KYq5jkgt5Ew0bt2oO++5tkPDlwYFUAV2rcBKNX3UPfHyc
# acnE7U4pIO9zq9gIZaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTRaMC8GCSqGSIb3DQEJBDEiBCCiDAeUC7g8YLRxJk7+9SI2kNlWPAJ47AVasWAB
# LR5snjANBgkqhkiG9w0BAQEFAASCAgBZokVM0KXjJtJO1Ckix3bscrPeGy0U9lr6
# fBmyN3som6vVKLr/5Q6EIGSPWHhvTMusfPnM5tv4IczrlcCWnxiLj41f+knC17PI
# WpsvJ8CN+B818nitZokNSd1/uUP2aGNQ7LPVzcm1Fm2/VkJqULMfqyiJOGD1mb6y
# 4dVhCv/GhDvdAmnvH5871uH4RMuhiYOqDYUu1uhGPCgPlsgPuU9dJ41ZfEJmeOS2
# JUU+x36n6YdP4tmboop5GnM7V9ZWBzOUhPhMSUpKJJlFk1//lbFh1I8uY/bzcnJN
# Veq3venc0LgtNYJNpQbamBTGd+xy5KRahrFOPU/W4hRWv7OyNNSMQ8jWd+kWZg2f
# Tz2y2N/u2oaEfgYhRkcpa0ISF8mREEc3u3SVUI279pilpBa/UX1F6UpxG7BqfRKa
# +H66XHZL6BQHYXtuOplk5CCYKVis93u6N15+2PeqNmOBS4laYyWG/boafBx12ou8
# F9BgeFFeIDaZbNwOve+3rpk/9zVkiTyxsxUZ23xkYUevF/1dApjJbVKmC0ai7qA1
# HFQC2F69MF2ZEnab8n9Lv+sM7cBe3yQBo5P6Iq9bKqC8oPplEn8+UtzVvfmYoL/r
# 8Ghw6GjQfqN2l9sP3pF8CH1uw8IWfe53eClF1EHfbR/N6aMNO3CbKxkv5fRP2PNC
# cjCVCHpZYw==
# SIG # End signature block
