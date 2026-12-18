#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the catalog: validation rules, consistency with COVERAGE-MATRIX.md,
    partitions, exclusions and flags.

.VERSION
    0.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Catalog.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Force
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

    It 'has the 32 types of the coverage matrix' {
        @($script:Catalog.types).Count | Should -Be 32
        (@($script:Catalog.types | ForEach-Object matrixId | Sort-Object)) | Should -Be (1..32)
    }

    It 'declares no validated support level in this version' {
        @($script:Catalog.types | Where-Object { $_.supportValidated -ne 'None' }) | Should -BeNullOrEmpty
    }

    It 'matches the summary table of COVERAGE-MATRIX.md (type id, adapter, target level)' {
        $matrix = Get-Content -LiteralPath (Join-Path $script:AppRoot 'COVERAGE-MATRIX.md')
        $rows = @($matrix | Where-Object { $_ -match '^\| (\d+) \| [^|]+ \| [^|]+ \| [^|]+ \| ([^|]+) \| ([^|]+) \| - \| Doc \|$' })
        $rows.Count | Should -Be 32
        foreach ($row in $rows) {
            $cells = @($row.Trim('|').Split('|') | ForEach-Object Trim)
            $type = $script:Catalog.types | Where-Object { $_.matrixId -eq [int]$cells[0] }
            $type | Should -Not -BeNullOrEmpty
            $cells[4] | Should -BeLike ($type.adapter + '*') -Because "matrix row $($cells[0]) adapter"
            $cells[5] | Should -BeLike ($type.supportTarget + '*') -Because "matrix row $($cells[0]) target level"
        }
    }

    It 'keeps apps with content and store-synced apps export only' {
        ($script:Catalog.types | Where-Object key -eq 'AppWithContent').supportTarget | Should -Be 'ExportOnly'
        ($script:Catalog.types | Where-Object key -eq 'AppStoreSynced').supportTarget | Should -Be 'ExportOnly'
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
        @{ Case = 'an unknown adapter'; Change = { param($c) $c.types[0].adapter = 'Nope' }; Expected = '*unknown adapter*' }
        @{ Case = 'a validated level without evidence'; Change = { param($c) $c.types[0].supportValidated = 'Full' }; Expected = '*requires validationEvidence*' }
        @{ Case = 'a validated level above the target'; Change = { param($c) $t = $c.types | Where-Object key -eq 'DeviceConfiguration'; $t.supportValidated = 'Full'; $t | Add-Member validationEvidence 'test' }; Expected = '*above supportTarget*' }
        @{ Case = 'an unknown reference kind'; Change = { param($c) $c.types[1].references[0].kind = 'Unknown' }; Expected = '*reference kind*' }
        @{ Case = 'a shared endpoint without partition'; Change = { param($c) ($c.types | Where-Object key -eq 'WindowsUpdateRing').PSObject.Properties.Remove('partition') }; Expected = '*needs a partition*' }
        @{ Case = 'an overlapping partition value'; Change = { param($c) ($c.types | Where-Object key -eq 'AppStoreSynced').partition.include += '#microsoft.graph.winGetApp' }; Expected = '*included by*' }
        @{ Case = 'an endpoint with a query'; Change = { param($c) $c.types[0].endpoints[0].path = '/deviceManagement/roleScopeTags?$top=1' }; Expected = '*contain no query*' }
        @{ Case = 'an invalid catalog version'; Change = { param($c) $c.catalogVersion = '1' }; Expected = '*catalogVersion*' }
    ) {
        $catalog = Get-BrokenCatalog
        & $Change $catalog
        $errors = @(Test-IbrCatalog -Catalog $catalog -KnownAdapters (Get-IbrAdapterName))
        ($errors -join "`n") | Should -BeLike $Expected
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
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAWgceEbwn7xW3u
# 8H4mhYtiIPjSW4AiQP1frsLVi8T5wqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIAYMYFEjrW2K4v0PqTZa0ZrnjvmRiiLiimFKcf1CZARhMA0GCSqG
# SIb3DQEBAQUABIIBgFbqHl9tBlXyv2dz57LOpPq7ZCgSvbZrba/eZeLg7kNzyX4d
# 4BaaB/L+e/EkH3NBtRtcxCJWNyHFA79f1hh22zUtuO5eUeOLUek3f0pSAdgl89lu
# xFLABE1xk0owcDa972Z/58ealWVy7sYyuuhVaDkd0KqSBdWl0+5cbZuW8xj64Exk
# VmMwhvaiu9TL7WO9jFGSsVjmgtDwVKRSKnKe+8m7q+0VEViV58C1sfmODOChcr8r
# ZrnFk+HH3fnjVrh3ow7PAWiitQ2HBIwC+yXbiQ3veVbAmNbLF7Mw3GjaIBQhlFlj
# 7jO8xIkSQYLzl4TDrDUJ6E2A92MBEym2xZy7qMgtciyck7LuhapAu52bxCLC1NK9
# VKvHptemtuBPr7XEPoEdcN0gbAwH72oZQ9H392e/F62bEUnpKZE3HgWtWlc2OJMo
# MwlY5vFTlRBOJDMSgqmV0u9Z0S264jxWZnDAP7EW7Yi4204eEt+o56vZ9P9//not
# OkRFz9+Msr9kV++fdqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMTgwOTIx
# MzZaMC8GCSqGSIb3DQEJBDEiBCCMm+F46ndQUOnJS/4ses2P9qKpEC4q8Z6nv0JJ
# pIi5RDANBgkqhkiG9w0BAQEFAASCAgB59n31FJQUJ2hKmysmqShevhdOJ2/TD/Cr
# ryv3ydDwoRwMfS++ECDm6Zuv/lfbEbi7cJeBr/Lpih7JlDlfhB1K1YPPteBWuUgW
# +z2/wLp+wfi513kVhJik5bs3iquFf2pf37zZwg2CEn6KaKP1bILhvuACwwZte6OQ
# 87u7PeZqu+pJG9dIWUW1SPBYVB97ztE0t94tmv3/JuWlaGLIQ687Bq3sKLSQSwUY
# a/uqWv3LkYbqe/d4fczEx5sdHgfuo0r8ZAjQVgNt+Mk3kZJdRABIjS9gCrpa1KZv
# z3jjyHQXhXWebMQXoHu2tgZO9enWvuIsXddRAT5809ci43Xeg2yvpmzQV10ULvjd
# OwQb6l5YVuKmjb/m+KYCwMNb7jMdE6A/7ce2npxIEYf/owgxhTbnxLatP/QPwA1u
# hRBhn3Cnyi45eenrMyfIm9wDXT5BctTeCGPTDJTQ1zLonjQrsvh2BlgTVvDVA/bc
# XZ3fTLDVtKDGJ7t0/AZNfOCkjuD9gbBNFysotUcvpcHtpIdiGEDSXLT2slp3/DR/
# WmAGAzYbyjQiWX6xt07GImzSUiob2G2tvsbveQKwgvM9maHs0cRN+p7pOS6iNFUc
# FeYJ78aNDsPy4N6ikMJGwiWxXf+Z+ZWLnfajXckiPvwX6+1HAqRvI5q6mZLX/x1k
# Y1ZogXAOZA==
# SIG # End signature block
