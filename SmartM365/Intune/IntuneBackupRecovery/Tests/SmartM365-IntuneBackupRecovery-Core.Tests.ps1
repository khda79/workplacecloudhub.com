#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for SmartM365.IntuneBackupRecovery.Core.psm1.

.VERSION
    0.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
}

Describe 'Object paths' {
    BeforeAll {
        $script:Sample = ConvertFrom-IbrJson -Json '{"@odata.type":"#microsoft.graph.x","id":"1","roleScopeTagIds":["0","1"],"rules":[{"actions":[{"id":"a"},{"id":"b"}]},{"actions":[{"id":"c"}]}],"empty":null}'
    }

    It 'keeps @odata.type as one segment' {
        $segments = @(Split-IbrObjectPath -Path '@odata.type')
        $segments.Count | Should -Be 1
        (Get-IbrPropertyText -InputObject $script:Sample -Path '@odata.type') | Should -Be '#microsoft.graph.x'
    }

    It 'returns concrete paths for nested arrays' {
        $values = @(Get-IbrPathValue -InputObject $script:Sample -Path 'rules[].actions[].id')
        ($values | ForEach-Object Value) | Should -Be @('a', 'b', 'c')
        $values[2].Path | Should -Be 'rules[1].actions[0].id'
    }

    It 'returns array elements for a terminal [] segment' {
        (@(Get-IbrPathValue -InputObject $script:Sample -Path 'roleScopeTagIds[]') | ForEach-Object Value) | Should -Be @('0', '1')
    }

    It 'returns nothing for a missing property and the null value for an existing null' {
        @(Get-IbrPathValue -InputObject $script:Sample -Path 'missing.child').Count | Should -Be 0
        $null = @(Get-IbrPathValue -InputObject $script:Sample -Path 'empty')
        @(Get-IbrPathValue -InputObject $script:Sample -Path 'empty').Count | Should -Be 1
    }

    It 'uses displayName, then name, then id as display name' {
        Get-IbrObjectDisplayName -InputObject (ConvertFrom-IbrJson '{"id":"x","name":"Policy"}') | Should -Be 'Policy'
        Get-IbrObjectDisplayName -InputObject (ConvertFrom-IbrJson '{"id":"x"}') | Should -Be 'x'
    }
}

Describe 'JSON fidelity' {
    It 'keeps ISO timestamps exactly as received' {
        $json = '{"lastModifiedDateTime":"2026-11-02T08:15:30.1234567Z","other":"2026-01-01T00:00:00+02:00"}'
        $object = ConvertFrom-IbrJson -Json $json
        $object.lastModifiedDateTime | Should -BeOfType [string]
        $object.lastModifiedDateTime | Should -Be '2026-11-02T08:15:30.1234567Z'
        (ConvertTo-IbrJson -InputObject $object -Compress) | Should -Be $json
    }

    It 'writes UTF-8 without BOM and no temporary file remains' {
        $path = Join-Path $TestDrive 'out.json'
        Save-IbrJsonFile -Path $path -InputObject ([pscustomobject]@{ name = 'Contoso' }) -Confirm:$false
        $bytes = [IO.File]::ReadAllBytes($path)
        $bytes[0] | Should -Not -Be 0xEF
        Test-Path ($path + '.tmp') | Should -BeFalse
        (Read-IbrJsonFile -Path $path).name | Should -Be 'Contoso'
    }
}

Describe 'File names' {
    It 'removes invalid characters and accents and limits the length' {
        $accented = 'Politique: S{0}curit{0} / Wi-Fi *test*' -f [char]0x00E9
        Get-IbrSafeFileName -Name $accented | Should -Be 'Politique_Securite_Wi-Fi_test'
        (Get-IbrSafeFileName -Name ('x' * 100) -MaxLength 20).Length | Should -Be 20
        Get-IbrSafeFileName -Name '' | Should -Be 'unnamed'
        Get-IbrSafeFileName -Name 'CON' | Should -Be '_CON'
    }

    It 'detects a path inside a parent folder' {
        Test-IbrPathInside -Path 'C:\Tool\Backups' -Parent 'C:\Tool' | Should -BeTrue
        Test-IbrPathInside -Path 'C:\Tool' -Parent 'C:\Tool' | Should -BeTrue
        Test-IbrPathInside -Path 'C:\ToolBackups' -Parent 'C:\Tool' | Should -BeFalse
    }
}

Describe 'Configuration' {
    It 'creates the local file from the template, then adds missing keys without overwriting values' {
        $template = Join-Path $TestDrive 'template.json'
        $config = Join-Path $TestDrive 'config.json'
        Set-Content -LiteralPath $template -Value '{"Tenants":{"test":{"TenantId":"","Environment":"Test"}},"Backup":{"MaxFileNameLength":60}}'
        $first = Import-IbrConfiguration -ConfigPath $config -TemplatePath $template
        $first.Backup.MaxFileNameLength | Should -Be 60

        Set-Content -LiteralPath $config -Value '{"Tenants":{"lab":{"TenantId":"keep-me"}},"Backup":{"MaxFileNameLength":40}}'
        Set-Content -LiteralPath $template -Value '{"Tenants":{"test":{"TenantId":"","Environment":"Test","ClientId":""}},"Backup":{"MaxFileNameLength":60,"WriteContentFiles":true}}'
        $merged = Import-IbrConfiguration -ConfigPath $config -TemplatePath $template
        $merged.Backup.MaxFileNameLength | Should -Be 40
        $merged.Backup.WriteContentFiles | Should -BeTrue
        $merged.Tenants.lab.TenantId | Should -Be 'keep-me'
        $merged.Tenants.lab.Environment | Should -Be 'Test'
        $merged.Tenants.PSObject.Properties['test'] | Should -BeNullOrEmpty
    }
}

Describe 'Tenant profiles' {
    BeforeAll {
        function New-Config([hashtable]$Settings) { [pscustomobject]@{ Tenants = [pscustomobject]@{ lab = [pscustomobject]$Settings } } }
        $script:TenantGuid = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    }

    It 'accepts a delegated profile and keeps its environment' {
        $tenantProfile = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Environment = 'Test' }) -Tenant 'lab'
        $tenantProfile.Environment | Should -Be 'Test'
        $tenantProfile.TenantIdKind | Should -Be 'Guid'
    }

    It 'treats a profile without Environment as Production' {
        (Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated' }) -Tenant 'lab').Environment | Should -Be 'Production'
    }

    It 'rejects <Case>' -ForEach @(
        @{ Case = 'an empty TenantId'; Settings = @{ TenantId = ''; AuthMode = 'Delegated' } }
        @{ Case = 'a placeholder TenantId'; Settings = @{ TenantId = '00000000-0000-0000-0000-000000000000'; AuthMode = 'Delegated' } }
        @{ Case = 'a documentation domain'; Settings = @{ TenantId = 'contoso.onmicrosoft.com'; AuthMode = 'Delegated' } }
        @{ Case = 'an unknown AuthMode'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Secret' } }
        @{ Case = 'a certificate profile without thumbprint'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Certificate'; ClientId = '7c2e9b14-5a3d-4f8e-b6c1-0d9a8e7f6b53' } }
        @{ Case = 'Browser sign-in without ClientId'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; DelegatedSignIn = 'Browser' } }
        @{ Case = 'an unknown Environment'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; Environment = 'Lab' } }
    ) {
        { Get-IbrTenantProfile -Config (New-Config $Settings) -Tenant 'lab' } | Should -Throw '*Configuration error*'
    }
}

Describe 'Logging' {
    It 'prefixes every line with a timestamp and the level' {
        $lines = Format-IbrLogLines -Message "one`ntwo" -Level WARN -Timestamp ([datetime]'2026-12-18T10:11:12')
        $lines | Should -Be @('2026-12-18 10:11:12 [WARN] one', '2026-12-18 10:11:12 [WARN] two')
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBxAuS6YjAoHiv2
# JSVT69HYQfvDcwqWgo6Z8U+nM16wHKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDa6UhsxlpfGMjHyXE4vgkWtTD710eurajcrDAoGqcvPMA0GCSqG
# SIb3DQEBAQUABIIBgIgLI7A0UyjRPwkBeSN9YKzYquPPFQjaL/vFLAaOfTf5Q9oW
# etRnwmXfOO1DhVNEf+4X4iVOpj/CvegH2dQXZmX0zToHv4VZGvNKvyf/nB+dU+I8
# lfitJBwkmzj3F02ycVg9I4SV4JysEhDtMjGtXg1p9bQBvk/s4e1mCeyfV2p4dXxG
# Ph0LptQHS/S1YiITFWMWhrjMDEkI84e7zmt5jo1fBREhdzqiBds2jJ+Wxwl7CBqC
# zA70OB5ZjAbubi1dlkZu0/K3hRz5tHAPMfuCTufkbu9jx0EWGfEISVsSCPVCemyd
# WdbVjRo4++nxBHWHbtvz0dSLsEog+LrkpwsvIk55Lkqpr24nVbNwMSgHPatu5+kA
# ArAi6x5Gky75QPHkmrA9TxSdpNTU6ZJlGwHUeiLHUyBeQuKM9vTxwi38Q3M4DRHR
# ocfE/OQ9fzC4+xkYm5rc7nLb4aSyB0kvuA8BvDr2AU3eczLwX2i4fSpyNIAOaAey
# +5glE7vgg2abkhvz1aGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMTgwOTIx
# MzZaMC8GCSqGSIb3DQEJBDEiBCCLVXkJin1/3smObjt4zKhGQ3oazuU/tqHeKeha
# X3SKfTANBgkqhkiG9w0BAQEFAASCAgAG2fnrBh30eo2P+VwOoZ3ngCsoOBPtnUwD
# SWGLWapxETWNneG1Pzjve7ZNiECKw4q9loIo271XU+WrXBzSsWVyU8/IESo3mebA
# iDypUfS8G9K5YI1gmWZCunmCDVjzObBS6blVJvUNTR30Yl81/iMsbHTxrtFoEx7C
# 8UKcrrbbDukG9kEkWTEqsH7mhGFT2fp4l+FxkEVAZIRwhmuWOiaygUU6BSN45coH
# L25hXF6HwWoECig1cH8qH+R/4pLMPJHpXvUDaXyHkzF59Ii7JbCis7c9LzJGi0Le
# CzwVcWQZi7ERbsaPys7NMa5UpLCKGwXw+hNh8yUaFYoiRPJQ5JuWzjZkaPt6ZSD3
# yRTdf9SDdCm1gYSydjADxxUW69Q4Hrc5RHuyTkxBazaOcWc5KZFYctGiPNM/jv8K
# z3Mod3jeowNf+w0t/yUEcU43oqtT9y8Jz4Iw1IXIe15zkUREch1BOdgr9Q+hXHP5
# EX57izJcDgRXRX6f3Kuezap9rHH2tht7RGalKN3Alh6H6wNSQhzzwJw8IHp3iTGO
# mbbdCssYSNf7icPQpZcFUNWg/RSM7Qd2WzE00JELpfxJNRhV0m64+vUFhHbngnqZ
# h7U2auWBaNEQU+rDDMSU8Y3HSKG0gkZe3XqJhTCg3GZ5mGM2a9BNet4krIe2peLv
# 7VmEwLwZYA==
# SIG # End signature block
