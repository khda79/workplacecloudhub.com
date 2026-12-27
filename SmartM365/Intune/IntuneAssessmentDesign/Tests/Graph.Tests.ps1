#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    function New-HttpError { param([int]$Status) $e = [InvalidOperationException]::new('secret value in the message'); $e.Data['StatusCode'] = $Status; return $e }
}
AfterAll { Set-IadGraphTransport -Transport $null; Set-IadGraphReadPath -Path @() }

Describe 'Requests' {
    BeforeEach { Clear-IadGraphJournal; Set-IadGraphReadPath -Path '/deviceManagement/intents' }
    It 'the reading function has no method and no body parameter' { $p = (Get-Command Invoke-IadGraphGet).Parameters.Keys; $p | Should -Not -Contain 'Method'; $p | Should -Not -Contain 'Body' }
    It 'refuses <Uri> before sending' -ForEach @(
        @{ Uri = 'https://example.com/beta/deviceManagement/intents' }, @{ Uri = 'http://graph.microsoft.com/beta/deviceManagement/intents' }, @{ Uri = 'https://graph.microsoft.com:8443/beta/deviceManagement/intents' }
        @{ Uri = 'https://user@graph.microsoft.com/beta/deviceManagement/intents' }, @{ Uri = '/deviceManagement/managedDevices' }, @{ Uri = '/deviceManagement/intentsOther' }, @{ Uri = '/deviceManagement/intents/../managedDevices' }
        @{ Uri = '/deviceManagement/intents/%2e%2e/managedDevices' }, @{ Uri = '/deviceManagement/intents/1/getOmaSettingPlainTextValue' }, @{ Uri = 'https://graph.microsoft.com/other/deviceManagement/intents' }
    ) { $script:sent = 0; Set-IadGraphTransport { $script:sent++; '{}' }; { Invoke-IadGraphGet -Path $Uri } | Should -Throw '*Nothing was sent*'; $sent | Should -Be 0; (Get-IadGraphJournal).Count | Should -Be 0 }
    It 'refuses everything without a list of paths' { Set-IadGraphReadPath -Path @(); Set-IadGraphTransport { '{}' }; { Invoke-IadGraphGet -Path '/deviceManagement/intents' } | Should -Throw }
    It 'reads every page and journals only GET, without query' {
        Set-IadGraphTransport { param($u) if ($u -match 'skip') { '{"value":[{"id":"3"}]}' } else { '{"value":[{"id":"1"},{"id":"2"}],"@odata.nextLink":"https://graph.microsoft.com/beta/deviceManagement/intents?$skip=2"}' } }
        (Get-IadGraphCollection -Path '/deviceManagement/intents').id | Should -Be '1', '2', '3'
        (Get-IadGraphJournal).method | Should -Be 'GET', 'GET'; (Get-IadGraphJournal).path | Should -Not -Match 'skip'
    }
    It 'an object that comes on two pages is kept once, in its last state' {
        Set-IadGraphTransport { param($u) if ($u -match 'skip') { '{"value":[{"id":"2","n":"new"},{"id":"3"}]}' } else { '{"value":[{"id":"1"},{"id":"2","n":"old"}],"@odata.nextLink":"https://graph.microsoft.com/beta/deviceManagement/intents?$skip=2"}' } }
        $read = Get-IadGraphCollection -Path '/deviceManagement/intents'; $read.id | Should -Be '1', '2', '3'; $read[1].n | Should -Be 'new'
    }
    It 'gives the sign-in option back after a program killed during a sign-in' {
        InModuleScope SmartM365.IntuneAssessmentDesign.Graph -Parameters @{ Mark = (Join-Path $TestDrive 'mark') } {
            $before = $script:WamMark; $script:given = 0
            function Set-MgGraphOption { param($DisableLoginByWAM) if (-not $DisableLoginByWAM) { $script:given++ } }
            function Disconnect-MgGraph { [CmdletBinding()] param() }
            try { $script:WamMark = $Mark; Disconnect-IadGraph; $given | Should -Be 0; [IO.File]::WriteAllText($Mark, ''); Disconnect-IadGraph; Disconnect-IadGraph; $given | Should -Be 1; Test-Path $Mark | Should -BeFalse }
            finally { $script:WamMark = $before }
        }
    }
    It 'refuses a next page on another server' { Set-IadGraphTransport { '{"value":[],"@odata.nextLink":"https://example.com/beta/deviceManagement/intents"}' }; { Get-IadGraphCollection -Path '/deviceManagement/intents' } | Should -Throw '*refused*' }
    It 'a success without content is an empty list, but not after a first page' { Set-IadGraphTransport { '' }; (Get-IadGraphCollection -Path '/deviceManagement/intents').Count | Should -Be 0; Set-IadGraphTransport { param($u) if ($u -match 'skip') { '' } else { '{"value":[],"@odata.nextLink":"https://graph.microsoft.com/beta/deviceManagement/intents?$skip=2"}' } }; { Get-IadGraphCollection -Path '/deviceManagement/intents' } | Should -Throw }
    It 'stops when a page comes twice' { Set-IadGraphTransport { '{"value":[],"@odata.nextLink":"https://graph.microsoft.com/beta/deviceManagement/intents?a"}' }; { Get-IadGraphCollection -Path '/deviceManagement/intents' } | Should -Throw '*twice*' }
    It 'retries 429, not 403, and never shows the message of Graph' {
        $script:n = 0; Set-IadGraphTransport { $script:n++; if ($script:n -lt 3) { throw (New-HttpError 429) }; '{"id":"1"}' } -SleepMultiplier 0
        (Invoke-IadGraphGet -Path '/deviceManagement/intents/1').id | Should -Be '1'; $script:n | Should -Be 3
        $script:n = 0; Set-IadGraphTransport { $script:n++; throw (New-HttpError 403) } -SleepMultiplier 0
        $e = $null; try { Invoke-IadGraphGet -Path '/deviceManagement/intents/1' } catch { $e = $_ }
        $script:n | Should -Be 1; Get-IadGraphStatus $e | Should -Be 403; $e.Exception.Message | Should -Not -Match 'secret value'
    }
}
Describe 'Rights' {
    It 'finds the rights that can write' { (Get-IadGraphWriteRight -Scope 'Group.Read.All', 'DeviceManagementApps.ReadWrite.All', 'DeviceManagementManagedDevices.PrivilegedOperations.All', 'Mail.Send').Count | Should -Be 3; (Get-IadGraphWriteRight -Scope 'Group.Read.All').Count | Should -Be 0; (Get-IadGraphWriteRight -Scope $null).Count | Should -Be 0 }
    It 'never asks for a write permission' { { Connect-IadGraph -TenantProfile ([pscustomobject]@{ Name = 'x' }) -Scope 'Group.ReadWrite.All' } | Should -Throw '*refused*' }
}
Describe 'Configuration' {
    BeforeEach { $config = Join-Path $TestDrive "$([guid]::NewGuid()).json"; $source = Join-Path $TestDrive 'source.json'; '{"Tenants":{"a":{"TenantId":"t","AuthMode":"Certificate","ClientId":"c","CertificateThumbprint":"x","Environment":"Test","Usage":"BackupAndRestore","AllowCertificateWrite":true},"b":{"TenantId":"t"}}}' | Set-Content $source }
    It 'is created without profile' { @((Get-IadConfiguration -Path $config).tenants.PSObject.Properties).Count | Should -Be 0 }
    It 'copies profiles once, without any write setting' {
        (Import-IadTenantProfile -SourcePath $source -Path $config) | Should -Be 'a', 'b'
        Get-Content $config -Raw | Should -Not -Match 'Usage|Write|source'
        Remove-Item $source; (Get-IadTenantProfile -Name a -Path $config).Environment | Should -Be 'Test'
    }
    It 'treats an unknown environment as production' { [void](Import-IadTenantProfile -SourcePath $source -Path $config -Name b); $p = Get-IadTenantProfile -Name b -Path $config; $p.Environment | Should -Be 'Production'; $p.RequireEncryption | Should -BeTrue }
    It 'a profile with an application also allows a person to sign in; the file is not changed' {
        [void](Import-IadTenantProfile -SourcePath $source -Path $config); $before = Get-Content $config -Raw
        $app = Get-IadTenantProfile -Name a -Path $config; $plain = Get-IadTenantProfile -Name b -Path $config
        Get-IadSignInChoice $app | Should -Be 'Certificate', 'InteractiveMicrosoft', 'Interactive'; Get-IadSignInChoice $plain | Should -Be 'InteractiveMicrosoft'
        (Get-IadSignInProfile $app).AuthMode | Should -Be 'Certificate'
        $person = Get-IadSignInProfile $app 'Interactive'; $person.AuthMode | Should -Be 'Delegated'; $person.ClientId | Should -Be 'c'
        $microsoft = Get-IadSignInProfile $app 'InteractiveMicrosoft'; $microsoft.AuthMode | Should -Be 'Delegated'; $microsoft.ClientId | Should -Be ''
        $app.AuthMode | Should -Be 'Certificate'; $app.ClientId | Should -Be 'c'; $microsoft.RequireEncryption | Should -Be $app.RequireEncryption
        { Get-IadSignInProfile $plain 'Certificate' } | Should -Throw '*does not allow*'; Get-Content $config -Raw | Should -BeExactly $before
    }
    It 'does not replace a profile without -Force' { [void](Import-IadTenantProfile -SourcePath $source -Path $config -Name a); (Import-IadTenantProfile -SourcePath $source -Path $config -Name a).Count | Should -Be 0 }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDnIS5oyqRG0OAj
# kGuhmsrSsEEbPdIW7+GzPJ4P+cCDrKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIG7/zC0M6WC82+MMP/DIhmfoyFF6kNvSdgdx3nj8hCriMA0GCSqG
# SIb3DQEBAQUABIIBgHq8d8H+aQFfTCxKTPq1/p/KqcdwJZUy2b+A19w4msobxry7
# 0GAiLSTrZCXjNlUxQ+3MCMtIEOzC1NIWNlkcZwsT8lbP0pv1k06orNPmvZiyERjQ
# DNt69LI+lQSInMTGYJUgfVKMcf++CO2FHHysmR+kThlHavB5GP2BBTi+P+jMYdUn
# x5EcJOaFZWzu1Es2ZkyoSEYBiE3+c7gfR+YT1kkBA6rGe5YoeqHdGu2nF6yk48gV
# VDNHJrEZIVTCjlzPOCxc5Vtet5f0VhVuDA7hGQdbtB4/azMTVVb4lupTV05+buNg
# oBInoyCVbqD7ZKzciJHrKp3OPzrncsFyBWYjg7X7it3jFNVVDKUMp+n/uyKlGCgR
# GRWKCTd9le9yatAr405QZEP+dDu0ZU2XKLjJHWLykoPdBxnizhNguQ05CnlemgNB
# AKnqnAHMPQFHnnQ8ucPwKWtdpnV67jnR//MAXcbnj+Nly25ObfhNInsXACFTJ+xy
# 44QEufTHdtpJ9fV2oaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxOTI5
# MDNaMC8GCSqGSIb3DQEJBDEiBCCqbOsL0mMLprcV6d3BrOk056cBTwuS/VEn1Cgr
# 84NWwzANBgkqhkiG9w0BAQEFAASCAgBQhYgR89Gygl6ozzRerdmzL9fhQ5B9weCo
# BS4BcKKeyVMmQHTl3iyvClTmgT/wtzRaK1JhUG11d0WGllMhz6Jp9dJhsrNCvIZm
# 1XvEBpI1APeReZxUR0gx1YUrToW/Z9vaR73GWcO64sVp6aSk8JV7Fi6c5eJnEMmm
# JCUz6FGzdeo13cVlTqjb26AF/dFmGUwxPd8IJYIqS/xvn5gooSs1J7YIyWXkwTKv
# qrlkfrvDm0TzXVyF8FeFrqMv1RKZ5QpAQgr/It4GndcYecuzxjg+Dncd7vjsR2Yb
# z6BVrQT/eYDZNCq34z/SK2g/Z1PxSdmWoHDDdtwttpjjgabjmtTyjEmZrDZPns3A
# 6KDN1lYC3mpzOiO6yPelmuA5gsIschhD0CWINxMbUZXZyDhh3XhxWfwDOKId8wJC
# 9KIiIP/iczeC+SlFR+CyGVx1XwWSEO2lIsRY5bVw1F7uVQ4Luuj1X8+jair7Y44f
# 0DttT4d7ZC02Uxb66My+5lMxYE7c0ReKR9C5wmUJ7cLYGuMgPIkQvFBEiS5plLLc
# 0eNBnKJIPCmhFvoIx2fLjLp64Wv7bBRpnvI8dxlhtoK86vszUH139d1yXSReDJHW
# 2capWF6ANC9fwJVluHoHQEjgBYlW/YyCjV+L2sucWhWIGIJvThcDO5ivrFNUiaAp
# 7h/Hks7LSQ==
# SIG # End signature block
