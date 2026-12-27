#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the masking of saved objects in the windows. Every secret below is invented.

.VERSION
    1.1.0
#>

BeforeDiscovery {
    $catalog = Get-Content -LiteralPath (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -Raw | ConvertFrom-Json
    $secretNames = @($catalog.types.secretProperties | ForEach-Object { ([string]$_ -split '\.')[-1] } | Sort-Object -Unique)
    $scriptNames = @($catalog.types.contentFiles.path | ForEach-Object { ([string]$_ -split '\.')[-1] } | Where-Object { $_ -ne 'value' } | Sort-Object -Unique)
}

BeforeAll {
    . (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'UI\SmartM365.IntuneBackupRecovery.Gui.Masking.ps1')
    function New-MaskEnvelope {
        param([string]$Json, [string[]]$Included = @(), [string[]]$Missing = @())
        [pscustomobject]@{ ibr = [pscustomobject]@{ secretsIncluded = $Included; secretsNotExported = $Missing }; object = ($Json | ConvertFrom-Json) }
    }
    function Get-MaskText { param($Envelope, [switch]$ShowContent) (Get-IbrGuiDisplayObject -Envelope $Envelope -ShowContent:$ShowContent).Object | ConvertTo-Json -Depth 50 }
}

Describe 'Masking: secret values stay hidden, even with the content shown' {
    It 'hides <Name>' -ForEach @(
        @{ Name = 'a Wi-Fi key returned by Graph'; Json = '{"preSharedKey":"S3CRET"}' }
        @{ Name = 'a nested password'; Json = '{"a":[{"b":{"localAdminPassword":"S3CRET"}}]}' }
        @{ Name = 'an encrypted OMA-URI value'; Json = '{"omaSettings":[{"@odata.type":"#microsoft.graph.omaSettingString","isEncrypted":true,"value":"S3CRET"}]}' }
        @{ Name = 'a Settings Catalog secret'; Json = '{"settings":[{"settingInstance":{"simpleSettingValue":{"@odata.type":"#microsoft.graph.deviceManagementConfigurationSecretSettingValue","value":"S3CRET"}}}]}' }
        @{ Name = 'a path listed as included secret'; Json = '{"list":[{"plain":"S3CRET"}]}'; Included = 'list[0].plain (from Graph)' }
        @{ Name = 'an object listed as missing secret'; Json = '{"holder":{"value":"S3CRET"}}'; Missing = 'holder' }
        @{ Name = 'a numeric value at a listed path'; Json = '{"list":[{"plain":73310}]}'; Included = 'list[0].plain'; Value = '73310' }
        @{ Name = 'a token'; Json = '{"encryptedValueToken":"S3CRET"}' }
    ) {
        $envelope = New-MaskEnvelope -Json $Json -Included @($Included | Where-Object { $_ }) -Missing @($Missing | Where-Object { $_ })
        $secret = if ($Value) { $Value } else { 'S3CRET' }
        foreach ($show in $false, $true) {
            $text = Get-MaskText $envelope -ShowContent:$show
            $text | Should -Not -Match $secret
            $text | Should -Match 'secret value, hidden'
        }
        (Get-IbrGuiDisplayObject -Envelope $envelope).HiddenSecrets | Should -Be 1
        # The opened backup is not changed.
        $envelope.object | ConvertTo-Json -Depth 50 | Should -Match $secret
    }

    It 'hides the catalog secret property <_>' -ForEach $secretNames {
        Get-MaskText (New-MaskEnvelope -Json ('{"' + $_ + '":"S3CRET"}')) -ShowContent | Should -Not -Match 'S3CRET'
    }
}

Describe 'Masking: scripts and profiles held by a Settings Catalog setting' {
    BeforeAll {
        function New-MaskSetting([string]$Definition, [string]$ValueType = 'String') {
            New-MaskEnvelope -Json ('{"settingInstance":{"@odata.type":"#microsoft.graph.deviceManagementConfigurationSimpleSettingInstance","settingDefinitionId":"' + $Definition + '","simpleSettingValue":{"@odata.type":"#microsoft.graph.deviceManagementConfiguration' + $ValueType + 'SettingValue","value":"SCR1PT"}}}')
        }
    }

    It 'hides the content of <_> until it is asked for' -ForEach @('linux_customcompliance_discoveryscript_reusablesetting', 'apple_customprofile_profile_referred_setting', 'apple_customprofile_profile', 'linux_customcompliance_rules', 'linux_customconfig_script') {
        Get-MaskText (New-MaskSetting $_) | Should -Not -Match 'SCR1PT'
        Get-MaskText (New-MaskSetting $_) | Should -Match 'content hidden, 6 characters'
        Get-MaskText (New-MaskSetting $_) -ShowContent | Should -Match 'SCR1PT'
    }

    It 'hides each value of a list of scripts' {
        $envelope = New-MaskEnvelope -Json '{"settingDefinitionId":"linux_customconfig_script","simpleSettingCollectionValue":[{"value":"SCR1PT"},{"value":"SCR1PT"}]}'
        Get-MaskText $envelope | Should -Not -Match 'SCR1PT'
        (Get-IbrGuiDisplayObject -Envelope $envelope).HiddenContents | Should -Be 2
    }

    It 'keeps the id of a reusable setting and the value of any other setting visible' {
        Get-MaskText (New-MaskSetting 'linux_customcompliance_discoveryscript' 'Reference') | Should -Match 'SCR1PT'
        Get-MaskText (New-MaskSetting 'device_vendor_msft_policy_config_browser_homepages') | Should -Match 'SCR1PT'
    }
}

Describe 'Masking: content hidden until it is asked for' {
    It 'hides <Name> by default and shows it on request' -ForEach @(
        @{ Name = 'an OMA-URI value'; Json = '{"omaSettings":[{"@odata.type":"#microsoft.graph.omaSettingString","isEncrypted":false,"value":"VISIBLE42"}]}' }
        @{ Name = 'an integer OMA-URI value'; Json = '{"omaSettings":[{"@odata.type":"#microsoft.graph.omaSettingInteger","value":73310}]}'; Text = '73310' }
        @{ Name = 'an app configuration value'; Json = '{"settings":[{"appConfigKey":"k","appConfigKeyValue":"VISIBLE42"}]}' }
        @{ Name = 'a managed app setting'; Json = '{"customSettings":[{"name":"k","value":"VISIBLE42"}]}' }
        @{ Name = 'a command line'; Json = '{"installCommandLine":"VISIBLE42"}' }
    ) {
        $expected = if ($Text) { $Text } else { 'VISIBLE42' }
        $envelope = New-MaskEnvelope -Json $Json
        Get-MaskText $envelope | Should -Not -Match $expected
        (Get-IbrGuiDisplayObject -Envelope $envelope).HiddenContents | Should -Be 1
        Get-MaskText $envelope -ShowContent | Should -Match $expected
    }

    It 'hides the script property <_> of the catalog' -ForEach $scriptNames {
        Get-MaskText (New-MaskEnvelope -Json ('{"rules":[{"' + $_ + '":"VISIBLE42"}]}')) | Should -Not -Match 'VISIBLE42'
    }
}

Describe 'Masking: the rest is shown as saved' {
    It 'keeps ordinary values, empty lists, single-item lists, null and password rules' {
        $json = '{"displayName":"Contoso","passwordRequired":true,"passwordMinimumLength":12,"passwordRequiredType":"alphanumeric","empty":[],"one":["a"],"nothing":null,"preSharedKey":null,"password":"","nested":{"value":5}}'
        Get-MaskText (New-MaskEnvelope -Json $json) | ConvertFrom-Json | ConvertTo-Json -Depth 5 -Compress | Should -Be $json
    }

    It 'accepts an envelope without the secret lists' {
        (Get-IbrGuiDisplayObject -Envelope ([pscustomobject]@{ ibr = [pscustomobject]@{}; object = [pscustomobject]@{ id = '1' } })).Object.id | Should -Be '1'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBkQ9Dfrst1RyEo
# tMzkB1jhhZZbtpAc5jyfE1qHKsrhZqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIH7YdxfnWlppIjgcz5dNR+376P3IDR4yQ1OKTCdFBhBxMA0GCSqG
# SIb3DQEBAQUABIIBgIwcX4QNyOzAhs+OlGctSitDMXnvE+g5pjORrraZSdlnj3oQ
# IOBxWbMTvJcRUlx0q8W6e5c4Lc3SP8Din64mJTV2BAZ6LicPAXCDEHu4t247Hin9
# 56lYTMwxDhl55xI6u9G95iwkwTWmMpwRSRQhADyuGGrR/oPsFdwoEZYkSqxz2Y1b
# eiiyPVUwlreLrZ2Xua1p2g8z9tlgsUnqvFuPPAUV7opfY7wikB/ClcheGjOuMK3I
# vgsnM5Tifq/XD/EoBXVi5K86DmcvvbQt7KGxDAufKYrGGaizKSEvOLXqKF2Zryrm
# JlnfDxVkJZaND+foxvV9Xp63m6dUNLzh3g1VqSllra+UPAQK0yQoCw0M5FUS4Pzv
# Ypo5U9V55wjrRQ4tBx3mo3KoO4usV/5uDwXxoCQLcUrgp/nIaXAhGrfecbHpu5lT
# ljyxsNej5YtnpH5u8z7f8gUAozpe2RAg97S0pj4WQoRUrCb9tYe6IyCCnGIyTL28
# 99FtPPSG6kwyI64C76GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MjhaMC8GCSqGSIb3DQEJBDEiBCCZQGeOVccWLV2D8HzhDrefJG4V/JzWW1En1hKQ
# 1dB3pTANBgkqhkiG9w0BAQEFAASCAgCmD5QjbLG8/SumNk5CYTfHGimbb2S9B5nB
# s1mV7/WyeUYOWozRLnKvOTzSoAwLAVbEdsvKArQlc/BYYkhNG4EEak20qFTpYKnI
# wCathQygqyFTCeJxgOnV9VxFqO9Sqw7ziKCjuamyc/fyScYZTkfxbE1+CmQ2QLIa
# Bi1DZi+2Z1eFx0PUHoksBgMvYwY5yFQy6dg3Dv7jr6t6Sa4/aAINZZW8Xyut6zue
# pstOLG1eK6WHZTJyGgaOmGRr7Eb35hCp7v1p9kWHkQdivn3K3wmuObU64p6FUo8P
# m3zeVxwVb7FjSrDJImZMLGp5Jo5LHvNPceFHOv2nTW7KGZvVROMDpj5eGBFYvuAa
# c4cofUJ1ZdAPLjWtXhex3u2BFs5IRaZ8yFUG9OoC0Ms0Pi02j93Y6Bd2jZ5UOT/A
# i+wVs8RdWqlACiyVorphl0CvtI3+zoO3bzZBde0Fq0aMuhF2co8rceXuXzS0rGzC
# M3LzItYO9yq9JlN+o87MmAfoUoCNX/+EGl8sdQYnb439kQEpAfS93mLazwM7S8vf
# MJ/TlZKmgXipuJfC1ZN8k5mv89LoM7lIyUznfrB6+kVFszP7HhJ4rzmbhRc+r2l5
# hfWgh3OsSAH2/P+RL0h/cZk8GisAy0FHMjs7NoYBafQiFCVAV2K8WrpQuun9nhhW
# 5OM0c4jACQ==
# SIG # End signature block
