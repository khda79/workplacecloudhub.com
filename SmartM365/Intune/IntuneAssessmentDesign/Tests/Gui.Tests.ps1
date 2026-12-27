#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    $root = Split-Path $PSScriptRoot -Parent
    Import-Module (Join-Path $root 'Modules\SmartM365.IntuneAssessmentDesign.Workflow.psm1')
    . (Join-Path $root 'Gui\SmartM365.IntuneAssessmentDesign.Gui.Data.ps1')
    . (Join-Path $root 'Gui\SmartM365.IntuneAssessmentDesign.Gui.Window.ps1')
    $labels = Get-IadLabelSet -Language en
    $assessment = New-IadAssessment (New-TestCollection (Get-TestFullSource) $TestDrive) (Get-IadRuleSet)
    $set = New-IadDecisionSet $assessment.assessmentId
}

Describe 'Lines of the window' {
    It 'shows every type, object, finding and recommendation' {
        @(Get-IadGuiCoverageRow $assessment $labels).Count | Should -Be @($assessment.coverage).Count
        @(Get-IadGuiObjectRow $assessment $labels).Count | Should -Be @($assessment.configuration).Count
        @(Get-IadGuiFindingRow $assessment $set $labels).Count | Should -Be @($assessment.findings).Count
        @(Get-IadGuiRecommendationRow $assessment $set $labels).Count | Should -Be @($assessment.recommendations).Count
        @(Get-IadGuiProblemRow $assessment $labels).Count | Should -Be @($assessment.problems).Count
    }
    It 'gives a detail for every line, without an empty title or a label that does not exist' {
        $texts = @(foreach ($row in Get-IadGuiFindingRow $assessment $set $labels) { Get-IadGuiFindingText $row $labels }) + @(foreach ($row in Get-IadGuiRecommendationRow $assessment $set $labels) { Get-IadGuiRecommendationText $row $set $null $labels })
        foreach ($text in $texts) { $text.Title | Should -Not -BeNullOrEmpty; @($text.Lines).Count | Should -BeGreaterThan 0; $text.Lines -join ' ' | Should -Not -BeNullOrEmpty }
        foreach ($document in $assessment.configuration) { foreach ($row in @(Get-IadGuiSettingRow $document $labels) + @(Get-IadGuiAssignmentRow $document $labels)) { $row | Should -Not -BeNullOrEmpty } }
    }
    It 'after a stop, lists only what was completely written since the start' {
        $root = Join-Path $TestDrive 'stopped'; $since = [datetime]::Now.AddMinutes(-1)
        foreach ($name in 'Collections\full', 'Collections\half', 'Collections\old') { [void](New-Item (Join-Path $root $name) -ItemType Directory) }
        foreach ($name in 'full', 'old') { Set-Content (Join-Path $root "Collections\$name\manifest.json") '{}' }
        Set-Content (Join-Path $root 'Collections\x.iadenc') 'x'; Set-Content (Join-Path $root 'Collections\x.tmp') 'x'; (Get-Item (Join-Path $root 'Collections\old')).CreationTime = $since.AddDays(-1)
        @(Get-IadGuiSavedPath $root $since | Split-Path -Leaf | Sort-Object) | Should -Be 'full', 'x.iadenc'; @(Get-IadGuiSavedPath $root ([datetime]::Now.AddHours(1))).Count | Should -Be 0
    }
    It 'shows the value that was read in the detail of a finding' {
        $row = @(Get-IadGuiFindingRow $assessment $set $labels | Where-Object { @($_.Finding.evidence | Where-Object current).Count -gt 0 })[0]; $item = @($row.Finding.evidence | Where-Object current)[0]
        (@(Get-IadGuiFindingText $row $labels) | Where-Object Title -EQ 'Evidence').Lines -join "`n" | Should -Match ([regex]::Escape((Get-IadValueText -Labels $labels -Value ([string]$item.current))))
    }
    It 'never shows a secret or the content of a script' {
        $rows = @(foreach ($document in $assessment.configuration) { Get-IadGuiSettingRow $document $labels }) | ForEach-Object { $_.Setting + ' ' + $_.Value }
        $rows -join "`n" | Should -Not -Match 'Fictitious-(Only|Secret)'
    }
    It 'searches every word, in any order' {
        $rows = [pscustomobject]@{ A = 'BitLocker drive'; B = 'Windows' }, [pscustomobject]@{ A = 'Firewall'; B = 'Windows' }
        @(Select-IadGuiRow $rows 'windows bit' A, B).Count | Should -Be 1; @(Select-IadGuiRow $rows '' A).Count | Should -Be 2; @(Select-IadGuiRow $null 'x' A).Count | Should -Be 0
    }
    It 'says which step is running and how many are left' {
        $plan = 'OpenCollection', 'Settings', 'Rules', 'Recommendations', 'SaveAssessment'
        $view = Get-IadGuiProgressView -Plan $plan -Step Rules -Index 36 -Count 70 -Detail 'IAD-SEC-001'
        $view.Summary | Should -Be 'Step 3 of 5 - 2 steps left'; $view.Detail | Should -Be '36 of 70 - IAD-SEC-001'; $view.Lines.State | Should -Be 'Done', 'Done', 'Now', 'Next', 'Next'; $view.Percent | Should -Be 60
        (Get-IadGuiProgressView -Plan $plan -Step Recommendations).Summary | Should -Match '1 step left'; (Get-IadGuiProgressView -Plan $plan -Step SaveAssessment).Summary | Should -Match 'last step'
    }
    It 'the engine announces every step of the plan, in order, and the percentage never goes back' {
        $seen = [Collections.Generic.List[object]]::new()
        Set-IadProgressSink { param($message) $seen.Add($message) }.GetNewClosure()
        try { [void](Invoke-IadCollectionAssessment -Collection (New-TestCollection (Get-TestFullSource) (Join-Path $TestDrive 'steps')) -DataRoot (Join-Path $TestDrive 'steps-data')) } finally { Set-IadProgressSink $null }
        @($seen.Step | Select-Object -Unique) | Should -Be 'Settings', 'Rules', 'Recommendations', 'SaveAssessment'
        $percent = @(foreach ($message in $seen) { (Get-IadGuiProgressView -Plan OpenCollection, Settings, Rules, Recommendations, SaveAssessment -Step $message.Step -Index $message.Index -Count $message.Count).Percent })
        $percent | Should -Be @($percent | Sort-Object)
    }
    It 'lists collections and assessments, and does not open what is encrypted' {
        $data = Join-Path $TestDrive 'data'; [void](New-Item (Join-Path $data 'Collections\Broken') -ItemType Directory -Force)
        [void](New-IadCollection -Source (Get-TestSource) -Path (Join-Path $data 'Collections\One')); [IO.File]::WriteAllText((Join-Path $data 'Collections\Two.iadenc'), 'x')
        $rows = Get-IadGuiStoredItem $data; $rows.Count | Should -Be 2; ($rows | Where-Object Name -EQ 'One').Tenant | Should -Match 'Contoso'; ($rows | Where-Object Name -EQ 'Two.iadenc').Tenant | Should -Be '(encrypted)'
        (Get-IadGuiStoredItem (Join-Path $TestDrive 'nothing')).Count | Should -Be 0
    }
}

Describe 'Layout' {
    It 'every field and table has a name for a screen reader' {
        $xml = [xml]$script:IadGuiWindowXaml
        foreach ($node in $xml.SelectNodes('//*[local-name()="TextBox" or local-name()="PasswordBox" or local-name()="ComboBox" or local-name()="DataGrid" or local-name()="TreeView" or local-name()="RichTextBox"]')) { $node.GetAttribute('AutomationProperties.Name') | Should -Not -BeNullOrEmpty -Because $node.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml') }
    }
    It 'is built without being shown, and writes no file' {
        $before = @(Get-ChildItem $root -File).Name
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -File (Join-Path $root 'SmartM365-IntuneAssessmentDesign-GUI.ps1') -ValidateOnly -OutputPath (Join-Path $TestDrive 'none') 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 0 -Because $text; Join-Path $TestDrive 'none' | Should -Not -Exist; @(Get-ChildItem $root -File).Name | Should -Be $before
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCCK6KgLykxGskq
# bidQtNIRlO+G7SJNuUHXbeLaA8emmaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILbvWL6JMi0tyJnMqMfnfSQIHP/6nIRbg0mIsh3X90wXMA0GCSqG
# SIb3DQEBAQUABIIBgIZOoWQxqUiQATO0rh2GCDvhPSxjsxCJBDvgfsx96uNrzOIC
# 6RLd5D05143Bj071aqyIQul6yYfDbTJpgLX5UJbRinpFK2cESCVbywqHo6/iI/tS
# KxgCl0zoMeIY7FE956rC+b6CNW4lB+LND59bCd7wc7mrcddEZSgx28JQH/GdviJZ
# MVf6FlWfdfAGyhlqAYOZyzNtuhphvC8/7rv6miux81xIu7PgN68s6uSmL3eCXbrA
# e3SdMdtdLPcOYWOEJIhV6uLUayDAecAR85S8PQjzusYnIpmk49/rdFmpczJzOa3r
# 5rznAP+ZXOkq5nuyynGFtuSndsen1yJBwNiXELft02s0VC2By8WZupNDiv6CwVBC
# XNaOEHozJJFcSJevQS8KOkWLjJKbLDfhTzCNvvh6ce/AtXvGHb7wWkIvyBHYTtPZ
# Ery4zAuqS9PlWJuY+qhTCsGLRYa6nh0zWaT8tA0B+WToN+HA+OhBgz0/8tw9eK4u
# gQqhe1Y6f2hP/I2AX6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwODUx
# MjlaMC8GCSqGSIb3DQEJBDEiBCBwmiE0On1c2eZcj5lfTjpu4cyeoGkqNu4FkfRQ
# XuITsDANBgkqhkiG9w0BAQEFAASCAgA2ZFEULaETd00qD6O7KM0WYjwSqLL0Lh+C
# EFpPAqHvN/4wgqJCYujS80kWEmUa7PT8Ec9Z+Y6YMrx+LmWcntQEmDY9QYX8fryk
# /PYb5Map8D880ElYAwdzk9lkdVMfEQIi65sm9AeMPX/bvnd4MpmPd2765F931iXV
# qWRFECXV83H985n6GcYPfTL0sFIga+mArui7U+n3Ht9nwJeog34N4OYhUa7NZEc9
# LzV+8KpSIUHzqYNqND/r2ODfVyNzWc995jKVkzxGSiXf0a/StB5J1Xw1dGc97AG7
# LNBu0d6+ydiV0/B6Tausa9D4ZeEPRzAJp7P1p+V3tJQYqPgnSXQ1Gzjr2HVrrMzW
# T0bIRBrJAYpfbsSnUkg4n4JWgwnzpNW9Id+pSkYFElm+9SeHWD7wYiApN4AmQo9F
# PYpVVqpimYWaWMw3LSvMUjtmj/gDDKdK1sHAUDNlZ2ZIXpUocHSm2I2A6kI4rrqp
# TB29xnt/v82KhyPLx4B1W7fSiWcB8bwsLb2hFOck30X8hL6UXvaPlujcaFDHnFyz
# mzQ9h4TZZZh9d9Y2GvPiBljoJIqMpFj7Wupkobov6Y3pag3O2u3v+c00MzxHEqST
# Z/8+3K7TEWzMy1nuJJB158enUbZxXtJM3pT3+MMHvJ9MIU/yC1kp+15I1ezJEAw5
# NcJ+2ZLUWA==
# SIG # End signature block
