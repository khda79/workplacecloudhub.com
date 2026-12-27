#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    foreach ($name in 'Questions', 'Anonymize', 'Workflow') { Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) "Modules\SmartM365.IntuneAssessmentDesign.$name.psm1") }
    # Contoso, without any antivirus setting in Intune, then with its own settings.
    $source = Get-TestFullSource
    foreach ($type in $source.types) { if ($type.key -in 'EndpointSecurityPolicy', 'SettingsCatalogPolicy', 'DeviceConfiguration', 'EndpointSecurityIntent', 'AdministrativeTemplate') { $type.objects = @(); $type.state = 'Empty' } }
    $bare = New-TestAssessment $source (Join-Path $TestDrive 'bare')
    $full = New-TestAssessment (Get-TestFullSource) (Join-Path $TestDrive 'full')
    $antivirus = 'IAD-SEC-003', 'IAD-SEC-004', 'IAD-SEC-009', 'IAD-SEC-010', 'IAD-SEC-011', 'IAD-SEC-012'
    function Get-Answered { param($Assessment, [string]$Question, [string]$Answer, [string]$Product = '') $set = New-IadDecisionSet $Assessment.assessmentId; if ($Answer) { [void](Set-IadAnswer $Assessment $set $Question $Answer $Product 'Test') }; return [pscustomobject]@{ Set = $set; Assessment = (Get-IadAnsweredAssessment $Assessment $set) } }
}

Describe 'Questions' {
    It 'without an answer, nothing found in Intune is a manual check with the question, and has no recommendation' {
        $done = (Get-Answered $bare '' '').Assessment
        foreach ($id in $antivirus) { (Get-TestResult $bare $id).result | Should -Be 'NonCompliant' -Because $id; $finding = Get-TestResult $done $id; $finding.result | Should -Be 'ManualCheck' -Because $id; $finding.reasons[0].code | Should -Be 'QuestionOpen'; @($done.recommendations | Where-Object ruleId -EQ $id).Count | Should -Be 0 }
        @($bare.recommendations).Count | Should -Be (@($done.recommendations).Count + @($done.withheld).Count)
        foreach ($language in 'en', 'fr') { Get-IadReasonText (Get-IadLabelSet $language) (Get-TestResult $done 'IAD-SEC-004') | Should -Match 'antivirus' }
    }
    It 'the answer <Answer> gives <Result>' -ForEach @(@{ Answer = 'Intune'; Result = 'NonCompliant'; Tamper = 'NonCompliant' }, @{ Answer = 'OtherTool'; Result = 'ManualCheck'; Tamper = 'ManualCheck' }, @{ Answer = 'OtherProduct'; Result = 'NotApplicable'; Tamper = 'ManualCheck' }, @{ Answer = 'Unknown'; Result = 'ManualCheck'; Tamper = 'ManualCheck' }) {
        $done = (Get-Answered $bare 'windows.antivirus' $Answer).Assessment
        (Get-TestResult $done 'IAD-SEC-004').result | Should -Be $Result; (Get-TestResult $done 'IAD-SEC-009').result | Should -Be $Tamper
    }
    It 'no answer to any question makes a rule compliant, or takes a compliant result away' {
        foreach ($assessment in $bare, $full) { foreach ($question in $assessment.questions) { foreach ($option in $question.options) {
                    $done = (Get-Answered $assessment $question.id $option.key).Assessment
                    @($done.findings | Where-Object result -EQ 'Compliant' | ForEach-Object ruleId) | Should -Be @($assessment.findings | Where-Object result -EQ 'Compliant' | ForEach-Object ruleId)
                    @(Compare-Object @($assessment.findings | Where-Object ruleId -NotIn (@($assessment.questions.rules)) | ForEach-Object { "$($_.ruleId) $($_.result)" }) @($done.findings | Where-Object ruleId -NotIn (@($assessment.questions.rules)) | ForEach-Object { "$($_.ruleId) $($_.result)" })).Count | Should -Be 0
                } } }
    }
    It 'a wrong value read in Intune stays a gap without an answer' {
        $done = (Get-Answered $full '' '').Assessment
        foreach ($finding in $full.findings) { if ($finding.result -in 'Partial', 'NonCompliant' -and @($finding.evidence).Count -gt 0) { (Get-TestResult $done $finding.ruleId).result | Should -Be $finding.result -Because $finding.ruleId } }
    }
    It 'an answer can be changed: the first result comes back, the source is not changed' {
        $before = ConvertTo-IadJson $bare
        $first = Get-Answered $bare 'windows.antivirus' 'OtherProduct'
        [void](Set-IadAnswer $first.Assessment $first.Set 'windows.antivirus' 'Intune' '' 'Test')
        $again = Get-IadAnsweredAssessment $first.Assessment $first.Set
        foreach ($id in $antivirus) { ConvertTo-IadJson (Get-TestResult $again $id) | Should -Be (ConvertTo-IadJson (Get-TestResult $bare $id)) }
        @($again.recommendations | Where-Object ruleId -In $antivirus | ForEach-Object recommendationId) | Should -Be @($bare.recommendations | Where-Object ruleId -In $antivirus | ForEach-Object recommendationId)
        ConvertTo-IadJson $bare | Should -BeExactly $before
    }
    It 'a question without an answer never opens the final target document, also anonymized; an answer or an exception does' {
        foreach ($answer in '', 'Unknown') {
            $case = Get-Answered $bare 'windows.antivirus' $answer
            foreach ($item in $case.Assessment.recommendations) { [void](Set-IadDecision -Assessment $case.Assessment -DecisionSet $case.Set -RecommendationId $item.recommendationId -Decision Accepted -Author Test) }
            @(Get-IadUnansweredRecommendation $case.Assessment | Where-Object priority -In 'P1', 'P2').Count | Should -BeGreaterThan 0
            { New-IadDesignDocument $case.Assessment $case.Set Target en } | Should -Throw '*answer to the questions*'
            $anonymous = New-IadAnonymousCopy $case.Assessment $case.Set
            { New-IadDesignDocument $anonymous.Assessment $anonymous.Decisions Target en } | Should -Throw '*answer to the questions*'
            { New-IadDesignDocument $case.Assessment $case.Set Target en -Draft } | Should -Not -Throw
        }
        foreach ($question in $bare.questions) { [void](Set-IadAnswer $case.Assessment $case.Set $question.id 'OtherProduct' '' 'Test') }
        $done = Get-IadAnsweredAssessment $case.Assessment $case.Set
        @(Get-IadUnansweredRecommendation $done).Count | Should -Be 0; { New-IadDesignDocument $done $case.Set Target en } | Should -Not -Throw
        foreach ($rule in @((Get-IadUnansweredRecommendation $case.Assessment).ruleId | Select-Object -Unique)) { [void](Set-IadException -Assessment $case.Assessment -DecisionSet $case.Set -RuleId $rule -Reason Test -Author Test -ExpiresOn '2099-12-31') }
        { New-IadDesignDocument $case.Assessment $case.Set Target en } | Should -Not -Throw
    }
    It '-FailOnPriority returns 1 while only questions are open' {
        $root = Split-Path $PSScriptRoot -Parent
        $folder = Join-Path $TestDrive 'gate'; [void](New-IadCollection -Source $source -Path $folder)
        $case = Get-Answered $bare '' ''; foreach ($item in $case.Assessment.recommendations) { [void](Set-IadDecision -Assessment $case.Assessment -DecisionSet $case.Set -RecommendationId $item.recommendationId -Decision Accepted -Author Test) }
        $path = Join-Path $TestDrive 'gatebefore'; [void](Save-IadAssessment $bare $case.Set $path $null)
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -File (Join-Path $root 'SmartM365-IntuneAssessmentDesign.ps1') -Action Assess -CollectionPath $folder -PreviousAssessmentPath $path -OutputPath (Join-Path $TestDrive 'gateout') -FailOnPriority P2 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 1; $text | Should -Match 'wait for the answer'; $text | Should -Not -Match 'or higher without decision'
    }
    It 'only the questions that change something are asked, and an unknown answer is refused' {
        $set = New-IadDecisionSet $bare.assessmentId
        @(Get-IadQuestion $bare $set | ForEach-Object Id) | Should -Contain 'windows.antivirus'
        $calm = Copy-IadJsonValue $bare; foreach ($finding in $calm.findings) { $finding.result = 'Compliant' }; @(Get-IadQuestion $calm $set).Count | Should -Be 0
        { Set-IadAnswer $bare $set 'windows.antivirus' 'Other' } | Should -Throw '*OtherProduct*'; { Set-IadAnswer $bare $set 'x.y' 'Intune' } | Should -Throw '*Unknown question*'
        $old = Copy-IadJsonValue $bare; $old.PSObject.Properties.Remove('questions'); (Get-IadAnsweredAssessment $old $set).findings.result | Should -Be $old.findings.result
    }
    It 'the answers are saved, kept for the next assessment and written in the documents; the product is anonymized' {
        $done = Get-Answered $bare 'windows.antivirus' 'OtherProduct' 'Zyxw Shield'
        $path = Join-Path $TestDrive 'saved'; [void](Save-IadAssessment $bare $done.Set $path $null)
        $opened = Read-IadAssessment $path $null; (Get-TestResult $opened.Assessment 'IAD-SEC-004').result | Should -Be 'NotApplicable'
        (Copy-IadDecision $bare $opened.Assessment $opened.Decisions).answers[0].product | Should -Be 'Zyxw Shield'
        foreach ($language in 'en', 'fr') {
            $text = Get-IadModelText @((New-IadDesignDocument $opened.Assessment $opened.Decisions AsIs $language)); $text += Get-IadModelText @(New-IadChangeWorkbook $opened.Assessment $opened.Decisions $language); [regex]::Matches($text, 'Zyxw Shield').Count | Should -Be 2
            $anonymous = New-IadAnonymousCopy $opened.Assessment $opened.Decisions
            $text = Get-IadModelText @((New-IadDesignDocument $anonymous.Assessment $anonymous.Decisions AsIs $language)); $text += Get-IadModelText @(New-IadChangeWorkbook $anonymous.Assessment $anonymous.Decisions $language)
            $text | Should -Not -Match 'Zyxw'; $text | Should -Match 'Product-001'
        }
    }
    It 'the rules of the questions are checked' {
        $rules = Read-IadJsonFile (Join-Path $PSScriptRoot '..\Rules\SmartM365.IntuneAssessmentDesign.Rules.json'); $map = Read-IadJsonFile (Join-Path $PSScriptRoot '..\Rules\SmartM365.IntuneAssessmentDesign.FactMap.json')
        $rules.questions[0].rules += 'IAD-XXX-999'; $rules.questions[1].options[0].effect = 'Compliant'; $rules.questions[2].options = @($rules.questions[2].options | Where-Object effect -NE 'Open')
        $errors = @(Test-IadRuleSet $rules $map) -join ' '; foreach ($word in 'IAD-XXX-999', "unknown effect 'Compliant'", 'I do not know') { $errors | Should -Match $word }
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDKE/y132q/MHS2
# 622Zbtk3u3HmXFOBK5ZxanABIaAL1KCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIM3BTShwrJTn+fM9+UjlZN+cGiN3ADalgPl4aswSvB2nMA0GCSqG
# SIb3DQEBAQUABIIBgFNEa0hiRKx5exA+i6Gl94BbDC1y+Vva79iMFCeLQ41plNYe
# 7OBf69J3AsO0NQVic4UX1iJyFd+V/3M+Obwlls3HpZ8icmVUXkXzsIHKrpaWQwtF
# Nlsp8Cp/Uq+wM6V1e2bQSLT8xxGcNBszjmrSqcJuMWmx0+/hIYdb0M0GpgMgeWjR
# iuaNwfXB2ZPrObnvbrFA8ORYE7ysWaYo1eYMiyku/RxIqOQS0QD8T9tW7nBca4q3
# 50A6vqNgJfAD5UxF91sAbov4YPtaI++6uvfLnuBXBXO5TzCTIok4OLph+i0Pdt1q
# d+h7yFiJdgZFG7NKTm8mBCa4zmHm5383ryMJJmhdIJwRs33l3lGAxK5sOwgeva4h
# SSj1DHBTp2JrD2Y16pMTmyQbce2Wuqc7/VtrqNVgqJUpFESG0IDL86f8q6cvsTuP
# zTKVgeFXsgNxFCOBa29wF3XlqWdIls7eTyX+2KTDqvczSOv3/+2beinJSn5aQ+Dm
# GcAjweWbbU5X/7aWqaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTE5
# MzlaMC8GCSqGSIb3DQEJBDEiBCCrTW6a+nzH6Ali15NxccaFO7G1hQC3OBFXUYcf
# tompgDANBgkqhkiG9w0BAQEFAASCAgCxkMhlRl+cn680hSZwoe3DAs3XuYW2LTM/
# VvnzlLC/l0xImno/YKn7l3wgC2nD/rpWZipj1j2afVZdiQW8yX1KkrOuoulH2DL6
# Gc1MCzXr+gkDT+Q3nqR/5sMIyuO3dgG3Klqs0KGSEFIzb/0uhESR99WwbsTBxnKl
# XUxGQgr/i8Lnvk9DQwcMqMXtLcNsZx/q/USmWkjnWmW49pbE/EWVu+ng1Vju+Ob5
# Wh6QcL0GuFjRJbompLO9lJ1ig3udrkv1DSk1ih1uY3iL665YA1w3Z5V660SGLCBv
# q0qDmKlRHfqe6KLl0gDGhPTNyxODI0rxfFrKwMVOIsmj7tLZVGXfrfLovDtUEszH
# o5NyI5X0GZidubIGEbP/Mqy/jL5Y/KARIPEb+bevk+4WxK6msbqNk9ehekUR6mdb
# 4vlo7KlFYPbDGL5DoEcdnGMgfayd5TrficAidjw63kuup39St8omFLowVstdsmAy
# rNj/arJcwMz5dh89IBMIWBItGNpcZ0RTAzL64/xr9Z7E91qhSNr5f0nQonvH81Rh
# RZFGoC3knp03IA2b7jqMEoPTrb+s0ZXcVBS7JOXMJIjqxKo9/40vjEdOxNwdRvOP
# pct4yVtzKDQ7r+01Iqr5gZvVcPUOqZfPTIci4woWnNpJ1JCCvcFhSVjUb0w5MXAs
# pLq+k5SHsA==
# SIG # End signature block
