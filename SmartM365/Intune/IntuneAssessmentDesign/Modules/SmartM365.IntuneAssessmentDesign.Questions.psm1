#Requires -Version 7.5
<#
.SYNOPSIS
    Questions of Smart Intune Assessment & Design: what Intune cannot say, such as an antivirus of
    another vendor, is asked to a person.

.DESCRIPTION
    The engine first gives the result of Intune alone. An answer is then applied on a copy: the first
    result is kept in the finding, so an answer can be changed without reading the tenant again.
    An answer never makes a rule compliant.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

function Get-IadAnswer {
    param([Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][string]$QuestionId)
    return (@(Get-IadObjectPropertyOrDefault $DecisionSet 'answers' @()) | Where-Object questionId -CEQ $QuestionId | Select-Object -First 1)
}

function Set-IadAnswer {
    <#
    .SYNOPSIS
        Records the answer to a question. The product is free text and optional.
    #>
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Changes an object in memory only.')]
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][string]$QuestionId, [Parameter(Mandatory = $true)][string]$Answer, [AllowEmptyString()][string]$Product = '', [string]$Author = $env:USERNAME)
    $question = @(Get-IadObjectPropertyOrDefault $Assessment 'questions' @()) | Where-Object id -EQ $QuestionId
    if ($null -eq $question) { throw (New-IadException -Message "Unknown question: $QuestionId. An assessment made by an earlier version has no question: assess the collection again.") }
    $option = $question.options | Where-Object key -EQ $Answer
    if ($null -eq $option) { throw (New-IadException -Message ("Unknown answer '{0}' to {1}: use {2}." -f $Answer, $question.id, ($question.options.key -join ', '))) }
    if ([string]::IsNullOrWhiteSpace($Author)) { throw (New-IadException -Message 'The author of the answer is required.') }
    if ($Product.Length -gt 200) { throw (New-IadException -Message 'The name of the product is too long.') }
    $entry = [pscustomobject]@{ questionId = $question.id; answer = $option.key; product = $Product.Trim(); author = $Author; answeredAt = (Get-Date -Format 'yyyy-MM-ddTHH:mm:sszzz') }
    $others = @(Get-IadObjectPropertyOrDefault $DecisionSet 'answers' @() | Where-Object questionId -CNE $question.id)
    $DecisionSet | Add-Member -NotePropertyName answers -NotePropertyValue @($others + $entry) -Force
    return $entry
}

function Get-IadFindingBase {
    # The result of Intune alone, before any answer.
    param([Parameter(Mandatory = $true)]$Finding)
    return (Get-IadObjectPropertyOrDefault $Finding 'base' $Finding)
}

function Get-IadQuestion {
    <#
    .SYNOPSIS
        Questions that change something for this assessment, with their answer. Open is true without a
        useful answer. A question is not asked when Intune alone proves that its rules are met or do
        not apply.
    #>
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet)
    foreach ($question in @(Get-IadObjectPropertyOrDefault $Assessment 'questions' @())) {
        $results = @($Assessment.findings | Where-Object { $_.ruleId -cin @($question.rules) } | ForEach-Object { (Get-IadFindingBase -Finding $_).result })
        if (@($results | Where-Object { $_ -cnotin 'Compliant', 'NotApplicable' }).Count -eq 0) { continue }
        $entry = Get-IadAnswer -DecisionSet $DecisionSet -QuestionId $question.id
        $option = if ($null -ne $entry) { $question.options | Where-Object key -CEQ $entry.answer } else { $null }
        [pscustomobject]@{ Id = $question.id; Question = $question; Answer = $entry; Option = $option; Open = ($null -eq $option -or $option.effect -ceq 'Open') }
    }
}

function Get-IadAnsweredAssessment {
    <#
    .SYNOPSIS
        Returns the assessment with the answers applied. The assessment given is not changed.
    .DESCRIPTION
        Without an answer, a rule for which nothing at all was found in Intune becomes a manual check:
        another tool can do the work. A wrong or partial value that was read in Intune stays a gap.
        Another tool: manual check. Another product: not applicable, or manual check when Microsoft
        still asks for something. Compliant is never given nor removed.
    #>
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet)
    $questions = @(Get-IadObjectPropertyOrDefault $Assessment 'questions' @())
    if ($questions.Count -eq 0) { return $Assessment }
    $questionOf = @{}
    foreach ($question in $questions) { foreach ($rule in @($question.rules)) { $questionOf[$rule] = $question } }
    $changed = [Collections.Generic.HashSet[string]]::new()
    $findings = @(foreach ($finding in @($Assessment.findings)) {
            $question = $questionOf[$finding.ruleId]
            if ($null -eq $question) { $finding; continue }
            $base = Get-IadFindingBase -Finding $finding
            $copy = $finding | Select-Object -Property * -ExcludeProperty base
            $copy.result = $base.result; $copy.reasons = @($base.reasons); $copy.gaps = @($base.gaps)
            if ($base.result -cin 'Compliant', 'NotApplicable') { $copy; continue }
            $entry = Get-IadAnswer -DecisionSet $DecisionSet -QuestionId $question.id
            $option = if ($null -ne $entry) { $question.options | Where-Object key -CEQ $entry.answer } else { $null }
            $effect = if ($null -eq $option) { 'Open' } elseif ($option.effect -ceq 'NotApplicable' -and $finding.ruleId -cin @(Get-IadObjectPropertyOrDefault $option 'manualRules' @())) { 'Manual' } else { $option.effect }
            $new = switch -CaseSensitive ($effect) {
                'Open' { if ($base.result -ceq 'NonCompliant' -and @($finding.evidence).Count -eq 0) { @('ManualCheck', 'QuestionOpen', $question.text) } }
                'Manual' { @('ManualCheck', 'DeclaredManual', $option.label) }
                'NotApplicable' { @('NotApplicable', 'DeclaredOther', $option.label) }
            }
            if ($null -eq $new) { $copy; continue }
            $copy | Add-Member -NotePropertyName base -NotePropertyValue ([pscustomobject]@{ result = $base.result; reasons = @($base.reasons); gaps = @($base.gaps) })
            $copy.result = $new[0]; $copy.reasons = @([pscustomobject]@{ code = $new[1]; args = @($new[2]) }); $copy.gaps = @()
            [void]$changed.Add($finding.ruleId)
            $copy
        })
    # A recommendation of a rule that is no longer a gap is set aside, not lost.
    $all = @(@($Assessment.recommendations) + @(Get-IadObjectPropertyOrDefault $Assessment 'withheld' @()) | Sort-Object { [int]$_.order })
    $result = $Assessment | Select-Object -Property *
    $result.findings = $findings
    $result.recommendations = @($all | Where-Object { -not $changed.Contains($_.ruleId) })
    $result | Add-Member -NotePropertyName withheld -NotePropertyValue @($all | Where-Object { $changed.Contains($_.ruleId) }) -Force
    return $result
}

function Get-IadUnansweredRecommendation {
    <#
    .SYNOPSIS
        Recommendations set aside only because a question has no answer. They still count where every
        P1 and P2 must have a decision: silence is not a decision.
    #>
    param([Parameter(Mandatory = $true)]$Assessment)
    $rules = @($Assessment.findings | Where-Object { @($_.reasons | ForEach-Object code) -ccontains 'QuestionOpen' } | ForEach-Object ruleId)
    return @(Get-IadObjectPropertyOrDefault $Assessment 'withheld' @() | Where-Object { $_.ruleId -cin $rules })
}

Export-ModuleMember -Function 'Get-IadUnansweredRecommendation', 'Get-IadAnswer', 'Set-IadAnswer', 'Get-IadQuestion', 'Get-IadAnsweredAssessment'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAG3btBa3ZCTdnY
# yfsmeARYIveYFG1vNRL62Hyb15qY7aCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIOFhfMZjJo3X1fFR5gKfJeLHlLRp+KWWv6OB2Z13yK7JMA0GCSqG
# SIb3DQEBAQUABIIBgJ8GsEeHMD59WELBr9tOieqjEiP7lSp1eogpSRK072NxzrwC
# w1vZJo+B/u1G38bLqp652zqfmKH0mBeyB6M9bChkbC6Ye4DLkz4WNnxwOyTcn2m9
# Jy2molpT3jEC9c01T5pNgx49m2A/bvv1kKpwt2TEOm6p1UPFlsxgpJZPHWGJodm4
# hPzV4orqY58spqmQ/1rLjsO+boBj80wjwqNWJIcOa+5Xuk08iwR8JHPoASCGu5OE
# GRV9PW1js+A88y4N40Slj84IpzV+cEGGIFT7XFedsjHCo5qssfGRsxS83JevmXw/
# 3FjuWHdp74pqGJdlsXOWzR/kd2ntRSygGbkHveW3V6pdHJueF3eILMCgIfu3/Gqf
# JHVT2kfKgf1qXdpawRUiL9p8X72vPPlyViCFc8hN56dUV4uz/badW+V75LTml7kl
# 7xE+2AbvTq9QjD/6NmNtU8JbDTJXps2B4maw/hsUkvP53c4z4wwqCmNlRO0NKDFX
# S9xJ2SMT3N0G+/gixKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTE5
# MzVaMC8GCSqGSIb3DQEJBDEiBCC9dcWbdu0noeSdkAK0Yl7zvW5AR/SUd1QJxXyw
# O9d0wzANBgkqhkiG9w0BAQEFAASCAgCSUp2+xggLO+AeoHm88dMqa2CpSEVU3Xbd
# ItTx2UKdjMEX2m/+3wGgBRJsVJo5xuY3NHBZaVijF8oi704HX5Xnd2T64XS4kIlU
# MM6IqI5+Q904lLb3mY29N2b5lCmjp1NXzQrc+D3REjuQDUOm8ovUNwxJQPquPuKW
# jwZnfw6WwpGxQwHIw37zAbeb/0qPdPB+4CU5vJoHY//vF8Z1H69EVgT58F1haUwx
# inrfyt+fP9pxSo4890uvegZ8QuTTYTq70ZqJp+6jMe9pD7kZjc0KEh1gpMakfyh3
# 6bY9jGUsoWIkvW/zAIkCXScV4aiC6NqihzZTymZ4EkJlZPBOvhCKwDNEzOy3xs18
# WTPQFk43sggd9ByiOOiO0jXfsWqb9ipQcbkIAt5t4sKxijpTTjm/YANjfeOImiYI
# wQYQOSehHDtQoC9pSv8+gfDmILSuSPF1kYgperU7c6PbVwJLtySvnxbFtwPsBU+C
# exM/eRTQn6bwehcJz24hzvYrpPOlBbhV/d7ihGWaDGo2vpMtJC6r7FvQ6HpNE7x7
# G2sPSOfbmu+ni5vkuHFIKXwtcmemTiad8LZHusPnQHhEtgWNNoaN4BNhbAKPqxLt
# dvwLL8/gazPAGjJuuveEHdP8FpCxuObC6XjFLIT4nhR30loVW3zgot5nlSY7cj0/
# NvseHLHt2A==
# SIG # End signature block
