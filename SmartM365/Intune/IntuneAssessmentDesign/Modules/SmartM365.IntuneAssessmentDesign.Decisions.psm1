#Requires -Version 7.5
<#
.SYNOPSIS
    Decisions of Smart Intune Assessment & Design. A decision is kept locally: nothing is applied to a tenant.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

function New-IadDecisionSet {
    param([Parameter(Mandatory = $true)][string]$AssessmentId)
    return [pscustomobject]@{ schemaVersion = (Get-IadToolInfo).DecisionSchemaVersion; kind = 'IadDecisions'; assessmentId = $AssessmentId; decisions = @(); exceptions = @(); priorities = @(); aliases = @(); answers = @() }
}

function Set-IadDecision {
    <#
    .SYNOPSIS
        Records a decision for a recommendation. The previous one is kept in its history.
    #>
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Changes an object in memory only.')]
    param(
        [Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet,
        [Parameter(Mandatory = $true)][string]$RecommendationId,
        [Parameter(Mandatory = $true)][ValidateSet('Accepted', 'Rejected', 'Deferred')][string]$Decision,
        [string]$Reason = '', [string]$Author = $env:USERNAME, [string]$Owner = '', [string]$DueDate = ''
    )
    $recommendation = $Assessment.recommendations | Where-Object recommendationId -EQ $RecommendationId
    if ($null -eq $recommendation) { throw (New-IadException -Message "Unknown recommendation: $RecommendationId") }
    if ($Decision -ne 'Accepted' -and [string]::IsNullOrWhiteSpace($Reason)) { throw (New-IadException -Message 'A reason is required to reject or defer a recommendation.') }
    if ([string]::IsNullOrWhiteSpace($Author)) { throw (New-IadException -Message 'The author of the decision is required.') }
    $date = [datetime]::MinValue
    if ($DueDate -and -not [datetime]::TryParseExact($DueDate, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$date)) { throw (New-IadException -Message 'The due date must be written yyyy-MM-dd.') }
    $previous = @($DecisionSet.decisions | Where-Object recommendationId -EQ $RecommendationId)
    $history = @()
    if ($previous.Count -gt 0) { $history = @($previous[0].history) + @($previous[0] | Select-Object -Property * -ExcludeProperty history) }
    $entry = [pscustomobject]@{
        recommendationId = $recommendation.recommendationId; ruleId = $recommendation.ruleId; objectName = $recommendation.objectName
        decision = $Decision; reason = $Reason; author = $Author; decidedAt = (Get-Date -Format 'yyyy-MM-ddTHH:mm:sszzz'); owner = $Owner; dueDate = $DueDate
        evidenceHash = $recommendation.evidenceHash; history = $history
    }
    $DecisionSet.decisions = @($DecisionSet.decisions | Where-Object recommendationId -NE $RecommendationId) + $entry
    return $entry
}

function Copy-IadDecision {
    <#
    .SYNOPSIS
        Brings the decisions of an earlier assessment of the same tenant. A decision whose evidence
        has changed becomes "to review": it is never applied silently.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$Previous, [Parameter(Mandatory = $true)]$PreviousDecisionSet)
    if ($Previous.collection.tenant.id -cne $Assessment.collection.tenant.id) { throw (New-IadException -Message 'The earlier assessment is for another tenant: its decisions cannot be used.') }
    $set = New-IadDecisionSet -AssessmentId $Assessment.assessmentId
    $known = @($Assessment.recommendations | ForEach-Object { $_.recommendationId })
    $set.decisions = @($PreviousDecisionSet.decisions | Where-Object { $_.recommendationId -cin $known })
    $set.exceptions = @(Get-IadObjectPropertyOrDefault $PreviousDecisionSet 'exceptions' @())
    $set.answers = @(Get-IadObjectPropertyOrDefault $PreviousDecisionSet 'answers' @())
    $set.aliases = @(Get-IadObjectPropertyOrDefault $PreviousDecisionSet 'aliases' @())
    $set.priorities = @(Get-IadObjectPropertyOrDefault $PreviousDecisionSet 'priorities' @() | Where-Object { $_.recommendationId -cin $known })
    return $set
}

function Set-IadPriorityChoice {
    <#
    .SYNOPSIS
        Replaces the calculated priority of a recommendation. The reason and the author are required.
        "Calculated" removes the choice. The calculated priority is never lost.
    #>
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Changes an object in memory only.')]
    param(
        [Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][string]$RecommendationId,
        [Parameter(Mandatory = $true)][ValidateSet('P1', 'P2', 'P3', 'P4', 'Calculated')][string]$Priority, [string]$Reason = '', [string]$Author = $env:USERNAME
    )
    $recommendation = $Assessment.recommendations | Where-Object recommendationId -CEQ $RecommendationId
    if ($null -eq $recommendation) { throw (New-IadException -Message "Unknown recommendation: $RecommendationId") }
    $list = @(Get-IadObjectPropertyOrDefault $DecisionSet 'priorities' @() | Where-Object recommendationId -CNE $RecommendationId)
    if ($Priority -ne 'Calculated') {
        if ([string]::IsNullOrWhiteSpace($Reason)) { throw (New-IadException -Message 'A reason is required to change a priority.') }
        if ([string]::IsNullOrWhiteSpace($Author)) { throw (New-IadException -Message 'The author of the priority is required.') }
        $list += [pscustomobject]@{ recommendationId = $RecommendationId; ruleId = $recommendation.ruleId; priority = $Priority; calculated = $recommendation.priority; reason = $Reason; author = $Author; changedAt = (Get-Date -Format 'yyyy-MM-ddTHH:mm:sszzz'); evidenceHash = $recommendation.evidenceHash }
    }
    $DecisionSet | Add-Member -NotePropertyName priorities -NotePropertyValue $list -Force
}

function Get-IadPriorityChoice {
    # A choice made on other evidence no longer counts: the calculated priority is used again.
    param([Parameter(Mandatory = $true)]$Recommendation, [Parameter(Mandatory = $true)]$DecisionSet)
    return (@(Get-IadObjectPropertyOrDefault $DecisionSet 'priorities' @()) | Where-Object { $_.recommendationId -ceq $Recommendation.recommendationId -and $_.evidenceHash -ceq $Recommendation.evidenceHash } | Select-Object -First 1)
}

function Set-IadException {
    <#
    .SYNOPSIS
        Accepts a deviation from a rule, for every object or for one recommendation. The reason, the
        author and an end date are required. The finding stays visible.
    #>
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Changes an object in memory only.')]
    param(
        [Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet,
        [Parameter(Mandatory = $true)][string]$RuleId, [string]$RecommendationId = '',
        [string]$Reason = '', [string]$Author = $env:USERNAME, [string]$ExpiresOn = ''
    )
    if (@($Assessment.rules | Where-Object id -CEQ $RuleId).Count -eq 0) { throw (New-IadException -Message "Unknown rule: $RuleId") }
    $recommendation = $null
    if ($RecommendationId) {
        $recommendation = $Assessment.recommendations | Where-Object { $_.recommendationId -CEQ $RecommendationId -and $_.ruleId -CEQ $RuleId }
        if ($null -eq $recommendation) { throw (New-IadException -Message "Recommendation $RecommendationId does not belong to rule $RuleId.") }
    }
    if ([string]::IsNullOrWhiteSpace($Reason)) { throw (New-IadException -Message 'A reason is required for an exception.') }
    if ([string]::IsNullOrWhiteSpace($Author)) { throw (New-IadException -Message 'The author of the exception is required.') }
    $date = [datetime]::MinValue
    if (-not [datetime]::TryParseExact($ExpiresOn, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$date)) { throw (New-IadException -Message 'An exception needs an end date, written yyyy-MM-dd.') }
    if ($date -lt (Get-Date).Date) { throw (New-IadException -Message 'The end date of the exception is already passed.') }
    $entry = [pscustomobject]@{ ruleId = $RuleId; recommendationId = $RecommendationId; objectName = $(if ($null -ne $recommendation) { $recommendation.objectName } else { '' }); reason = $Reason; author = $Author; createdAt = (Get-Date -Format 'yyyy-MM-ddTHH:mm:sszzz'); expiresOn = $ExpiresOn }
    $others = @(Get-IadObjectPropertyOrDefault $DecisionSet 'exceptions' @() | Where-Object { $_.ruleId -cne $RuleId -or $_.recommendationId -cne $RecommendationId })
    $DecisionSet | Add-Member -NotePropertyName exceptions -NotePropertyValue @($others + $entry) -Force
    return $entry
}

function Remove-IadException {
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Changes an object in memory only.')]
    param([Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][string]$RuleId, [string]$RecommendationId = '')
    $DecisionSet | Add-Member -NotePropertyName exceptions -NotePropertyValue @(Get-IadObjectPropertyOrDefault $DecisionSet 'exceptions' @() | Where-Object { $_.ruleId -cne $RuleId -or $_.recommendationId -cne $RecommendationId }) -Force
}

function Get-IadException {
    <#
    .SYNOPSIS
        Valid exception for a rule, or for one of its recommendations. After its end date an
        exception no longer counts.
    #>
    param([Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][string]$RuleId, [string]$RecommendationId = '')
    $today = Get-Date -Format 'yyyy-MM-dd'
    return (@(Get-IadObjectPropertyOrDefault $DecisionSet 'exceptions' @()) | Where-Object { $_.ruleId -ceq $RuleId -and $_.recommendationId -cin @('', $RecommendationId) -and [string]::CompareOrdinal($_.expiresOn, $today) -ge 0 } | Select-Object -First 1)
}

function Get-IadDecisionState {
    <#
    .SYNOPSIS
        Returns None, Accepted, Rejected, Deferred, ToReview or Excepted for a recommendation.
    #>
    [OutputType([string])]
    param([Parameter(Mandatory = $true)]$Recommendation, [Parameter(Mandatory = $true)]$DecisionSet)
    if ($null -ne (Get-IadException -DecisionSet $DecisionSet -RuleId $Recommendation.ruleId -RecommendationId $Recommendation.recommendationId)) { return 'Excepted' }
    $entry = Get-IadDecision -Recommendation $Recommendation -DecisionSet $DecisionSet
    if ($null -eq $entry) { return 'None' }
    if ($entry.evidenceHash -cne $Recommendation.evidenceHash) { return 'ToReview' }
    return [string]$entry.decision
}

function Get-IadDecision {
    param([Parameter(Mandatory = $true)]$Recommendation, [Parameter(Mandatory = $true)]$DecisionSet)
    return ($DecisionSet.decisions | Where-Object recommendationId -CEQ $Recommendation.recommendationId | Select-Object -First 1)
}

Export-ModuleMember -Function 'New-IadDecisionSet', 'Set-IadDecision', 'Copy-IadDecision', 'Get-IadDecisionState', 'Get-IadDecision', 'Set-IadException', 'Remove-IadException', 'Get-IadException', 'Set-IadPriorityChoice', 'Get-IadPriorityChoice'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDPFDQK7vV31A7J
# 1idb2azsqeP0M4YNmZa7HIMle41Se6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIF0Xx3WuTBqZzGa6ILIA0C85GGOPwCV4wrsMGVL56YCrMA0GCSqG
# SIb3DQEBAQUABIIBgKUCTGt/rRzE2OB/L5E7AuGR2FucJHWdHWsXlY9FMuWun2sL
# QhMVYVXioOb0corrjLI3V1TuiP79iK4GOp41bZvUj2sXoQM63720iPmlxdkrulj5
# +lJfnPU4VFiV0dLd60DYA4J3JqyY2P01wgSoInTa3qTCBFevb8VEj6IrJAz6ht36
# A7iuA+gsTZRxwD4zE0layggenPocT5WVx4jQsZydhtfOIOvmpjlRFzrJZBU1ego6
# XfkhVBozVD4d4aZ7GiVyc+EoZlozAWIphNqkeaB3ZWkdGYaTRAwvKgXxs4jNVQ5x
# /AENNb1jDJwIrUdmTCUvzMQwrOOx6+WmkmdoWiZ7YIyFdrL0/X2b4Vux4D011j3x
# SD9mZhPnrKNnXej7YQT2L+4PF1GaBL/jq5KJaDpf28J1jIKMNIzhFxV7k65vjiR4
# JVe1ZNweV3YBIqNbeQdJCoqHXOR/jANwNRhA2Q7oXHNu2a0mERjjUhXGvluQhQg9
# BcOlSCQ5tNwJ2MrNZaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTE5
# MzRaMC8GCSqGSIb3DQEJBDEiBCB+o2cbZFBaQA9R33bCDmRvhW42bCKxi9tlno4h
# 9wfwTTANBgkqhkiG9w0BAQEFAASCAgByeRCTFKSB5SpDqqKiMU+RMOB+wSVsGFaB
# TtfgK+TVoz0SeTSpzHJPypigluPnIYveVeIIlBzjd/Guio3eGCrpC2I4zteq6PpF
# mV2DqyoflrTzYXUHs3SCkzlyPvdulyKJTXobzaY9baK8yePUb0Ijj6qY5A07J2E5
# ayA/dWcsgB/EY76HKDqwiGCIvqkSrlwC6srL/aa6Htkh4Ux5dgntB09PyzOBuLPd
# X/1XZGIStYq1dw1j4nDGRUouh3q97Eq1zL8gtuFHFDd7ldbyRNn0096aI5auAEKq
# vye2eIDx721NVzsxDBu6gvgLxx6Cz/lPQHQ0bEKSrOgpqwpBiUKFYoQbj2RADFWS
# NlyGQCRZzNdDkhacEmfSu5YK556zu7L4ahc4625ADRLPTbyRxDH18WAjvBIZGSHT
# ln7bc6piRnFbE3jV3F7SmmH7AYaDct47obV2bxRhH4dg5iR97sQhh506L3ip2NbY
# rW8Y6vlM3PaczitK9ap7B00tF47wrIGOr//rCPx8PaCDjnatJdV9rsKbrs4z6m4i
# fk7foUGDHsCQdtJlywliIu8PVWhfoK2OWuIAhP4J9ybxUysuksfzKEoaJvnJpb6u
# 2cZuoTnp1wJodWl7Xm2mFY0ffvKCANyS2nWSQqpUWT20jOskJYGYS1zVy3nrc0j6
# ouIfaQPO1g==
# SIG # End signature block
