#Requires -Version 7.5
<#
.SYNOPSIS
    Recommendations of Smart Intune Assessment & Design: grouping of the gaps, priority and order.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Decisions.psm1') -Scope Local

function Get-IadPriority {
    <#
    .SYNOPSIS
        Risk 4 to 1 (severity), Exposure 3 to 0, Urgency 3, 1 or 0.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)][ValidateRange(1, 4)][int]$Risk,
        [Parameter(Mandatory = $true)][ValidateRange(0, 3)][int]$Exposure,
        [ValidateSet(0, 1, 3)][int]$Urgency = 0,
        [switch]$ServiceUsed
    )
    if (($Risk -eq 4 -and $Exposure -ge 2) -or ($Urgency -eq 3 -and $ServiceUsed)) { return 'P1' }
    if (($Risk -eq 3 -and $Exposure -ge 2) -or $Risk -eq 4) { return 'P2' }
    if ($Risk -ge 2) { return 'P3' }
    return 'P4'
}

function New-IadRecommendation {
    <#
    .SYNOPSIS
        Builds the recommendations of all findings, sorted by Get-IadRecommendationOrder.
        The id depends only on the tenant, the rule and the object, so a decision can be kept.
    .PARAMETER ManagedPlatform
        Platforms that have devices, when they were counted. A rule for other platforms only touches
        no device today: its exposure is 0 and its date is not urgent.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Findings, [Parameter(Mandatory = $true)][object[]]$Rules, [Parameter(Mandatory = $true)][string]$TenantId, [AllowNull()][string[]]$ManagedPlatform = $null, [switch]$PlatformsKnown)
    $riskOf = @{ Critical = 4; High = 3; Medium = 2; Low = 1 }
    $list = foreach ($finding in $Findings) {
        if (@($finding.gaps).Count -eq 0) { continue }
        $rule = $Rules | Where-Object id -CEQ $finding.ruleId
        $used = -not $PlatformsKnown -or 'All' -cin @($rule.platforms) -or @($rule.platforms | Where-Object { $_ -cin @($ManagedPlatform) }).Count -gt 0
        # Grouped: one recommendation for all the objects, for the housekeeping rules.
        $grouped = [bool](Get-IadObjectPropertyOrDefault $rule 'grouped' $false)
        foreach ($group in @($finding.gaps | Group-Object -CaseSensitive -Property { if ($grouped) { 'all' } elseif ($_.objectId) { $_.objectId } else { 'missing:' + $_.subject } })) {
            $gaps = @($group.Group)
            $risk = $riskOf[$rule.severity]
            $exposure = if ($used) { ($gaps.exposure | Measure-Object -Maximum).Maximum } else { 0 }
            # Urgency: 3 when a date is passed or within 30 days, 1 within 60 days.
            $days = @($gaps | ForEach-Object { Get-IadObjectPropertyOrDefault $_ 'daysLeft' $null } | Where-Object { $null -ne $_ } | Sort-Object)
            $urgency = if ($days.Count -eq 0) { 0 } elseif ($days[0] -le 30) { 3 } elseif ($days[0] -le 60) { 1 } else { 0 }
            $changes = @($gaps | ForEach-Object { $change = [ordered]@{ kind = $_.kind; factId = $_.factId; label = $_.label; subject = $_.subject; current = $_.current; target = $_.target }; if ($grouped) { $change.object = $_.objectName }; $change })
            $proof = ConvertTo-IadJson -Compress -InputObject ([ordered]@{ rule = $rule.id; object = $group.Name; exposure = $exposure; changes = $changes })
            [pscustomobject]@{
                recommendationId = 'R-' + (Get-IadTextSha256 -Text ($TenantId + '|' + $rule.id + '|' + $group.Name)).Substring(0, 12)
                ruleId = $rule.id; findingId = $finding.findingId; result = $finding.result; domain = $rule.domain; platforms = @(if ($gaps[0].subject) { $gaps[0].subject } else { $rule.platforms }); origin = $rule.origin
                priority = (Get-IadPriority -Risk $risk -Exposure $exposure -Urgency $urgency -ServiceUsed:$used); calculation = [ordered]@{ risk = $risk; exposure = $exposure; urgency = $urgency }; grouped = $grouped
                quickWin = ($rule.remediation.effort -ceq 'S' -and $rule.remediation.userImpact -ceq 'Low'); effort = $rule.remediation.effort; userImpact = $rule.remediation.userImpact
                typeKey = $gaps[0].typeKey; objectId = $(if ($grouped) { '' } else { $gaps[0].objectId }); objectName = $(if ($grouped) { '' } else { $gaps[0].objectName }); changes = $changes
                evidenceHash = (Get-IadTextSha256 -Text $proof); order = 0
            }
        }
    }
    return (Get-IadRecommendationOrder -Recommendation @($list) -Rules $Rules)
}

function Get-IadRecommendationOrder {
    <#
    .SYNOPSIS
        Proposed order: priority, quick wins, effort. A recommendation comes after those of the rules
        it depends on.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Recommendation, [Parameter(Mandatory = $true)][object[]]$Rules)
    $dependsOn = @{}
    foreach ($rule in $Rules) { $dependsOn[$rule.id] = @($rule.remediation.dependsOn) }
    $waiting = [Collections.Generic.List[object]]@($Recommendation | Sort-Object -Property priority, @{ Expression = 'quickWin'; Descending = $true }, @{ Expression = { 'SML'.IndexOf($_.effort) } }, ruleId, objectName, recommendationId)
    $sorted = [Collections.Generic.List[object]]::new()
    while ($waiting.Count -gt 0) {
        $open = [Collections.Generic.HashSet[string]]::new([string[]]@($waiting | ForEach-Object ruleId))
        $index = 0
        for ($i = 0; $i -lt $waiting.Count; $i++) { if (@($dependsOn[$waiting[$i].ruleId] | Where-Object { $_ -and $open.Contains($_) }).Count -eq 0) { $index = $i; break } }
        $waiting[$index].order = $sorted.Count + 1
        $sorted.Add($waiting[$index]); $waiting.RemoveAt($index)
    }
    return , $sorted.ToArray()
}

function Get-IadRankedRecommendation {
    <#
    .SYNOPSIS
        Recommendations with the priorities chosen by a person, in the proposed order. The calculated
        priority stays in calculatedPriority. The assessment is not changed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet)
    $copies = @(foreach ($recommendation in @($Assessment.recommendations)) {
            $copy = $recommendation | Select-Object -Property *
            $choice = Get-IadPriorityChoice -Recommendation $recommendation -DecisionSet $DecisionSet
            $copy | Add-Member -NotePropertyMembers ([ordered]@{ calculatedPriority = $recommendation.priority; priorityChoice = $choice })
            if ($null -ne $choice) { $copy.priority = $choice.priority }
            $copy
        })
    return (Get-IadRecommendationOrder -Recommendation $copies -Rules @($Assessment.rules))
}

function Get-IadScore {
    <#
    .SYNOPSIS
        Score of each domain for one origin of rules. Points: Critical 8, High 4, Medium 2, Low 1;
        Partial counts half. Rules not applicable, accepted exceptions and
        rules that only a person can check are left out. The part not
        evaluated is always given; above 30 % there is no score.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet, [string]$Origin = 'Microsoft')
    $weightOf = @{ Critical = 8; High = 4; Medium = 2; Low = 1 }
    $lines = foreach ($finding in @($Assessment.findings)) {
        $rule = $Assessment.rules | Where-Object id -CEQ $finding.ruleId
        if ($rule.origin -cne $Origin) { continue }
        # A whole rule that is accepted as an exception; an exception on one object does not change the score.
        $excepted = $null -ne (Get-IadException -DecisionSet $DecisionSet -RuleId $finding.ruleId)
        [pscustomobject]@{ Domain = $finding.domain; Result = $finding.result; Weight = $weightOf[$finding.severity]; Excepted = $excepted; Manual = ((Get-IadPropertyText -InputObject $rule -Path 'condition.op') -ceq 'ask' -or ($finding.result -ceq 'ManualCheck' -and @($finding.reasons | Where-Object code -CIn 'ManualOnly', 'DeclaredManual').Count -gt 0)) }
    }
    foreach ($domain in @('') + @($lines | ForEach-Object Domain | Select-Object -Unique)) {
        $rows = @($lines | Where-Object { -not $domain -or $_.Domain -ceq $domain })
        $counted = @($rows | Where-Object { -not $_.Excepted -and -not $_.Manual -and $_.Result -cne 'NotApplicable' })
        $known = @($counted | Where-Object Result -CIn 'Compliant', 'Partial', 'NonCompliant')
        $total = 0; $sure = 0; $points = 0
        foreach ($row in $counted) { $total += $row.Weight }
        foreach ($row in $known) { $sure += $row.Weight; $points += $row.Weight * $(switch ($row.Result) { 'Compliant' { 1 } 'Partial' { 0.5 } default { 0 } }) }
        $open = if ($total -gt 0) { [int][Math]::Round(100 * ($total - $sure) / $total) } else { 0 }
        [pscustomobject]@{
            domain = $domain; rules = $rows.Count; evaluated = $known.Count; notEvaluated = $counted.Count - $known.Count
            notApplicable = @($rows | Where-Object { -not $_.Excepted -and $_.Result -ceq 'NotApplicable' }).Count; excepted = @($rows | Where-Object Excepted).Count
            manual = @($rows | Where-Object { $_.Manual -and -not $_.Excepted -and $_.Result -cne 'NotApplicable' }).Count
            notEvaluatedPercent = $open; score = $(if ($sure -gt 0 -and $open -le 30) { [int][Math]::Round(100 * $points / $sure) } else { $null })
        }
    }
}

Export-ModuleMember -Function 'Get-IadPriority', 'New-IadRecommendation', 'Get-IadRankedRecommendation', 'Get-IadScore'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBt0NKY1IaHsyYt
# lpDi90GjTf6W52zqrgO7wXdy8yF2KKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINtW403SpPZh3MI7veV238AswdUBx7RsoDmbErsJybHNMA0GCSqG
# SIb3DQEBAQUABIIBgBfSfznngl+xsEOTyVL2Nl0RFmrHAPSHjqR97eCrPrBf6Mgh
# CkNeHGtNb1dkEjCtuHjDkOzeNamgHdYB16dB/JlGgaV7Zixrje690L7SGqSF074L
# 78vsXsMYul66v1OYnyY98UHrd/L/1qkd20Hl8wPZg1+7zvFR2dot5dP/HrfcD/Za
# 7FjGGx5UpFPda6Hlm0XLCI+Ec9VfmkzhcZs2oRF9/lm3JYqyOwbiiEgGijvidCxs
# VhQRRHsvVlguVSZD/HzOz4L1vbg5nHpmpGF7eqUI2K/UwVDWCF7tu3SPrcPhP2cl
# koTgs7P8abu9qHanWYbV3+nfkjrUXFNBl9+rrlNt0EHNRzqHEKciMLG4t9MXhbR1
# YZpyhlHBe4o63qTqYDZEsRxjBy500tbU4bIfEzPoeCiSL4IJDdHQhPb5s/wv4T1Q
# qUFYSXGNFJXvtO6it5aYfSL1jMtIa/XPZ1KT8bpBPAp8oSSutxIVRPmcEyAZn0Ce
# tLGHVFDFCqZAfFX9sKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTE5
# MzZaMC8GCSqGSIb3DQEJBDEiBCBP7a8NhUNJ+g0QTwVEr1HuhZFU3WaIsCm/SYAo
# /59iwzANBgkqhkiG9w0BAQEFAASCAgCbFg12T33qsMsZ9OySKhKd+n/4mj6IZeV/
# dBwljNlA0oHfO0zIknSNJN96Xhu8LySFvrTam7T2AplPg7xSAz0Dh954C1h0bv2h
# E8FGTFbdKMQJq2LA9gEMZY/EJIPEMbpj6oHzvEXzd2ITyDlER8VJ0P9wN0yoqSvi
# Ypds8Jr7US60zDKJuw4yRHLyVNluuSS0GcPFascUtuIo7O1GFmFiEyB//odi5BaK
# Uw7R3yU0k+uWbPVtPeQHTo1xS85xOLSd+aaRd6Dn4EtkMLijrriqkuquZxtnLptn
# YhyXldSpe4XdgZR13T6az5lE4/w5kfiY+GdSbhMS2264ovNTeDgqpFktiucuAD8Q
# xtn+KFsfD434tc0dfizwDN5CZrrGrZT1HgEw9d0+lg9HYPvBVhzuYujdE4hC6HA7
# 0wRJ0XB+x0wWIK6NMoXq1492vk6ZzWLfteM30BmO2MHarQfIrE+KiO2tPpB/OoUz
# xUx9z0Zp3hErPFSXlg1xaAYsIT8q5RwPHtZBdCI5SdORWpXhSZhnRTvl+zfXJrPc
# jW8Sycem3gZCRfpc8nL1Wot4EZ4BxVAbNQ7brA0ZTl41fSpBmMBFklQWls4cGKim
# 7hfi0DgcwwSEo+N4kJBtK/6JNiBkjmsHE5u0n06AzfNHHzO0cnsvgeBY+v/7/XZa
# te9HUxT2gw==
# SIG # End signature block
