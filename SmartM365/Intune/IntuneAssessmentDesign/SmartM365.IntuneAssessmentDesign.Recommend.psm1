#Requires -Version 7.5
<#
.SYNOPSIS
    Recommendations of Smart Intune Assessment & Design: grouping of the gaps, priority and order.

.VERSION
    0.1.0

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
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Findings, [Parameter(Mandatory = $true)][object[]]$Rules, [Parameter(Mandatory = $true)][string]$TenantId)
    $riskOf = @{ Critical = 4; High = 3; Medium = 2; Low = 1 }
    $list = foreach ($finding in $Findings) {
        if (@($finding.gaps).Count -eq 0) { continue }
        $rule = $Rules | Where-Object id -CEQ $finding.ruleId
        # Grouped: one recommendation for all the objects, for the housekeeping rules.
        $grouped = [bool](Get-IadObjectPropertyOrDefault $rule 'grouped' $false)
        foreach ($group in @($finding.gaps | Group-Object -CaseSensitive -Property { if ($grouped) { 'all' } elseif ($_.objectId) { $_.objectId } else { 'missing:' + $_.subject } })) {
            $gaps = @($group.Group)
            $risk = $riskOf[$rule.severity]
            $exposure = ($gaps.exposure | Measure-Object -Maximum).Maximum
            # Urgency: 3 when a date is passed or within 30 days, 1 within 60 days.
            $days = @($gaps | ForEach-Object { Get-IadObjectPropertyOrDefault $_ 'daysLeft' $null } | Where-Object { $null -ne $_ } | Sort-Object)
            $urgency = if ($days.Count -eq 0) { 0 } elseif ($days[0] -le 30) { 3 } elseif ($days[0] -le 60) { 1 } else { 0 }
            $changes = @($gaps | ForEach-Object { $change = [ordered]@{ kind = $_.kind; factId = $_.factId; label = $_.label; subject = $_.subject; current = $_.current; target = $_.target }; if ($grouped) { $change.object = $_.objectName }; $change })
            $proof = ConvertTo-IadJson -Compress -InputObject ([ordered]@{ rule = $rule.id; object = $group.Name; exposure = $exposure; changes = $changes })
            [pscustomobject]@{
                recommendationId = 'R-' + (Get-IadTextSha256 -Text ($TenantId + '|' + $rule.id + '|' + $group.Name)).Substring(0, 12)
                ruleId = $rule.id; findingId = $finding.findingId; result = $finding.result; domain = $rule.domain; platforms = @(if ($gaps[0].subject) { $gaps[0].subject } else { $rule.platforms }); origin = $rule.origin
                priority = (Get-IadPriority -Risk $risk -Exposure $exposure -Urgency $urgency -ServiceUsed); calculation = [ordered]@{ risk = $risk; exposure = $exposure; urgency = $urgency }; grouped = $grouped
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
        [pscustomobject]@{ Domain = $finding.domain; Result = $finding.result; Weight = $weightOf[$finding.severity]; Excepted = $excepted; Manual = ((Get-IadPropertyText -InputObject $rule -Path 'condition.op') -ceq 'ask' -or ($finding.result -ceq 'ManualCheck' -and @($finding.reasons | ForEach-Object code) -ccontains 'ManualOnly')) }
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
