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
        Builds the recommendations of all findings, sorted: priority, quick wins, effort.
        The id depends only on the tenant, the rule and the object, so a decision can be kept.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Findings, [Parameter(Mandatory = $true)][object[]]$Rules, [Parameter(Mandatory = $true)][string]$TenantId)
    $riskOf = @{ Critical = 4; High = 3; Medium = 2; Low = 1 }
    $list = foreach ($finding in $Findings) {
        if (@($finding.gaps).Count -eq 0) { continue }
        $rule = $Rules | Where-Object id -CEQ $finding.ruleId
        foreach ($group in @($finding.gaps | Group-Object -CaseSensitive -Property { if ($_.objectId) { $_.objectId } else { 'missing:' + $_.subject } })) {
            $gaps = @($group.Group)
            $risk = $riskOf[$rule.severity]
            $exposure = ($gaps.exposure | Measure-Object -Maximum).Maximum
            $changes = @($gaps | ForEach-Object { [ordered]@{ kind = $_.kind; factId = $_.factId; label = $_.label; subject = $_.subject; current = $_.current; target = $_.target } })
            $proof = ConvertTo-IadJson -Compress -InputObject ([ordered]@{ rule = $rule.id; object = $group.Name; exposure = $exposure; changes = $changes })
            [pscustomobject]@{
                recommendationId = 'R-' + (Get-IadTextSha256 -Text ($TenantId + '|' + $rule.id + '|' + $group.Name)).Substring(0, 12)
                ruleId = $rule.id; findingId = $finding.findingId; result = $finding.result; domain = $rule.domain; platforms = @(if ($gaps[0].subject) { $gaps[0].subject } else { $rule.platforms }); origin = $rule.origin
                priority = (Get-IadPriority -Risk $risk -Exposure $exposure); calculation = [ordered]@{ risk = $risk; exposure = $exposure; urgency = 0 }
                quickWin = ($rule.remediation.effort -ceq 'S' -and $rule.remediation.userImpact -ceq 'Low'); effort = $rule.remediation.effort; userImpact = $rule.remediation.userImpact
                typeKey = $gaps[0].typeKey; objectId = $gaps[0].objectId; objectName = $gaps[0].objectName; changes = $changes
                evidenceHash = (Get-IadTextSha256 -Text $proof); order = 0
            }
        }
    }
    $sorted = @($list | Sort-Object -Property priority, @{ Expression = 'quickWin'; Descending = $true }, @{ Expression = { 'SML'.IndexOf($_.effort) } }, ruleId, objectName, recommendationId)
    for ($i = 0; $i -lt $sorted.Count; $i++) { $sorted[$i].order = $i + 1 }
    return , $sorted
}

Export-ModuleMember -Function 'Get-IadPriority', 'New-IadRecommendation'
