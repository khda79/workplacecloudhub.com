#Requires -Version 7.5
<#
.SYNOPSIS
    Decisions of Smart Intune Assessment & Design. A decision is kept locally: nothing is applied to a tenant.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

function New-IadDecisionSet {
    param([Parameter(Mandatory = $true)][string]$AssessmentId)
    return [pscustomobject]@{ schemaVersion = (Get-IadToolInfo).DecisionSchemaVersion; kind = 'IadDecisions'; assessmentId = $AssessmentId; decisions = @(); exceptions = @(); priorities = @(); aliases = @() }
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
