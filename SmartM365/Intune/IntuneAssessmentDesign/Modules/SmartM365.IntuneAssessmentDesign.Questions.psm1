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

Export-ModuleMember -Function 'Get-IadAnswer', 'Set-IadAnswer', 'Get-IadQuestion', 'Get-IadAnsweredAssessment'
