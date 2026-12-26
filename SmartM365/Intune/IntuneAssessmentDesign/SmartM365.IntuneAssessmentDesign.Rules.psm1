#Requires -Version 7.5
<#
.SYNOPSIS
    Rule engine of Smart Intune Assessment & Design. Missing data never gives Compliant.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

function New-IadLeaf {
    param([string]$Result, [string]$Reason, [object[]]$Arguments = @(), [object[]]$Evidence = @(), [object[]]$Gaps = @(), [string[]]$NotRead = @())
    return [pscustomobject]@{ Result = $Result; Reasons = @([pscustomobject]@{ code = $Reason; args = @($Arguments | ForEach-Object { [string]$_ }) }); Evidence = $Evidence; Gaps = $Gaps; NotRead = $NotRead }
}

function New-IadEvidence {
    param($Fact, $Observation, [string]$Target)
    return [pscustomobject]@{ factId = $Fact.id; label = $Fact.label; typeKey = $Observation.Item.TypeKey; objectId = $Observation.Item.Id; objectName = $Observation.Item.Name; current = $Observation.Value; target = $Target; exposure = $Observation.Assignment.Exposure; full = $Observation.Assignment.Full }
}

function New-IadGap {
    # Kind: Value (wrong value), Assignment (right value, not for everyone), Missing, Manual.
    param([string]$Kind, $Fact, $Observation, [string]$Target, [int]$Exposure, [string]$Subject = '')
    $item = if ($null -ne $Observation) { $Observation.Item } else { $null }
    return [pscustomobject]@{
        kind = $Kind; factId = $Fact.id; label = $Fact.label; subject = $Subject; typeKey = $Fact.typeKey
        objectId = $(if ($null -ne $item) { $item.Id } else { '' }); objectName = $(if ($null -ne $item) { $item.Name } else { '' })
        current = $(if ($null -ne $Observation) { $Observation.Value } else { '' }); target = $Target; exposure = $Exposure
    }
}

function Test-IadObservation {
    <#
    .SYNOPSIS
        Compares the observations of one fact with the expected value, assignments included.
    #>
    param([Parameter(Mandatory = $true)]$Context, [Parameter(Mandatory = $true)]$Fact, [AllowEmptyCollection()][object[]]$Observations, [string[]]$Expected, [string]$Subject = '')
    $target = $Expected -join ' / '
    $evidence = @($Observations | ForEach-Object { New-IadEvidence -Fact $Fact -Observation $_ -Target $target })
    $notRead = @($Fact.alsoPossibleIn | Where-Object { $Context.Collection.Types[$_].State -cnotin 'Read', 'Empty' -or $Context.Collection.Types[$_].Damaged -gt 0 })
    $damaged = $Context.Collection.Types[$Fact.typeKey].Damaged -gt 0
    $assigned = @($Observations | Where-Object { $_.Assignment.Exposure -gt 0 })
    $unknown = @($assigned | Where-Object { -not $_.Known })
    $good = @($assigned | Where-Object { $_.Known -and $_.Value -cin $Expected })
    $bad = @($assigned | Where-Object { $_.Known -and $_.Value -cnotin $Expected })
    $full = @($good | Where-Object { $_.Assignment.Full })
    $shown = if ($Subject) { $Subject } else { $Fact.label }

    $gaps = [Collections.Generic.List[object]]::new()
    foreach ($observation in $bad) { $gaps.Add((New-IadGap -Kind Value -Fact $Fact -Observation $observation -Target $target -Exposure $observation.Assignment.Exposure -Subject $Subject)) }
    if ($full.Count -eq 0) {
        foreach ($observation in $good) {
            # Assigned to groups only: the rest has no protection. Assigned to all: only the filter or the exclusion is left out.
            $exposure = if ($observation.Assignment.Exposure -lt 3) { 3 } elseif (@($observation.Assignment.Items | Where-Object filterMode).Count -gt 0) { 2 } else { 1 }
            $gaps.Add((New-IadGap -Kind Assignment -Fact $Fact -Observation $observation -Target $target -Exposure $exposure -Subject $Subject))
        }
    }
    if ($good.Count -gt 0 -and $gaps.Count -gt 0) { return (New-IadLeaf -Result Partial -Reason $(if ($bad.Count -gt 0) { 'MixedValues' } else { 'NotForEveryone' }) -Arguments $shown -Evidence $evidence -Gaps $gaps.ToArray() -NotRead $notRead) }
    if ($bad.Count -gt 0) { return (New-IadLeaf -Result NonCompliant -Reason 'WrongValue' -Arguments $shown, (@($bad.Value | Select-Object -Unique) -join ', ') -Evidence $evidence -Gaps $gaps.ToArray() -NotRead $notRead) }
    if ($unknown.Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'UnknownValue' -Arguments $shown -Evidence $evidence -NotRead $notRead) }
    if ($damaged) { return (New-IadLeaf -Result NotEvaluated -Reason 'DamagedObject' -Arguments $Fact.typeKey -Evidence $evidence -NotRead $notRead) }
    if ($full.Count -gt 0) { return (New-IadLeaf -Result Compliant -Reason 'Found' -Arguments $shown -Evidence $evidence -NotRead $notRead) }
    if ($notRead.Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'MaybeElsewhere' -Arguments $shown -Evidence $evidence -NotRead $notRead) }
    return (New-IadLeaf -Result NonCompliant -Reason 'NotFound' -Arguments $shown -Evidence $evidence -Gaps @(New-IadGap -Kind Missing -Fact $Fact -Observation $null -Target $target -Exposure 3 -Subject $Subject))
}

function Invoke-IadCondition {
    param([Parameter(Mandatory = $true)]$Condition, [Parameter(Mandatory = $true)]$Context)
    if ($Condition.PSObject.Properties['all']) { return (Join-IadLeaf -Leaves @(foreach ($child in @($Condition.all)) { Invoke-IadCondition -Condition $child -Context $Context })) }
    $fact = $Context.Facts | Where-Object id -CEQ $Condition.fact
    if ($fact.status -ceq 'Provisional' -and -not $Context.Collection.Fictitious) { return (New-IadLeaf -Result NotEvaluated -Reason 'ProvisionalMapping' -Arguments $fact.label) }
    $observations = @($Context.Observations[$fact.id])
    switch -CaseSensitive ($Condition.op) {
        { $_ -cin 'equals', 'in' } { return (Test-IadObservation -Context $Context -Fact $fact -Observations $observations -Expected @($Condition.value)) }
        'existsForEach' {
            $leaves = [Collections.Generic.List[object]]::new()
            foreach ($platform in $Context.Platforms) { $leaves.Add((Test-IadObservation -Context $Context -Fact $fact -Observations @($observations | Where-Object { $_.Value -ceq $platform }) -Expected $platform -Subject $platform)) }
            if (@($observations | Where-Object { -not $_.Known }).Count -gt 0) { $leaves.Add((New-IadLeaf -Result NotEvaluated -Reason 'UnknownPlatform')) }
            # Platforms deduced from the policies: one without any policy cannot be seen.
            if (-not $Context.PlatformsKnown) { $leaves.Add((New-IadLeaf -Result NotEvaluated -Reason 'PlatformsUnknown')) }
            if ($leaves.Count -eq 0) { return (New-IadLeaf -Result NotApplicable -Reason 'NoPlatform') }
            return (Join-IadLeaf -Leaves $leaves.ToArray())
        }
        'none' {
            $type = $Context.Collection.Types[$fact.typeKey]
            if ($observations.Count -eq 0 -and $type.Damaged -eq 0) { return (New-IadLeaf -Result NotApplicable -Reason 'NoObject') }
            $evidence = [Collections.Generic.List[object]]::new()
            $gaps = [Collections.Generic.List[object]]::new()
            foreach ($observation in $observations) {
                if (-not $observation.Known) { continue }
                $signs = @($observation.Item.Contents | ForEach-Object { $_.indicators })
                if ($signs.Count -eq 0) { continue }
                $observation.Value = (@($signs | ForEach-Object { '{0} (L{1})' -f $_.form, $_.line }) -join ', ')
                $evidence.Add((New-IadEvidence -Fact $fact -Observation $observation -Target ''))
                $gaps.Add((New-IadGap -Kind Manual -Fact $fact -Observation $observation -Exposure $observation.Assignment.Exposure))
            }
            if ($gaps.Count -gt 0) { return (New-IadLeaf -Result ManualCheck -Reason 'SignFound' -Arguments $gaps.Count -Evidence $evidence.ToArray() -Gaps $gaps.ToArray()) }
            if ($type.Damaged -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'DamagedObject' -Arguments $fact.typeKey) }
            if (@($observations | Where-Object { -not $_.Known }).Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'ContentNotRead') }
            return (New-IadLeaf -Result Compliant -Reason 'NoSign' -Arguments $observations.Count)
        }
        default { throw (New-IadException -Message "Unknown operator '$($Condition.op)'.") }
    }
}

function Join-IadLeaf {
    <#
    .SYNOPSIS
        Result of several conditions that must all be met. A gap that was read is always kept; without
        a gap, a condition that could not be evaluated prevents Compliant.
    #>
    param([Parameter(Mandatory = $true)][object[]]$Leaves)
    if ($Leaves.Count -eq 1) { return $Leaves[0] }
    $results = @($Leaves.Result)
    $result = if ($results -ccontains 'Partial' -or ($results -ccontains 'NonCompliant' -and $results -ccontains 'Compliant')) { 'Partial' }
    elseif ($results -ccontains 'NonCompliant') { 'NonCompliant' }
    elseif ($results -ccontains 'ManualCheck') { 'ManualCheck' }
    elseif ($results -ccontains 'NotEvaluated') { 'NotEvaluated' }
    elseif ($results -ccontains 'Compliant') { 'Compliant' }
    else { 'NotApplicable' }
    return [pscustomobject]@{ Result = $result; Reasons = @($Leaves | ForEach-Object { $_.Reasons }); Evidence = @($Leaves | ForEach-Object { $_.Evidence }); Gaps = @($Leaves | ForEach-Object { $_.Gaps }); NotRead = @($Leaves | ForEach-Object { $_.NotRead } | Select-Object -Unique) }
}

function Invoke-IadRule {
    <#
    .SYNOPSIS
        Applies one rule and returns its finding, with the gaps used to build the recommendations.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Rule, [Parameter(Mandatory = $true)]$Context)
    $leaf = $null
    foreach ($key in @($Rule.requires.data)) {
        $state = $Context.Collection.Types[$key].State
        if ($state -cnotin 'Read', 'Empty') { $leaf = New-IadLeaf -Result NotEvaluated -Reason 'TypeNotRead' -Arguments $key, $state -NotRead $key; break }
    }
    $platform = if ($null -ne $Rule.appliesWhen) { [string]$Rule.appliesWhen.platformPresent } else { '' }
    if ($null -eq $leaf -and $platform -and $platform -cnotin $Context.Platforms) {
        $leaf = if ($Context.PlatformsKnown) { New-IadLeaf -Result NotApplicable -Reason 'PlatformAbsent' -Arguments $platform } else { New-IadLeaf -Result NotEvaluated -Reason 'PlatformsUnknown' }
    }
    if ($null -eq $leaf) { $leaf = Invoke-IadCondition -Condition $Rule.condition -Context $Context }
    return [pscustomobject]@{
        findingId = 'F-' + $Rule.id; ruleId = $Rule.id; ruleVersion = $Rule.version; domain = $Rule.domain; severity = $Rule.severity
        result = $leaf.Result; reasons = @($leaf.Reasons); evidence = @($leaf.Evidence); gaps = @($leaf.Gaps)
        coverage = [pscustomobject]@{ complete = (@($leaf.NotRead).Count -eq 0 -and $leaf.Result -cne 'NotEvaluated'); typesNotRead = @($leaf.NotRead) }
        exceptionId = $null
    }
}

Export-ModuleMember -Function 'Invoke-IadRule'
