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
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Catalog.psm1') -Scope Local

function New-IadLeaf {
    param([string]$Result, [string]$Reason, [object[]]$Arguments = @(), [object[]]$Evidence = @(), [object[]]$Gaps = @(), [string[]]$NotRead = @())
    return [pscustomobject]@{ Result = $Result; Reasons = @([pscustomobject]@{ code = $Reason; args = @($Arguments | ForEach-Object { if ($null -ne $_ -and $_.PSObject.Properties['fr']) { $_ } else { [string]$_ } }) }); Evidence = $Evidence; Gaps = $Gaps; NotRead = $NotRead }
}

function New-IadEvidence {
    param($Fact, $Observation, [string]$Target)
    return [pscustomobject]@{ factId = $Fact.id; label = $Fact.label; typeKey = $Observation.Item.TypeKey; objectId = $Observation.Item.Id; objectName = $Observation.Item.Name; current = $Observation.Value; target = $Target; exposure = $Observation.Assignment.Exposure; full = $Observation.Assignment.Full }
}

function New-IadGap {
    # Kind: Value (wrong value), Assignment (right value, not for everyone), Missing, Manual.
    param([string]$Kind, $Fact, $Observation, [string]$Target, [int]$Exposure, [string]$Subject = '', [AllowNull()]$DaysLeft = $null)
    $item = if ($null -ne $Observation) { $Observation.Item } else { $null }
    return [pscustomobject]@{
        kind = $Kind; factId = $Fact.id; label = $Fact.label; subject = $Subject; typeKey = $Fact.typeKey
        objectId = $(if ($null -ne $item) { $item.Id } else { '' }); objectName = $(if ($null -ne $item) { $item.Name } else { '' })
        current = $(if ($null -ne $Observation) { $Observation.Value } else { '' }); target = $Target; exposure = $Exposure; daysLeft = $DaysLeft
    }
}

function Test-IadObservation {
    <#
    .SYNOPSIS
        Compares the observations of one fact with the expected value, assignments included.
    #>
    param([Parameter(Mandatory = $true)]$Context, [Parameter(Mandatory = $true)]$Fact, [AllowEmptyCollection()][object[]]$Observations, [string[]]$Expected, [string]$Subject = '', [string]$AssignedTo = 'Broad')
    $target = $Expected -join ' / '
    $evidence = @($Observations | ForEach-Object { New-IadEvidence -Fact $Fact -Observation $_ -Target $target })
    $notRead = @($Fact.alsoPossibleIn | Where-Object { $Context.Collection.Types[$_].State -cnotin 'Read', 'Empty' -or $Context.Collection.Types[$_].Damaged -gt 0 })
    $damaged = $Context.Collection.Types[$Fact.typeKey].Damaged -gt 0
    $assigned = @($Observations | Where-Object { $_.Assignment.Exposure -gt 0 })
    $unknown = @($assigned | Where-Object { -not $_.Known })
    $good = @($assigned | Where-Object { $_.Known -and $_.Value -cin $Expected })
    $bad = @($assigned | Where-Object { $_.Known -and $_.Value -cnotin $Expected })
    # Any: one assignment is enough, because these policies are normally given to groups.
    $full = @($good | Where-Object { $_.Assignment.Full -or $AssignedTo -ceq 'Any' })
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

function Test-IadValue {
    <#
    .SYNOPSIS
        Compares one value with the test of a condition: value, atLeast, atMost or daysAhead.
        Returns Pass and, for a date, the days left. An empty value never passes.
    #>
    param([AllowEmptyString()][string]$Value, [Parameter(Mandatory = $true)]$Condition, [datetime]$Reference)
    $left = $null
    $pass = $false
    if ($Condition.PSObject.Properties['daysAhead']) {
        $date = ConvertTo-IadUtcDate -Value $Value
        if ($null -ne $date) { $left = [int][Math]::Floor(($date - $Reference).TotalDays); $pass = $left -gt $Condition.daysAhead }
    }
    elseif ($Condition.PSObject.Properties['value']) { $pass = $Value -ne '' -and $Value -in @($Condition.value) }
    elseif ($Condition.PSObject.Properties['notValue']) { $pass = $Value -notin @($Condition.notValue) }
    elseif ($Condition.PSObject.Properties['atLeast'] -or $Condition.PSObject.Properties['atMost']) {
        $number = 0
        if ([double]::TryParse($Value, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$number)) { $pass = if ($Condition.PSObject.Properties['atLeast']) { $number -ge $Condition.atLeast } else { $number -le $Condition.atMost } }
    }
    else { $pass = $Value -ne '' }
    return [pscustomobject]@{ Pass = $pass; DaysLeft = $left }
}

function Test-IadObjectFact {
    <#
    .SYNOPSIS
        exists: an object must be there and assigned. absent: no such object. every: each object must
        have the right value. assignedTo None: the assignment does not matter.
    #>
    param([Parameter(Mandatory = $true)]$Context, [Parameter(Mandatory = $true)]$Fact, [AllowEmptyCollection()][object[]]$Observations, [Parameter(Mandatory = $true)]$Condition)
    $anywhere = (Get-IadObjectPropertyOrDefault $Condition 'assignedTo' 'Any') -ceq 'None'
    $places = @($Fact.typeKey) + @(Get-IadObjectPropertyOrDefault $Fact 'alsoIn' @()) + @(Get-IadObjectPropertyOrDefault $Fact 'alsoPossibleIn' @())
    $notRead = @($places | Select-Object -Unique | Where-Object { $Context.Collection.Types[$_].State -cnotin 'Read', 'Empty' -or $Context.Collection.Types[$_].Damaged -gt 0 })
    $used = @($Observations | Where-Object { $anywhere -or $_.Assignment.Exposure -gt 0 })
    $evidence = @($used | ForEach-Object { New-IadEvidence -Fact $Fact -Observation $_ -Target '' })
    # Without the list of groups, every group would look deleted.
    if ((Get-IadObjectPropertyOrDefault $Fact 'needsGroups' $false) -and $used.Count -gt 0 -and $Context.Collection.Groups.Count -eq 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'GroupsNotRead') }
    if ($Condition.op -ceq 'exists') {
        if ($used.Count -gt 0) { return (New-IadLeaf -Result Compliant -Reason $(if ($anywhere) { 'ExistsAnywhere' } else { 'Exists' }) -Arguments $Fact.label -Evidence $evidence -NotRead $notRead) }
        if ($notRead.Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'MaybeElsewhere' -Arguments $Fact.label -NotRead $notRead) }
        # Objects of a format that is not searched can hold the same protection.
        $doubt = @(Get-IadObjectPropertyOrDefault $Fact 'doubtWhen' @() | Where-Object { $Context.Collection.Types[$_].Count -gt 0 -or $Context.Collection.Types[$_].State -cnotin 'Read', 'Empty' })
        if ($doubt.Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'OldFormat' -Arguments $Fact.label -NotRead @()) }
        if ($Observations.Count -gt 0) {
            $gaps = @($Observations | ForEach-Object { New-IadGap -Kind Assignment -Fact $Fact -Observation $_ -Exposure 3 })
            return (New-IadLeaf -Result NonCompliant -Reason 'ExistsUnassigned' -Arguments $Fact.label -Gaps $gaps)
        }
        return (New-IadLeaf -Result NonCompliant -Reason 'NotFound' -Arguments $Fact.label -Gaps @(New-IadGap -Kind Missing -Fact $Fact -Observation $null -Exposure 3))
    }
    $exposureOf = { param($o) if ($anywhere) { [int](Get-IadObjectPropertyOrDefault $Condition 'exposure' 3) } else { $o.Assignment.Exposure } }
    if ($Condition.op -ceq 'absent') {
        if ($used.Count -gt 0) { return (New-IadLeaf -Result $(if ($Condition.PSObject.Properties['onFail']) { $Condition.onFail } else { 'NonCompliant' }) -Reason 'Unwanted' -Arguments $Fact.label, $used.Count -Evidence $evidence -Gaps @($used | ForEach-Object { New-IadGap -Kind Value -Fact $Fact -Observation $_ -Exposure (& $exposureOf $_) }) -NotRead $notRead) }
        if ($notRead.Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'MaybeElsewhere' -Arguments $Fact.label -NotRead $notRead) }
        return (New-IadLeaf -Result Compliant -Reason 'NoneFound' -Arguments $Fact.label)
    }
    if ($used.Count -eq 0) {
        if ($notRead.Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'MaybeElsewhere' -Arguments $Fact.label -NotRead $notRead) }
        return (New-IadLeaf -Result NotApplicable -Reason 'NothingToCheck' -Arguments $Fact.label)
    }
    $target = if ($Condition.PSObject.Properties['value']) { @($Condition.value) -join ' / ' } elseif ($Condition.PSObject.Properties['atLeast']) { '>= ' + $Condition.atLeast } elseif ($Condition.PSObject.Properties['atMost']) { '<= ' + $Condition.atMost } else { '' }
    $gaps = [Collections.Generic.List[object]]::new()
    $unknown = 0
    foreach ($observation in $used) {
        if (-not $observation.Known) { $unknown++; continue }
        $check = Test-IadValue -Value $observation.Value -Condition $Condition -Reference $Context.Reference
        if (-not $check.Pass) { $gaps.Add((New-IadGap -Kind Value -Fact $Fact -Observation $observation -Target $target -Exposure (& $exposureOf $observation) -DaysLeft $check.DaysLeft)) }
    }
    foreach ($item in $evidence) { $item.target = $target }
    if ($gaps.Count -gt 0) {
        $onFail = [string](Get-IadObjectPropertyOrDefault $Condition 'onFail' '')
        $result = if ($onFail) { $onFail } elseif ($gaps.Count -lt $used.Count) { 'Partial' } else { 'NonCompliant' }
        return (New-IadLeaf -Result $result -Reason 'SomeWrong' -Arguments $Fact.label, $gaps.Count, $used.Count -Evidence $evidence -Gaps $gaps.ToArray() -NotRead $notRead)
    }
    if ($unknown -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'PropertyMissing' -Arguments $Fact.label -Evidence $evidence -NotRead $notRead) }
    if ($notRead.Count -gt 0 -and @($notRead | Where-Object { $Context.Collection.Types[$_].Damaged -gt 0 -or $_ -in @($Fact.typeKey) }).Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'DamagedObject' -Arguments $notRead[0] -Evidence $evidence -NotRead $notRead) }
    return (New-IadLeaf -Result Compliant -Reason 'AllRight' -Arguments $Fact.label, $used.Count -Evidence $evidence -NotRead $notRead)
}

function Test-IadNoConflict {
    <#
    .SYNOPSIS
        Same setting with several values for the same target. A possible conflict, between different
        groups, must be checked by a person: the members of the groups are not read.
    #>
    param([Parameter(Mandatory = $true)]$Context)
    $all = @($Context.Conflicts | Where-Object kind -CEQ 'Conflict')
    $certain = @($all | Where-Object certain)
    if ($certain.Count -gt 0) {
        $gaps = foreach ($conflict in $certain) {
            $label = if ($conflict.label) { $conflict.label } else { @($conflict.path) -join ' > ' }
            $values = @($conflict.objects | ForEach-Object { '{0}: {1}' -f $_.name, $_.value }) -join '; '
            $fact = [pscustomobject]@{ id = ''; label = $label; typeKey = $conflict.objects[0].typeKey }
            $gap = New-IadGap -Kind Value -Fact $fact -Observation $null -Exposure 2
            $gap.objectName = $label; $gap.current = $values
            $gap
        }
        return (New-IadLeaf -Result NonCompliant -Reason 'ConflictFound' -Arguments $certain.Count -Gaps @($gaps))
    }
    # Only the types that hold settings matter here.
    $missing = @((Get-IadCatalog).types | Where-Object { $_.chapter -cin 'Configuration', 'EndpointSecurity', 'Compliance' -and ($Context.Collection.Types[$_.key].State -cnotin 'Read', 'Empty' -or $Context.Collection.Types[$_.key].Damaged -gt 0) } | ForEach-Object key)
    if ($missing.Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'CollectionIncomplete' -NotRead $missing) }
    if ($all.Count -gt 0) { return (New-IadLeaf -Result ManualCheck -Reason 'ConflictPossible' -Arguments $all.Count) }
    return (New-IadLeaf -Result Compliant -Reason 'NoConflict')
}

function Select-IadLeaf {
    <#
    .SYNOPSIS
        Result of several conditions when one is enough. A condition that could not be evaluated
        prevents NonCompliant: the protection can be there.
    #>
    param([Parameter(Mandatory = $true)][object[]]$Leaves)
    foreach ($name in 'Compliant', 'Partial', 'NotEvaluated', 'ManualCheck', 'NonCompliant', 'NotApplicable') {
        $found = @($Leaves | Where-Object Result -CEQ $name)
        if ($found.Count -eq 0) { continue }
        if ($name -cin 'NonCompliant', 'NotEvaluated') {
            # One change is enough: the first way of the rule is proposed.
            return [pscustomobject]@{ Result = $name; Reasons = @($found | ForEach-Object { $_.Reasons }); Evidence = @($Leaves | ForEach-Object { $_.Evidence }); Gaps = @(if ($name -ceq 'NonCompliant') { $found[0].Gaps }); NotRead = @($Leaves | ForEach-Object { $_.NotRead } | Select-Object -Unique) }
        }
        return $found[0]
    }
}

function Invoke-IadCondition {
    param([Parameter(Mandatory = $true)]$Condition, [Parameter(Mandatory = $true)]$Context, [Parameter(Mandatory = $true)]$Rule)
    if ($Condition.PSObject.Properties['all']) { return (Join-IadLeaf -Leaves @(foreach ($child in @($Condition.all)) { Invoke-IadCondition -Condition $child -Context $Context -Rule $Rule })) }
    if ($Condition.PSObject.Properties['any']) { return (Select-IadLeaf -Leaves @(foreach ($child in @($Condition.any)) { Invoke-IadCondition -Condition $child -Context $Context -Rule $Rule })) }
    if ($Condition.PSObject.Properties['ifPresent']) {
        # Data that is not always read, such as the Entra option: with it, the answer is known.
        $present = @($Context.Observations[$Condition.ifPresent]).Count -gt 0
        return (Invoke-IadCondition -Condition $(if ($present) { $Condition.then } else { $Condition.else }) -Context $Context -Rule $Rule)
    }
    if ($Condition.op -ceq 'ask') { return (New-IadLeaf -Result ManualCheck -Reason 'ManualOnly' -Arguments $Rule.manualCheck) }
    if ($Condition.op -ceq 'noConflict') { return (Test-IadNoConflict -Context $Context) }
    $fact = $Context.Facts | Where-Object id -CEQ $Condition.fact
    if ($fact.status -ceq 'Provisional' -and -not $Context.Collection.Fictitious) { return (New-IadLeaf -Result NotEvaluated -Reason 'ProvisionalMapping' -Arguments $fact.label) }
    $observations = @($Context.Observations[$fact.id])
    switch -CaseSensitive ($Condition.op) {
        { $_ -cin 'equals', 'in' } { return (Test-IadObservation -Context $Context -Fact $fact -Observations $observations -Expected @($Condition.value) -AssignedTo (Get-IadObjectPropertyOrDefault $Condition 'assignedTo' 'Broad')) }
        { $_ -cin 'exists', 'absent', 'every' } { return (Test-IadObjectFact -Context $Context -Fact $fact -Observations $observations -Condition $Condition) }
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
            $damaged = @(@($fact.typeKey) + @(Get-IadObjectPropertyOrDefault $fact 'alsoIn' @()) | Where-Object { $Context.Collection.Types[$_].Damaged -gt 0 })
            if ($observations.Count -eq 0 -and $damaged.Count -eq 0) { return (New-IadLeaf -Result NotApplicable -Reason 'NoObject') }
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
            if ($damaged.Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'DamagedObject' -Arguments $damaged[0]) }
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

function Test-IadScope {
    <#
    .SYNOPSIS
        A rule can need a type of object (typePresent) or an object fact (objectPresent). Returns
        nothing when the rule applies.
    #>
    param([Parameter(Mandatory = $true)]$Rule, [Parameter(Mandatory = $true)]$Context)
    foreach ($name in 'typePresent', 'objectPresent') {
        $wanted = Get-IadPropertyText -InputObject $Rule.appliesWhen -Path $name
        if (-not $wanted) { continue }
        $fact = if ($name -ceq 'objectPresent') { $Context.Facts | Where-Object id -CEQ $wanted } else { $null }
        $key = if ($null -ne $fact) { $fact.typeKey } else { $wanted }
        $type = $Context.Collection.Types[$key]
        $count = if ($null -ne $fact) { @($Context.Observations[$fact.id]).Count } else { $type.Count }
        if ($count -gt 0) { continue }
        if ($type.State -cnotin 'Read', 'Empty' -or $type.Damaged -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'TypeNotRead' -Arguments $key, $type.State -NotRead $key) }
        return (New-IadLeaf -Result NotApplicable -Reason 'ObjectAbsent' -Arguments $(if ($null -ne $fact) { $fact.label } else { $key }))
    }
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
    $platform = Get-IadPropertyText -InputObject $Rule.appliesWhen -Path 'platformPresent'
    if ($null -eq $leaf -and $platform -and $platform -cnotin $Context.Platforms) {
        $otherwise = Get-IadPropertyText -InputObject $Rule.appliesWhen -Path 'otherwise'
        # Protection of personal devices: no enrolled device does not mean that nobody uses one.
        if ($otherwise -and $Context.PlatformsKnown) {
            $leaf = Invoke-IadCondition -Condition $Rule.condition -Context $Context -Rule $Rule
            if ($leaf.Result -cin 'NonCompliant', 'NotApplicable') { $leaf = New-IadLeaf -Result $otherwise -Reason 'NoDeviceButAsk' -Arguments $platform, $Rule.manualCheck }
        }
        else { $leaf = if ($Context.PlatformsKnown) { New-IadLeaf -Result NotApplicable -Reason 'PlatformAbsent' -Arguments $platform } else { New-IadLeaf -Result NotEvaluated -Reason 'PlatformsUnknown' } }
    }
    if ($null -eq $leaf) { $leaf = Test-IadScope -Rule $Rule -Context $Context }
    if ($null -eq $leaf) { $leaf = Invoke-IadCondition -Condition $Rule.condition -Context $Context -Rule $Rule }
    return [pscustomobject]@{
        findingId = 'F-' + $Rule.id; ruleId = $Rule.id; ruleVersion = $Rule.version; domain = $Rule.domain; severity = $Rule.severity
        result = $leaf.Result; reasons = @($leaf.Reasons); evidence = @($leaf.Evidence); gaps = @($leaf.Gaps)
        coverage = [pscustomobject]@{ complete = (@($leaf.NotRead).Count -eq 0 -and $leaf.Result -cne 'NotEvaluated'); typesNotRead = @($leaf.NotRead) }
        exceptionId = $null
    }
}

Export-ModuleMember -Function 'Invoke-IadRule'
