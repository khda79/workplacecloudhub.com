#Requires -Version 7.5
<#
.SYNOPSIS
    Rule engine of Smart Intune Assessment & Design. Missing data never gives Compliant.

.VERSION
    1.0.0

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
    param([Parameter(Mandatory = $true)]$Context, [Parameter(Mandatory = $true)]$Fact, [AllowEmptyCollection()][object[]]$Observations, [string[]]$Expected, [string]$Subject = '', [string]$AssignedTo = 'Broad', [switch]$PresenceOnly)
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
    # Another value can be in a type that was not read. A presence is proved by one object.
    if ($full.Count -gt 0 -and -not $PresenceOnly -and $notRead.Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'OtherNotRead' -Arguments $shown -Evidence $evidence -NotRead $notRead) }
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
    if ($notRead.Count -gt 0) { return (New-IadLeaf -Result NotEvaluated -Reason 'OtherNotRead' -Arguments $Fact.label -Evidence $evidence -NotRead $notRead) }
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
    $right = @($Leaves | Where-Object { @($_.Reasons.code) -ccontains 'OtherNotRead' })
    if ($right.Count -gt 0 -and @($Leaves.Result) -cnotcontains 'Compliant') { return $right[0] }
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
            foreach ($platform in $Context.Platforms) { $leaves.Add((Test-IadObservation -Context $Context -Fact $fact -Observations @($observations | Where-Object { $_.Value -ceq $platform }) -Expected $platform -Subject $platform -PresenceOnly)) }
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
    # A right value was read, even when the whole answer is not known: with a gap, it is Partial.
    if (@($Leaves.Reasons.code) -ccontains 'OtherNotRead') { $results += 'Compliant' }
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCemAyooJsANoqH
# FFpS5XOnGnELAqgORdsAO/KHHZKToqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIOsLjRX0+QL9c1vLt8+3WpP5eZN2YcgfWf9L9TMuhVE4MA0GCSqG
# SIb3DQEBAQUABIIBgETq+unjh39Zx4Qqn/uwH5ye3Mu1IJuPIbKugkL3RrqGmQkt
# KUXrg/u428OeUf0KqpEZxt5FSDgFbz3qoJg2gu3nfV+uGYeGWi3IfLeFu6eQ0siM
# +K1tPJEpkY/LDpw/RCafjhsAwWNJnHc7HAc8FIxf3OgmvaQzD99pva5Qo2GZrNtX
# P0l98CH1UOiLJ3NU6+qpor7XWLTKxbst7d/egInKaQttWkJ1ep7dvEDD6POxTx/u
# nSeSbVPnpZJG3yovUyEh64WFKeNwFgu2FzEZVrL5V9Rgv6KllaJUI8RYq4rf04hh
# uFcs0e5di2zs9h6AVe5NxsM5+o2l1Tcb2bXcBW7sMGxcJJD0BXJ1Dvmx90stVYA5
# CSNxm5ZVg6rwrCWJzRi63CNLSRqNlARk3ASeR5j0kwGXZoxmsvTsGzjAV9yvL9q4
# NLu4SMibR7rcLObP58voXvt4uYdsnW/kZgjU0ZrD7HWnKThnLZqlkk1c/4t3gAr8
# H4sBFQjZ1khwBK4/X6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYyMDM5
# NDhaMC8GCSqGSIb3DQEJBDEiBCDmFtnjFC5jJewzYRevcN8NdfNDNlOpBSbXr7pi
# bEty7TANBgkqhkiG9w0BAQEFAASCAgCNsezd2UidcTq/EJ3/PLy28/ksNFK6t+Ac
# UbzU6BpvtVQAC4YAjFwax0Wri7ihhkGXym0NMh9wpLDzaLLXit5yKdBcieGEsZ+s
# M0rrJv2Myj60X2QRGNdf3pttk0ko3wU7yrn9QOoOaW5kaFxFlW9KrqE+16Pzd4TU
# mF9vwlC5KMSpeXC3DXIruy9RxyIcDCmw5EaPIYB9WFHjCKDDUtcPmsIjaQsDKmmX
# hUgbHxRkv/WYHWfzj+DZ41HwiQX1/Pxo2kY3Ljm/tc89JMCsbqc+19x/GNC5nsyb
# gwL+7WDutab48GG6j7mXZQxJvghcImRUFDUGrC20wMObQd/iFi+76xVyp5bdjOfj
# B99EFcIFxyv5ON5yljxecJ0joqrg6agCspqK8VSSsQ1DWRN1ymVo/avGsW92w3Qv
# Fsn4gsxEVxR+AZkbMB/hC4dvja0LVvoiPDwiAP/OWakxd9N43tQErt1+vqkyw80I
# G1EWBJzVmaKBzNF/pmMtYLv7WhQesd1KNW7zOk83UKK+e/jcLogrffHcZxyqclRS
# /TBkB8ruQMKnFEs/pNXcBipY+hNvH/XgJF2dRhcF4ff1VbGPEGD8Mxw7eFlFLlw4
# ls0fzT+OOgkt8y0TTQ/9oam/ClFj4EXsEQ4smwcUZqpMZhPVFLf4LBONQQE7ozPi
# w/ZB/pWwcg==
# SIG # End signature block
