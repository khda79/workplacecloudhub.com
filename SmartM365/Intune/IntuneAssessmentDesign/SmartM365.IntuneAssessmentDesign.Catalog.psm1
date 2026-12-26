#Requires -Version 7.5
<#
.SYNOPSIS
    Reads and checks the catalog, the rules, the fact map and the document labels.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

$script:IadCatalog = $null

function Get-IadCatalog {
    [CmdletBinding()]
    param()
    if ($null -eq $script:IadCatalog) {
        $catalog = Read-IadJsonFile -Path (Join-Path $PSScriptRoot 'Catalog\SmartM365.IntuneAssessmentDesign.Catalog.json')
        $default = [ordered]@{ partition = $null; itemRead = $false; itemExpand = ''; itemSelect = ''; children = @(); assignments = ''; excludeWhen = @(); platform = ''; maskedProperties = @(); droppedProperties = @(); absentStatus = @(); showAll = $false; addition = $false; option = ''; delegatedOnly = $false }
        foreach ($type in $catalog.types) { foreach ($name in $default.Keys) { if ($null -eq $type.PSObject.Properties[$name]) { $type | Add-Member -NotePropertyName $name -NotePropertyValue $default[$name] } } }
        $script:IadCatalog = $catalog
    }
    return $script:IadCatalog
}

function Get-IadTypeSelection {
    <#
    .SYNOPSIS
        Keys of the types to read. The types of the Entra option are read only when they are named,
        or with IncludeEntra.
    #>
    [CmdletBinding()]
    param([AllowEmptyCollection()][AllowNull()][string[]]$TypeKey, [switch]$IncludeEntra)
    $types = (Get-IadCatalog).types
    foreach ($key in $TypeKey) { if ($key -notin $types.key) { throw (New-IadException -Message "Unknown type '$key': see -Action ListTypes.") } }
    return , [string[]]@($types | Where-Object { if ($_.option) { $_.key -in $TypeKey -or $IncludeEntra } else { -not $TypeKey -or $_.key -in $TypeKey } } | ForEach-Object key)
}

function Get-IadRuleSet {
    <#
    .SYNOPSIS
        Returns the rules and the fact map, checked, with the hash written in every assessment.
    #>
    [CmdletBinding()]
    param(
        [string]$RulesPath = (Join-Path $PSScriptRoot 'Rules\SmartM365.IntuneAssessmentDesign.Rules.json'),
        [string]$FactMapPath = (Join-Path $PSScriptRoot 'Rules\SmartM365.IntuneAssessmentDesign.FactMap.json')
    )
    $rules = Read-IadJsonFile -Path $RulesPath
    $map = Read-IadJsonFile -Path $FactMapPath
    $errors = @(Test-IadRuleSet -Rules $rules -FactMap $map)
    if ($errors.Count -gt 0) { throw (New-IadException -Message ("The rules are not valid:`n" + ($errors -join "`n"))) }
    return [pscustomobject]@{
        Version = [string]$rules.ruleSetVersion
        Sha256  = Get-IadTextSha256 -Text ((ConvertTo-IadJson -InputObject $rules -Compress) + (ConvertTo-IadJson -InputObject $map -Compress))
        Rules   = @($rules.rules | Where-Object status -EQ 'Active')
        Facts   = @($map.facts)
    }
}

function Get-IadConditionLeaf {
    param([Parameter(Mandatory = $true)]$Condition)
    foreach ($name in 'all', 'any') { if ($Condition.PSObject.Properties[$name]) { foreach ($child in @($Condition.$name)) { Get-IadConditionLeaf -Condition $child }; return } }
    if ($Condition.PSObject.Properties['ifPresent']) { foreach ($name in 'then', 'else') { Get-IadConditionLeaf -Condition $Condition.$name }; return }
    $Condition
}

function Test-IadRuleSet {
    <#
    .SYNOPSIS
        Checks the structure of the rules and of the fact map. Returns the errors, one text each.
    #>
    [OutputType([string])]
    param([Parameter(Mandatory = $true)]$Rules, [Parameter(Mandatory = $true)]$FactMap)
    $catalog = Get-IadCatalog
    $readTypes = @($catalog.types.key)
    $facts = @{}
    foreach ($fact in @($FactMap.facts)) {
        if ($facts.ContainsKey($fact.id)) { "Fact $($fact.id): written twice" }
        $facts[$fact.id] = $fact
        if ($fact.kind -cnotin 'setting', 'policyPerPlatform', 'secretIndicator', 'object') { "Fact $($fact.id): unknown kind '$($fact.kind)'" }
        if ($fact.status -cnotin 'Provisional', 'Confirmed') { "Fact $($fact.id): unknown status '$($fact.status)'" }
        if ($fact.typeKey -notin $readTypes) { "Fact $($fact.id): type '$($fact.typeKey)' is not read" }
        foreach ($language in 'en', 'fr') { if ($fact.kind -ceq 'object' -and -not (Get-IadPropertyText -InputObject $fact -Path "label.$language")) { "Fact $($fact.id): label.$language is empty" } }
        foreach ($condition in @(Get-IadObjectPropertyOrDefault $fact 'where' @())) { if ($condition.op -cnotin 'in', 'notIn', 'like', 'set', 'atLeast', 'hasSetting') { "Fact $($fact.id): unknown condition '$($condition.op)'" } }
        foreach ($type in @(foreach ($name in 'alsoPossibleIn', 'alsoIn', 'doubtWhen') { Get-IadObjectPropertyOrDefault $fact $name @() })) { if ($type -notin $readTypes) { "Fact $($fact.id): unknown type '$type'" } }
        if (-not ([string]$fact.source).StartsWith('https://learn.microsoft.com/')) { "Fact $($fact.id): no Microsoft source" }
    }
    $ids = @{}
    foreach ($rule in @($Rules.rules)) {
        $id = [string]$rule.id
        if ($id -cnotmatch '^IAD-[A-Z]{2,4}-\d{3}$') { "Rule '$id': id not valid" }
        if ($ids.ContainsKey($id)) { "Rule ${id}: written twice" }
        $ids[$id] = $true
        if ([string]$rule.version -notmatch '^\d+\.\d+\.\d+$') { "Rule ${id}: version not valid" }
        if ($rule.status -cnotin 'Active', 'Deprecated') { "Rule ${id}: unknown status" }
        if ($rule.severity -cnotin 'Critical', 'High', 'Medium', 'Low') { "Rule ${id}: unknown severity" }
        if ($rule.origin -cnotin 'Microsoft', 'CIS', 'Field') { "Rule ${id}: unknown origin" }
        if ($rule.domain -cnotin @($catalog.types.chapter)) { "Rule ${id}: unknown domain '$($rule.domain)'" }
        foreach ($other in @($rule.remediation.dependsOn)) { if ($other -cnotin @($Rules.rules.id)) { "Rule ${id}: depends on an unknown rule '$other'" } }
        if ($rule.origin -ceq 'Microsoft' -and -not ([string]$rule.source.url).StartsWith('https://learn.microsoft.com/')) { "Rule ${id}: no Microsoft source" }
        foreach ($date in 'pageUpdated', 'checkedOn') { if ([string]$rule.source.$date -notmatch '^\d{4}-\d{2}-\d{2}$') { "Rule ${id}: source.$date is not a date" } }
        foreach ($type in @($rule.requires.data) + @(Get-IadObjectPropertyOrDefault $rule.requires 'optional' @())) { if ($type -notin $readTypes) { "Rule ${id}: type '$type' is not read" } }
        if ((Get-IadPropertyText -InputObject $rule -Path 'thresholdOrigin') -cnotin '', 'Field') { "Rule ${id}: unknown thresholdOrigin" }
        if ($null -ne $rule.appliesWhen) {
            foreach ($name in $rule.appliesWhen.PSObject.Properties.Name) { if ($name -cnotin 'platformPresent', 'typePresent', 'objectPresent', 'otherwise') { "Rule ${id}: unknown appliesWhen '$name'" } }
            $needed = Get-IadPropertyText -InputObject $rule -Path 'appliesWhen.objectPresent'
            if ($needed -and -not ($facts.ContainsKey($needed) -and $facts[$needed].kind -ceq 'object')) { "Rule ${id}: unknown fact '$needed'" }
            if ((Get-IadPropertyText -InputObject $rule -Path 'appliesWhen.otherwise') -cnotin '', 'ManualCheck') { "Rule ${id}: unknown appliesWhen.otherwise" }
            if ((Get-IadPropertyText -InputObject $rule -Path 'appliesWhen.otherwise') -and $null -eq $rule.manualCheck) { "Rule ${id}: manualCheck is needed" }
            $needed = Get-IadPropertyText -InputObject $rule -Path 'appliesWhen.typePresent'
            if ($needed -and $needed -notin $readTypes) { "Rule ${id}: type '$needed' is not read" }
        }
        if ($rule.remediation.effort -cnotin 'S', 'M', 'L') { "Rule ${id}: unknown effort" }
        if ($rule.remediation.userImpact -cnotin 'Low', 'Medium', 'High') { "Rule ${id}: unknown user impact" }
        foreach ($path in 'title', 'rationale', 'remediation.action', 'remediation.target', 'remediation.risk', 'remediation.pilot', 'remediation.rollback', 'remediation.steps') {
            foreach ($language in 'en', 'fr') { if (-not (Get-IadPropertyText -InputObject $rule -Path "$path.$language")) { "Rule ${id}: $path.$language is empty" } }
        }
        $needed = Get-IadPropertyText -InputObject $rule.condition -Path 'ifPresent'
        if ($needed -and -not ($facts.ContainsKey($needed) -and $facts[$needed].kind -ceq 'object')) { "Rule ${id}: unknown fact '$needed'" }
        foreach ($leaf in @(Get-IadConditionLeaf -Condition $rule.condition)) {
            $op = Get-IadPropertyText -InputObject $leaf -Path 'op'
            $factId = Get-IadPropertyText -InputObject $leaf -Path 'fact'
            if ($op -ceq 'ask') { foreach ($language in 'en', 'fr') { if (-not (Get-IadPropertyText -InputObject $rule -Path "manualCheck.$language")) { "Rule ${id}: manualCheck.$language is needed" } }; continue }
            if ($op -ceq 'noConflict') { continue }
            if (-not $facts.ContainsKey($factId)) { "Rule ${id}: unknown fact '$factId'"; continue }
            $fact = $facts[$factId]
            $expected = switch -CaseSensitive ($op) { 'equals' { 'setting' } 'in' { 'setting' } 'existsForEach' { 'policyPerPlatform' } 'none' { 'secretIndicator' } 'exists' { 'object' } 'absent' { 'object' } 'every' { 'object' } default { '' } }
            if (-not $expected) { "Rule ${id}: unknown operator '$op'"; continue }
            if ($fact.kind -cne $expected) { "Rule ${id}: operator '$op' cannot be used on fact '$factId'" }
            if ($fact.typeKey -notin @($rule.requires.data) + @(Get-IadObjectPropertyOrDefault $rule.requires 'optional' @())) { "Rule ${id}: requires.data must name '$($fact.typeKey)'" }
            if ($expected -eq 'setting') {
                $known = @($fact.values.PSObject.Properties.Value)
                foreach ($value in @(Get-IadObjectPropertyOrDefault -Object $leaf -Name 'value' -Default '')) { if ($value -cnotin $known) { "Rule ${id}: value '$value' does not exist for fact '$factId'" } }
            }
            if ((Get-IadPropertyText -InputObject $leaf -Path 'assignedTo') -cnotin '', 'Any', 'Broad', 'None') { "Rule ${id}: unknown assignedTo" }
            if ((Get-IadPropertyText -InputObject $leaf -Path 'onFail') -cnotin '', 'ManualCheck') { "Rule ${id}: unknown onFail" }
            if ($op -ceq 'none' -and $null -eq $rule.manualCheck) { "Rule ${id}: manualCheck is needed" }
        }
    }
}

function Get-IadLabelSet {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][ValidateSet('en', 'fr')][string]$Language)
    $all = Read-IadJsonFile -Path (Join-Path $PSScriptRoot 'Labels\SmartM365.IntuneAssessmentDesign.Labels.json')
    # Names of properties are looked up without case difference, under 'property.'.
    $labels = @{}
    foreach ($property in (Read-IadJsonFile -Path (Join-Path $PSScriptRoot 'Labels\SmartM365.IntuneAssessmentDesign.PropertyNames.json')).names.PSObject.Properties) { $labels['property.' + $property.Name] = [string]$property.Value.$Language }
    foreach ($property in $all.labels.PSObject.Properties) { $labels[$property.Name] = [string]$property.Value.$Language }
    $labels['@language'] = $Language
    return $labels
}

Export-ModuleMember -Function 'Get-IadCatalog', 'Get-IadTypeSelection', 'Get-IadRuleSet', 'Test-IadRuleSet', 'Get-IadLabelSet'
