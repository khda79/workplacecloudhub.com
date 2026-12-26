#Requires -Version 7.5
<#
.SYNOPSIS
    Facts of Smart Intune Assessment & Design: settings, assignments and documentation model of a collection.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Privacy.psm1') -Scope Local

function ConvertTo-IadAssignment {
    <#
    .SYNOPSIS
        Describes the assignments of an object. Exposure: 3 all devices or users, 2 several groups,
        1 one group, 0 none. Full: everyone, without filter or exclusion.
    #>
    [CmdletBinding()]
    param([AllowNull()]$Object, [Parameter(Mandatory = $true)][hashtable]$Groups, [Parameter(Mandatory = $true)][hashtable]$Filters)
    $items = [Collections.Generic.List[object]]::new()
    foreach ($assignment in @(Get-IadObjectPropertyOrDefault -Object $Object -Name 'assignments' -Default @())) {
        $target = Get-IadObjectPropertyOrDefault -Object $assignment -Name 'target' -Default $null
        $kind = switch ((Get-IadPropertyText -InputObject $target -Path '@odata.type')) {
            '#microsoft.graph.allDevicesAssignmentTarget' { 'AllDevices' }
            '#microsoft.graph.allLicensedUsersAssignmentTarget' { 'AllUsers' }
            '#microsoft.graph.groupAssignmentTarget' { 'Group' }
            '#microsoft.graph.exclusionGroupAssignmentTarget' { 'ExcludedGroup' }
            default { 'Unknown' }
        }
        $groupId = Get-IadPropertyText -InputObject $target -Path 'groupId'
        $group = if ($groupId -and $Groups.ContainsKey($groupId)) { $Groups[$groupId] } else { $null }
        $filterId = Get-IadPropertyText -InputObject $target -Path 'deviceAndAppManagementAssignmentFilterId'
        $filterMode = Get-IadPropertyText -InputObject $target -Path 'deviceAndAppManagementAssignmentFilterType'
        $items.Add([pscustomobject]@{
                kind       = $kind
                groupId    = $groupId
                groupName  = $(if ($null -ne $group) { Get-IadPropertyText -InputObject $group -Path 'displayName' } else { '' })
                dynamic    = [bool]($null -ne $group -and (Get-IadPropertyText -InputObject $group -Path 'membershipRule'))
                filterMode = $(if ($filterMode -in 'include', 'exclude') { $filterMode } else { '' })
                filterName = $(if ($filterMode -in 'include', 'exclude') { if ($Filters.ContainsKey($filterId)) { $Filters[$filterId] } else { $filterId } } else { '' })
            })
    }
    $all = @($items | Where-Object kind -In 'AllDevices', 'AllUsers')
    $some = @($items | Where-Object kind -In 'Group', 'Unknown')
    $exposure = if ($all.Count -gt 0) { 3 } else { [Math]::Min(2, $some.Count) }
    return [pscustomobject]@{
        Items = $items.ToArray(); Exposure = $exposure
        Full  = (@($all | Where-Object { -not $_.filterMode }).Count -gt 0 -and @($items | Where-Object kind -EQ 'ExcludedGroup').Count -eq 0)
    }
}

function Get-IadPolicySetting {
    <#
    .SYNOPSIS
        Lists the settings of a policy of the Settings Catalog format, children included.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Policy)
    $rows = [Collections.Generic.List[object]]::new()
    $stack = [Collections.Generic.Stack[object]]::new()
    $settings = @($Policy.settings)
    [array]::Reverse($settings)
    foreach ($setting in $settings) { $stack.Push((Get-IadObjectPropertyOrDefault -Object $setting -Name 'settingInstance' -Default $null)) }
    while ($stack.Count -gt 0) {
        $instance = $stack.Pop()
        if ($null -eq $instance) { continue }
        $id = Get-IadPropertyText -InputObject $instance -Path 'settingDefinitionId'
        $values = [Collections.Generic.List[string]]::new()
        $children = [Collections.Generic.List[object]]::new()
        $grouped = $false
        foreach ($name in 'choiceSettingValue', 'simpleSettingValue', 'groupSettingValue', 'choiceSettingCollectionValue', 'simpleSettingCollectionValue', 'groupSettingCollectionValue') {
            foreach ($value in @(Get-IadObjectPropertyOrDefault -Object $instance -Name $name -Default @())) {
                if ($name -like 'group*') { $grouped = $true } else { $values.Add((Protect-IadText -Text (Get-IadPropertyText -InputObject $value -Path 'value'))) }
                foreach ($child in @(Get-IadObjectPropertyOrDefault -Object $value -Name 'children' -Default @())) { $children.Add($child) }
            }
        }
        if (-not $grouped) { $rows.Add([pscustomobject]@{ DefinitionId = $id; Values = $values.ToArray() }) }
        for ($i = $children.Count - 1; $i -ge 0; $i--) { $stack.Push($children[$i]) }
    }
    return , $rows.ToArray()
}

function ConvertTo-IadReadableName {
    # storageRequireEncryption -> Storage require encryption
    [OutputType([string])]
    param([AllowEmptyString()][string]$Name)
    $text = ([regex]::Replace($Name, '(?<=[a-z0-9])(?=[A-Z])', ' ') -replace '[_~]+', ' ').Trim().ToLowerInvariant()
    if (-not $text) { return $Name }
    return $text.Substring(0, 1).ToUpperInvariant() + $text.Substring(1)
}

function Get-IadSettingRow {
    # Settings shown in the documents: label, value, and whether the label comes from a source.
    param([Parameter(Mandatory = $true)]$Item, [Parameter(Mandatory = $true)][hashtable]$SettingFacts)
    $object = $Item.Object
    if ($Item.TypeKey -eq 'EndpointSecurityPolicy') {
        foreach ($setting in (Get-IadPolicySetting -Policy $object)) {
            $fact = $SettingFacts[$setting.DefinitionId]
            $shown = foreach ($value in $setting.Values) {
                if ($null -ne $fact -and $fact.values.PSObject.Properties[$value]) { [string]$fact.values.$value }
                elseif ($setting.DefinitionId -and $value.StartsWith($setting.DefinitionId + '_', [StringComparison]::OrdinalIgnoreCase)) { $value.Substring($setting.DefinitionId.Length + 1) }
                else { $value }
            }
            [pscustomobject]@{ factId = $(if ($null -ne $fact) { $fact.id } else { '' }); label = $(if ($null -ne $fact) { $fact.label } else { ConvertTo-IadReadableName -Name ($setting.DefinitionId -split '_' | Select-Object -Last 1) }); resolved = ($null -ne $fact); value = ($shown -join '; ') }
        }
        return
    }
    $hidden = '@odata.type', 'id', 'displayName', 'name', 'description', 'createdDateTime', 'lastModifiedDateTime', 'version', 'roleScopeTagIds', 'roleScopeTags', 'assignments', 'scheduledActionsForRule', 'isBuiltIn', 'payloads'
    foreach ($property in $object.PSObject.Properties) {
        if ($property.Name -in $hidden -or $property.Name.Contains('@odata')) { continue }
        $value = $property.Value
        if ($null -eq $value -or $value -eq '' -or $value -eq $false -or $value -in 'notConfigured', 'deviceDefault', 'unavailable') { continue }
        $text = if ($value -is [string] -or $value -is [ValueType]) { [string]$value } else { ConvertTo-IadJson -InputObject $value -Compress }
        if ($text -in '[]', '{}') { continue }
        [pscustomobject]@{ factId = ''; label = (ConvertTo-IadReadableName -Name $property.Name); resolved = $false; value = (Protect-IadText -Text $text) }
    }
    foreach ($node in @(Get-IadPathValue -InputObject $object -Path 'scheduledActionsForRule[].scheduledActionConfigurations[]')) {
        $hours = 0
        [void][int]::TryParse((Get-IadPropertyText -InputObject $node.Value -Path 'gracePeriodHours'), [ref]$hours)
        [pscustomobject]@{ factId = 'noncompliance'; label = ''; resolved = $true; value = ('{0} ({1} h)' -f (Get-IadPropertyText -InputObject $node.Value -Path 'actionType'), $hours) }
    }
}

function Get-IadFactContext {
    <#
    .SYNOPSIS
        Builds what the rules and the documents need from a collection: the observations of each
        fact, and the documentation model of each object.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Collection, [Parameter(Mandatory = $true)][object[]]$Facts)
    $filters = @{}
    $tags = @{ '0' = 'Default' }
    foreach ($item in $Collection.Objects) {
        if ($item.TypeKey -eq 'AssignmentFilter') { $filters[$item.Id] = $item.Name }
        if ($item.TypeKey -eq 'ScopeTag') { $tags[$item.Id] = $item.Name }
    }
    $settingFacts = @{}
    $platformFact = $null
    foreach ($fact in $Facts) { if ($fact.kind -eq 'setting') { $settingFacts[$fact.settingDefinitionId] = $fact } elseif ($fact.kind -eq 'policyPerPlatform') { $platformFact = $fact } }
    $chapters = @{}
    foreach ($type in (Get-IadCatalog).types) { $chapters[$type.key] = $type.chapter }

    $observations = @{}
    foreach ($fact in $Facts) { $observations[$fact.id] = [Collections.Generic.List[object]]::new() }
    $deduced = @{}
    $documents = [Collections.Generic.List[object]]::new()
    foreach ($item in $Collection.Objects) {
        $assignment = ConvertTo-IadAssignment -Object $item.Object -Groups $Collection.Groups -Filters $filters
        $platform = Get-IadPropertyText -InputObject $item.Object -Path 'platforms'
        if (-not $platform) { $platform = Get-IadPropertyText -InputObject $item.Object -Path 'platform' }
        if ($platform -like 'windows10*') { $platform = 'Windows' }
        if ($item.TypeKey -eq 'PowerShellScript') { $platform = 'Windows' }
        if ($item.TypeKey -eq 'CompliancePolicy' -and $null -ne $platformFact) {
            $odataType = Get-IadPropertyText -InputObject $item.Object -Path '@odata.type'
            $platform = if ($platformFact.platforms.PSObject.Properties[$odataType]) { [string]$platformFact.platforms.$odataType } else { '?' }
            $observations[$platformFact.id].Add([pscustomobject]@{ Item = $item; Value = $platform; Known = ($platform -ne '?'); Assignment = $assignment })
        }
        if ($item.TypeKey -in 'CompliancePolicy', 'EndpointSecurityPolicy', 'PowerShellScript' -and $platform -and $platform -ne '?') { $deduced[$platform] = $true }
        if ($item.TypeKey -eq 'EndpointSecurityPolicy') {
            foreach ($setting in (Get-IadPolicySetting -Policy $item.Object)) {
                $fact = $settingFacts[$setting.DefinitionId]
                if ($null -eq $fact) { continue }
                foreach ($value in $setting.Values) {
                    $known = $null -ne $fact.values.PSObject.Properties[$value]
                    $observations[$fact.id].Add([pscustomobject]@{ Item = $item; Value = $(if ($known) { [string]$fact.values.$value } else { $value }); Known = $known; Assignment = $assignment })
                }
            }
        }
        if ($item.TypeKey -eq 'PowerShellScript') { foreach ($fact in $Facts) { if ($fact.kind -eq 'secretIndicator') { $observations[$fact.id].Add([pscustomobject]@{ Item = $item; Value = ''; Known = ($null -ne $item.Content); Assignment = $assignment }) } } }
        $documents.Add([pscustomobject]@{
                typeKey     = $item.TypeKey; chapter = $chapters[$item.TypeKey]; id = $item.Id; name = $item.Name
                description = (Protect-IadText -Text (Get-IadPropertyText -InputObject $item.Object -Path 'description')); platform = $platform
                scopeTags   = @(@(Get-IadObjectPropertyOrDefault -Object $item.Object -Name 'roleScopeTagIds' -Default @()) | ForEach-Object { if ($tags.ContainsKey([string]$_)) { $tags[[string]$_] } else { [string]$_ } })
                settings    = @(Get-IadSettingRow -Item $item -SettingFacts $settingFacts)
                assignments = $assignment.Items; exposure = $assignment.Exposure; content = $item.Content
            })
    }
    $managed = Get-IadObjectPropertyOrDefault -Object $Collection.Manifest -Name 'managedPlatforms' -Default $null
    $platforms = if ($null -ne $managed) { @($managed.PSObject.Properties | Where-Object { [int64]$_.Value -gt 0 } | ForEach-Object Name) } else { @($deduced.Keys | Sort-Object) }
    return [pscustomobject]@{
        Collection = $Collection; Observations = $observations; Platforms = @($platforms); PlatformsKnown = ($null -ne $managed)
        Facts = @($Facts); Documents = $documents.ToArray()
    }
}

Export-ModuleMember -Function 'ConvertTo-IadAssignment', 'Get-IadPolicySetting', 'Get-IadFactContext'
