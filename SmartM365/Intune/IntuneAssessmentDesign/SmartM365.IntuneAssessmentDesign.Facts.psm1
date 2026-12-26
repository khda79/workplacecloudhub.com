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

function ConvertTo-IadReadableName {
    # storageRequireEncryption -> Storage require encryption
    [OutputType([string])]
    param([AllowEmptyString()][string]$Name)
    $text = ([regex]::Replace($Name, '(?<=[a-z0-9])(?=[A-Z])', ' ') -replace '[_~]+', ' ').Trim().ToLowerInvariant()
    if (-not $text) { return $Name }
    return $text.Substring(0, 1).ToUpperInvariant() + $text.Substring(1)
}

function Get-IadPolicySetting {
    <#
    .SYNOPSIS
        Lists the settings of a policy of the Settings Catalog format, children included. Group: the
        rank of the entry in a repeated group, such as a firewall rule. Repeated: this setting is a
        list, or belongs to a repeated group, so two policies add their values instead of a conflict.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Policy)
    $rows = [Collections.Generic.List[object]]::new()
    $stack = [Collections.Generic.Stack[object]]::new()
    $instances = @(if ($Policy.PSObject.Properties['settings']) { @(foreach ($setting in @($Policy.settings)) { Get-IadObjectPropertyOrDefault -Object $setting -Name 'settingInstance' -Default $null }) } else { @(Get-IadObjectPropertyOrDefault -Object $Policy -Name 'settingInstance' -Default @()) })
    for ($i = $instances.Count - 1; $i -ge 0; $i--) { $stack.Push(@($instances[$i], '')) }
    while ($stack.Count -gt 0) {
        $entry = $stack.Pop()
        $instance = $entry[0]
        if ($null -eq $instance) { continue }
        $id = Get-IadPropertyText -InputObject $instance -Path 'settingDefinitionId'
        $values = [Collections.Generic.List[string]]::new()
        $children = [Collections.Generic.List[object]]::new()
        $grouped = $false; $repeated = [bool]$entry[1]
        foreach ($name in 'choiceSettingValue', 'simpleSettingValue', 'groupSettingValue', 'choiceSettingCollectionValue', 'simpleSettingCollectionValue', 'groupSettingCollectionValue') {
            $list = @(Get-IadObjectPropertyOrDefault -Object $instance -Name $name -Default @())
            $rank = 0
            foreach ($value in $list) {
                $rank++
                $group = $entry[1]
                if ($name -like 'group*') { $grouped = $true; if ($list.Count -gt 1) { $group = if ($group) { "$group.$rank" } else { "$rank" } } } else { $values.Add((Protect-IadText -Text (Get-IadPropertyText -InputObject $value -Path 'value'))); if ($name -like '*Collection*') { $repeated = $true } }
                foreach ($child in @(Get-IadObjectPropertyOrDefault -Object $value -Name 'children' -Default @())) { $children.Add(@($child, $group)) }
            }
        }
        if (-not $grouped) { $rows.Add([pscustomobject]@{ DefinitionId = $id; Values = $values.ToArray(); Group = $entry[1]; Repeated = $repeated }) }
        for ($i = $children.Count - 1; $i -ge 0; $i--) { $stack.Push($children[$i]) }
    }
    return , $rows.ToArray()
}

function New-IadRow {
    # A setting shown in the documents. Path: property names of an object without published label.
    param([string]$Label = '', [AllowEmptyString()][string]$Value, [string[]]$Path = @(), [bool]$Resolved = $false, [string]$FactId = '', [string]$Key = '', [bool]$Single = $false, [bool]$Choice = $false)
    # choice: the value is an option published by Microsoft, not a text of the organization.
    return [pscustomobject]@{ factId = $FactId; label = $Label; path = $Path; resolved = $Resolved; value = $Value; key = $Key; single = $Single; choice = $Choice }
}

function Get-IadCatalogRow {
    param($Object, [hashtable]$Labels)
    foreach ($setting in (Get-IadPolicySetting -Policy $Object)) {
        $id = $setting.DefinitionId
        $definition = $Labels[$id]
        $options = Get-IadObjectPropertyOrDefault -Object $definition -Name 'options' -Default $null
        $choice = $true
        $shown = foreach ($value in $setting.Values) {
            if ($null -ne $options -and $options.PSObject.Properties[$value]) { [string]$options.$value }
            elseif ($id -and $value.StartsWith($id + '_', [StringComparison]::OrdinalIgnoreCase)) { $value.Substring($id.Length + 1) }
            else { $choice = $false; $value }
        }
        $name = Get-IadPropertyText -InputObject $definition -Path 'name'
        $label = if ($name) { $name } else { ConvertTo-IadReadableName -Name ($id -split '_' | Select-Object -Last 1) }
        if ($setting.Group) { $label = '[{0}] {1}' -f $setting.Group, $label }
        New-IadRow -Label $label -Value ($shown -join '; ') -Resolved ([bool]$name) -Key "catalog|$id" -Single (-not $setting.Repeated) -Choice $choice
    }
}

function Get-IadIntentRow {
    param($Object)
    foreach ($setting in @($Object.settings)) {
        $id = Get-IadPropertyText -InputObject $setting -Path 'definitionId'
        $value = Get-IadPropertyText -InputObject $setting -Path 'valueJson'
        if (-not $value -or $value -in 'null', '"notConfigured"', '[]', '{}') { continue }
        New-IadRow -Value (Protect-IadText -Text $value.Trim('"')) -Path (($id -split '_' | Select-Object -Last 1)) -Key ('intent|' + ($id -split '_' | Select-Object -Last 1)) -Single ($value[0] -notin '[', '{')
    }
}

function Get-IadAdmxRow {
    param($Object)
    foreach ($entry in @($Object.definitionValues)) {
        $name = Get-IadPropertyText -InputObject $entry -Path 'definition.displayName'
        $state = if ((Get-IadPropertyText -InputObject $entry -Path 'enabled') -eq 'True') { 'Enabled' } else { 'Disabled' }
        $scope = Get-IadPropertyText -InputObject $entry -Path 'definition.classType'
        $label = if ($name) { $name } else { Get-IadPropertyText -InputObject $entry -Path 'id' }
        New-IadRow -Label $label -Value $state -Resolved ([bool]$name) -Key "admx|$scope|$label" -Single $true -Choice $true
        foreach ($part in @(Get-IadObjectPropertyOrDefault -Object $entry -Name 'presentationValues' -Default @())) {
            $text = @(foreach ($name in 'value', 'values') { foreach ($value in @(Get-IadObjectPropertyOrDefault -Object $part -Name $name -Default @())) { if ($value -is [string] -or $value -is [ValueType]) { [string]$value } else { @((Get-IadPropertyText -InputObject $value -Path 'name'), (Get-IadPropertyText -InputObject $value -Path 'value')).Where({ $_ }) -join ' = ' } } }) -join '; '
            $partLabel = (Get-IadPropertyText -InputObject $part -Path 'presentation.label').Trim().TrimEnd(':').Trim()
            New-IadRow -Label ('{0} > {1}' -f $label, $(if ($partLabel) { $partLabel } else { '-' })) -Value (Protect-IadText -Text $text) -Resolved ([bool]$partLabel)
        }
    }
}

$script:HiddenProperty = [Collections.Generic.HashSet[string]]::new([string[]]@('id', 'displayName', 'name', 'profileName', 'fileName', 'description', 'createdDateTime', 'lastModifiedDateTime', 'createdBy', 'lastModifiedBy', 'version', 'roleScopeTagIds', 'roleScopeTags', 'assignments', 'scheduledActionsForRule', 'isBuiltIn', 'payloads', 'roleAssignments', 'roleAssignmentCount', 'permissions', 'isBuiltInRoleDefinition', 'deviceEnrollmentConfigurationType', 'companyCodes', 'supportsScopeTags', 'isAssigned', 'uploadState', 'publishingState', 'dependentAppCount', 'supersedingAppCount', 'supersededAppCount', 'committedContentVersion', 'creationSource', 'settingCount', 'priorityMetaData', 'deployedAppCount', 'isGlobalScript', 'highestAvailableVersion', 'localizedNotificationMessages@odata.context'), [StringComparer]::OrdinalIgnoreCase)
$script:DefaultValue = [Collections.Generic.HashSet[string]]::new([string[]]@('', 'False', 'notConfigured', 'deviceDefault', 'unavailable', 'userDefined', '0001-01-01T00:00:00Z'), [StringComparer]::OrdinalIgnoreCase)

function Get-IadObjectRow {
    <#
    .SYNOPSIS
        Settings of an object described by its properties, nested ones included. Default values are
        left out, except for the types whose defaults matter (ShowAll). A known id is shown by its name.
    #>
    param($Object, [bool]$ShowAll, [hashtable]$Names, [string[]]$Path = @(), [int]$Depth = 0)
    foreach ($property in $Object.PSObject.Properties) {
        if ($property.Name.Contains('@odata') -and -not ($Depth -gt 0 -and $property.Name -eq '@odata.type')) { continue }
        if ($Depth -eq 0 -and $script:HiddenProperty.Contains($property.Name)) { continue }
        # 'rules' repeats the detection and requirement rules of an app.
        if ($Depth -eq 0 -and $property.Name -in 'detectionRules', 'requirementRules' -and @(Get-IadObjectPropertyOrDefault -Object $Object -Name 'rules' -Default @()).Count -gt 0) { continue }
        # The permissions of a built-in role are described by Microsoft; 'actions' repeats 'resourceActions'.
        if ($Depth -eq 0 -and $property.Name -eq 'rolePermissions' -and (Get-IadPropertyText -InputObject $Object -Path 'isBuiltIn') -eq 'True') { continue }
        if ($property.Name -eq 'actions' -and $null -ne $Object.PSObject.Properties['resourceActions']) { continue }
        # Ids and versions of entries tell nothing to a reader.
        if ($Depth -gt 0 -and $property.Name -in 'id', 'version') { continue }
        $value = $property.Value
        if ($null -eq $value) { continue }
        $here = $Path + $property.Name
        if ($value -is [string] -or $value -is [ValueType]) {
            $text = [string]$value
            # Date never set.
            if ($text.StartsWith('0001-01-01')) { continue }
            if ($script:DefaultValue.Contains($text) -and ($text -eq '' -or -not $ShowAll)) { continue }
            if ($Names.ContainsKey($text)) { $text = $Names[$text] } elseif ($property.Name -eq '@odata.type') { $text = $text -replace '^#microsoft\.graph\.', '' }
            New-IadRow -Path $here -Value (Protect-IadText -Text $text) -Key $(if ($Depth -eq 0) { 'property|' + (Get-IadPropertyText -InputObject $Object -Path '@odata.type') + '|' + $property.Name } else { '' }) -Single ($Depth -eq 0)
            continue
        }
        if ($value -is [Collections.IList]) {
            $simple = @($value | Where-Object { $_ -is [string] -or $_ -is [ValueType] })
            if ($simple.Count -gt 0) { New-IadRow -Path $here -Value (Protect-IadText -Text ((@($simple | ForEach-Object { if ($Names.ContainsKey([string]$_)) { $Names[[string]$_] } else { [string]$_ } })) -join ', ')) }
            if ($property.Name -eq 'apps') {
                # Protected apps: one line with their identifiers.
                $apps = @(foreach ($item in $value) { foreach ($name in 'bundleId', 'packageId', 'windowsAppId') { $id = Get-IadPropertyText -InputObject $item -Path "mobileAppIdentifier.$name"; if ($id) { $id } } })
                if ($apps.Count -eq $value.Count) { if ($apps.Count -gt 0) { New-IadRow -Path $here -Value (($apps | Sort-Object) -join ', ') }; continue }
            }
            $rank = 0
            foreach ($item in $value) {
                if ($null -eq $item -or $item -is [string] -or $item -is [ValueType]) { continue }
                $rank++
                if ($Depth -lt 6) { Get-IadObjectRow -Object $item -ShowAll $ShowAll -Names $Names -Path ($here + "[$rank]") -Depth ($Depth + 1) }
            }
            continue
        }
        if ($property.Name -eq 'minimumSupportedOperatingSystem') {
            $versions = @($value.PSObject.Properties | Where-Object { $_.Value -eq $true } | ForEach-Object { ($_.Name -replace '^v', '').Replace('_', '.') })
            if ($versions.Count -gt 0) { New-IadRow -Path $here -Value ($versions -join ', ') }
            continue
        }
        if ($property.Name -eq 'themeColor') { New-IadRow -Path $here -Value ((@('r', 'g', 'b') | ForEach-Object { Get-IadPropertyText -InputObject $value -Path $_ }) -join ', '); continue }
        if ($Depth -lt 6) { Get-IadObjectRow -Object $value -ShowAll $ShowAll -Names $Names -Path $here -Depth ($Depth + 1) }
    }
}

function Get-IadSettingRow {
    # Settings of one object, whatever its format.
    param([Parameter(Mandatory = $true)]$Item, [Parameter(Mandatory = $true)]$Type, [Parameter(Mandatory = $true)][hashtable]$Labels, [Parameter(Mandatory = $true)][hashtable]$Names)
    $object = $Item.Object
    switch ($Type.format) {
        'catalog' { Get-IadCatalogRow -Object $object -Labels $Labels }
        'intent' { Get-IadIntentRow -Object $object }
        'admx' { Get-IadAdmxRow -Object $object }
        default { Get-IadObjectRow -Object $object -ShowAll $Type.showAll -Names $Names }
    }
    foreach ($node in @(Get-IadPathValue -InputObject $object -Path 'scheduledActionsForRule[].scheduledActionConfigurations[]')) {
        $hours = 0
        [void][int]::TryParse((Get-IadPropertyText -InputObject $node.Value -Path 'gracePeriodHours'), [ref]$hours)
        New-IadRow -FactId 'noncompliance' -Resolved $true -Value ('{0} ({1} h)' -f (Get-IadPropertyText -InputObject $node.Value -Path 'actionType'), $hours)
    }
    foreach ($assignment in @(Get-IadObjectPropertyOrDefault -Object $object -Name 'roleAssignments' -Default @())) {
        $show = { param($ids) (@($ids | Where-Object { $_ } | ForEach-Object { if ($Names.ContainsKey([string]$_)) { $Names[[string]$_] } else { [string]$_ } }) -join ', ') }
        $name = Get-IadPropertyText -InputObject $assignment -Path 'displayName'
        New-IadRow -Label $name -Path 'roleMembers' -Resolved $true -Value (& $show @(Get-IadObjectPropertyOrDefault -Object $assignment -Name 'members' -Default @()))
        $scope = Get-IadPropertyText -InputObject $assignment -Path 'scopeType'
        New-IadRow -Label $name -Path 'roleScope' -Resolved $true -Value $(if ($scope -and $scope -ne 'resourceScope') { $scope } else { & $show @(Get-IadObjectPropertyOrDefault -Object $assignment -Name 'resourceScopes' -Default @()) })
    }
}

function Get-IadPlatform {
    <#
    .SYNOPSIS
        Platform of an object: Windows, iOS/iPadOS, macOS, Android, Linux, a list, or an empty text.
    #>
    [OutputType([string])]
    param([Parameter(Mandatory = $true)]$Object, [Parameter(Mandatory = $true)]$Type)
    if ($Type.platform) { return $Type.platform }
    $text = Get-IadPropertyText -InputObject $Object -Path 'platforms'
    if (-not $text) { $text = Get-IadPropertyText -InputObject $Object -Path 'platform' }
    if (-not $text) { $text = (Get-IadPropertyText -InputObject $Object -Path '@odata.type') -replace '^#microsoft\.graph\.(?:managed|targetedManaged|default)?', '' }
    $found = foreach ($part in ($text -split ',')) {
        switch -Regex ($part.Trim()) {
            '^macOs' { 'macOS'; break }
            '^(ios|appleDevice)' { 'iOS/iPadOS'; break }
            '^(android|aosp)' { 'Android'; break }
            '^linux' { 'Linux'; break }
            '^(windows|win32|winGet|sharedPC|editionUpgrade|officeSuite|microsoftStoreForBusiness|deviceEnrollmentWindows)' { 'Windows'; break }
        }
    }
    return (@($found | Select-Object -Unique) -join ', ')
}

function Get-IadConflict {
    <#
    .SYNOPSIS
        Same setting in several assigned objects: Conflict when the values differ, Duplicate when they
        are the same. Certain when both have a common target (all devices, or the same group);
        otherwise possible, because group members are not read.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Documents)
    $index = [ordered]@{}
    foreach ($document in $Documents) {
        if ($document.exposure -eq 0) { continue }
        foreach ($row in $document.settings) {
            if (-not $row.key -or -not $row.single -or $document.typeKey -in 'AppWithContent', 'AppWithoutContent', 'AppStoreSynced', 'PowerShellScript', 'ShellScript', 'Remediation', 'CustomAttributeScript', 'EnrollmentStatusPage', 'EnrollmentRestriction', 'EnrollmentSetting', 'AutopilotProfile', 'AppProtectionPolicy', 'ManagedAppConfiguration', 'ManagedDeviceAppConfiguration', 'CompanyPortalBranding', 'TermsAndConditions', 'PolicySet', 'FeatureUpdateProfile', 'QualityUpdateProfile', 'QualityUpdatePolicy', 'DriverUpdateProfile') { continue }
            if (-not $index.Contains($row.key)) { $index[$row.key] = [Collections.Generic.List[object]]::new() }
            $index[$row.key].Add([pscustomobject]@{ Document = $document; Row = $row })
        }
    }
    foreach ($key in $index.Keys) {
        $entries = @($index[$key] | Group-Object { $_.Document.id } | ForEach-Object { $_.Group[0] })
        if ($entries.Count -lt 2) { continue }
        $targets = foreach ($entry in $entries) { @($entry.Document.assignments | Where-Object kind -In 'AllDevices', 'AllUsers', 'Group' | ForEach-Object { if ($_.kind -eq 'Group') { $_.groupId } else { $_.kind } } | Select-Object -Unique) }
        [pscustomobject]@{
            kind = $(if (@($entries.Row.value | Select-Object -Unique).Count -gt 1) { 'Conflict' } else { 'Duplicate' })
            certain = (@($targets | Group-Object | Where-Object Count -GT 1).Count -gt 0)
            label = $entries[0].Row.label; path = $entries[0].Row.path; resolved = $entries[0].Row.resolved
            objects = @($entries | ForEach-Object { [pscustomobject]@{ typeKey = $_.Document.typeKey; name = $_.Document.name; value = $_.Row.value } } | Sort-Object name)
        }
    }
}

function Get-IadLocationIndex {
    # key of a setting row -> facts and accepted values. The first location of a fact is its own catalog id.
    param([Parameter(Mandatory = $true)][object[]]$Facts)
    $index = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($fact in $Facts) {
        if ($fact.kind -ne 'setting') { continue }
        $locations = @([pscustomobject]@{ key = 'catalog|' + $fact.settingDefinitionId; values = (Get-IadObjectPropertyOrDefault $fact 'values' $null) }) + @(Get-IadObjectPropertyOrDefault $fact 'locations' @())
        foreach ($location in $locations) {
            if (-not $index.ContainsKey($location.key)) { $index[$location.key] = [Collections.Generic.List[object]]::new() }
            $index[$location.key].Add([pscustomobject]@{ Fact = $fact; Values = $location.values })
        }
    }
    return $index
}

function Get-IadSettingObservation {
    <#
    .SYNOPSIS
        Values of the known settings in one object: definition id, property of a template, legacy
        intent or administrative template. An OMA-URI or an administrative template that names the
        setting without a known mapping gives an unknown value, never silence.
    #>
    param($Item, $Type, [object[]]$Rows, $Index, [object[]]$Facts)
    $found = [Collections.Generic.List[object]]::new()
    $add = {
        param($key, $raw)
        if (-not $Index.ContainsKey($key)) { return }
        foreach ($entry in $Index[$key]) {
            $known = $true; $value = $raw
            if ($null -ne $entry.Values) {
                $property = $entry.Values.PSObject.Properties[$raw]
                $known = $null -ne $property
                # A value mapped to null means "not configured".
                if ($known) { if ($null -eq $property.Value) { continue }; $value = [string]$property.Value }
            }
            $found.Add([pscustomobject]@{ FactId = $entry.Fact.id; Value = $value; Known = $known })
        }
    }
    if ($Type.format -eq 'catalog') { foreach ($setting in (Get-IadPolicySetting -Policy $Item.Object)) { foreach ($value in $setting.Values) { & $add ('catalog|' + $setting.DefinitionId) $value } } }
    elseif ($Type.format -in 'intent', 'admx') { foreach ($row in $Rows) { if ($row.key) { & $add $row.key $row.value } } }
    else {
        $odataType = Get-IadPropertyText -InputObject $Item.Object -Path '@odata.type'
        $prefix = "property|$odataType|"
        foreach ($key in $Index.Keys) { if ($key.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { $value = Get-IadPropertyText -InputObject $Item.Object -Path $key.Substring($prefix.Length); if ($value) { & $add $key $value } } }
    }
    $texts = @(if ($Type.format -eq 'intent') { foreach ($row in $Rows) { if ($row.key -and -not $Index.ContainsKey($row.key)) { $row.key } } } elseif ($Type.format -eq 'admx') { foreach ($row in $Rows) { if ($row.key -and -not $Index.ContainsKey($row.key)) { $row.label } } } else { foreach ($node in @(Get-IadPathValue -InputObject $Item.Object -Path 'omaSettings[].omaUri')) { [string]$node.Value } })
    if ($texts.Count -gt 0) {
        foreach ($fact in $Facts) {
            foreach ($word in @(Get-IadObjectPropertyOrDefault $fact 'searchText' @())) {
                if (@($texts | Where-Object { $_.Contains($word, [StringComparison]::OrdinalIgnoreCase) }).Count -gt 0) { $found.Add([pscustomobject]@{ FactId = $fact.id; Value = $word; Known = $false }); break }
            }
        }
    }
    return , $found.ToArray()
}

function Get-IadAccessLimit {
    <#
    .SYNOPSIS
        What a Conditional Access policy leaves out: users, resources, platforms, locations, risk,
        clientApps, devices, otherControl (another control is enough). None when it covers everyone.
        The accounts excluded are not a limit: Microsoft asks to exclude the emergency accounts.
        Mobile: iOS and Android are enough, and so is Office 365.
    #>
    [OutputType([string])]
    param([Parameter(Mandatory = $true)]$Policy, [Parameter(Mandatory = $true)][string[]]$Accepted, [switch]$Mobile)
    $read = { param($path) @(Get-IadPathValue -InputObject $Policy -Path $path | ForEach-Object { $_.Value } | Where-Object { $_ }) }
    $limits = @(
        if ('All' -notin (& $read 'conditions.users.includeUsers[]')) { 'users' }
        $apps = @(& $read 'conditions.applications.includeApplications[]')
        if ('All' -notin $apps -and -not ($Mobile -and 'Office365' -in $apps) -or @(& $read 'conditions.applications.applicationFilter.rule').Count -gt 0) { 'resources' }
        $included = @(& $read 'conditions.platforms.includePlatforms[]')
        $excluded = @(& $read 'conditions.platforms.excludePlatforms[]')
        $all = $included.Count -eq 0 -or 'all' -in $included
        if ($Mobile) { if (-not ($all -or ('iOS' -in $included -and 'android' -in $included)) -or 'iOS' -in $excluded -or 'android' -in $excluded -or 'all' -in $excluded) { 'platforms' } }
        elseif (-not $all -or $excluded.Count -gt 0) { 'platforms' }
        $places = @(& $read 'conditions.locations.includeLocations[]')
        if (($places.Count -gt 0 -and 'All' -notin $places) -or @(& $read 'conditions.locations.excludeLocations[]').Count -gt 0) { 'locations' }
        if (@(foreach ($name in 'userRiskLevels', 'signInRiskLevels', 'servicePrincipalRiskLevels', 'insiderRiskLevels') { & $read "conditions.$name[]"; & $read "conditions.$name" }).Count -gt 0) { 'risk' }
        $clients = @(& $read 'conditions.clientAppTypes[]')
        if ($clients.Count -gt 0 -and 'all' -notin $clients -and -not ('browser' -in $clients -and 'mobileAppsAndDesktopClients' -in $clients)) { 'clientApps' }
        if (@(& $read 'conditions.devices.deviceFilter.rule').Count -gt 0) { 'devices' }
        $others = @(& $read 'grantControls.builtInControls[]' | Where-Object { $_ -notin $Accepted }).Count + @(& $read 'grantControls.customAuthenticationFactors[]').Count + @(& $read 'grantControls.termsOfUse[]').Count + @(& $read 'grantControls.authenticationStrength.displayName').Count
        if ($others -gt 0 -and (Get-IadPropertyText -InputObject $Policy -Path 'grantControls.operator') -ne 'AND') { 'otherControl' }
    )
    if ($limits.Count -eq 0) { return 'None' }
    return ($limits -join ', ')
}

function Get-IadFactValue {
    <#
    .SYNOPSIS
        Value read by an object fact. Exists is false when the property is not in the object at all.
        $platform, $exposure, $ageDays, $deletedGroup and the limits of an access policy are computed.
    #>
    param($Node, [string]$Path, [string]$Platform, $Assignment, [datetime]$Reference)
    switch -CaseSensitive ($Path) {
        '' { return [pscustomobject]@{ Text = 'Present'; Exists = $true } }
        '$platform' { return [pscustomobject]@{ Text = $Platform; Exists = $true } }
        '$exposure' { return [pscustomobject]@{ Text = [string]$Assignment.Exposure; Exists = $true } }
        '$ageDays' {
            $date = ConvertTo-IadUtcDate -Value (Get-IadPropertyText -InputObject $Node -Path 'lastModifiedDateTime')
            if ($null -eq $date) { return [pscustomobject]@{ Text = ''; Exists = $false } }
            return [pscustomobject]@{ Text = [string][Math]::Floor(($Reference - $date).TotalDays); Exists = $true }
        }
        '$caDeviceLimits' { return [pscustomobject]@{ Text = (Get-IadAccessLimit -Policy $Node -Accepted 'compliantDevice', 'domainJoinedDevice'); Exists = $true } }
        '$caAppLimits' { return [pscustomobject]@{ Text = (Get-IadAccessLimit -Policy $Node -Accepted 'compliantApplication', 'approvedApplication' -Mobile); Exists = $true } }
        '$mobilityKind' { return [pscustomobject]@{ Text = (Get-IadPropertyText -InputObject $Node -Path 'mobilityKind'); Exists = $true } }
        '$deletedGroup' { return [pscustomobject]@{ Text = (@($Assignment.Items | Where-Object { $_.groupId -and -not $_.groupName } | ForEach-Object groupId | Select-Object -Unique) -join ', '); Exists = $true } }
    }
    $values = @(Get-IadPathValue -InputObject $Node -Path $Path)
    return [pscustomobject]@{ Text = (@($values | ForEach-Object { if ($null -ne $_.Value) { [string]$_.Value } } | Where-Object { $_ }) -join ', '); Exists = ($values.Count -gt 0) }
}

function Get-IadObjectObservation {
    <#
    .SYNOPSIS
        Observations of an object fact in one object: every part of the object that meets the
        conditions of the fact, with the value of its property.
    #>
    param($Item, $Fact, [string]$Platform, $Assignment, [datetime]$Reference)
    $part = [string](Get-IadObjectPropertyOrDefault $Fact 'expand' '')
    $nodes = @(if ($part) { Get-IadPathValue -InputObject $Item.Object -Path ($part + '[]') | ForEach-Object Value } else { $Item.Object })
    foreach ($node in $nodes) {
        if ($null -eq $node) { continue }
        $match = $true
        foreach ($condition in @(Get-IadObjectPropertyOrDefault $Fact 'where' @())) {
            $wanted = @(Get-IadObjectPropertyOrDefault $condition 'value' @())
            if ($condition.op -ceq 'hasSetting') {
                $names = @((Get-IadPolicySetting -Policy $Item.Object) | ForEach-Object DefinitionId)
                $ok = @($names | Where-Object { $name = $_; @($wanted | Where-Object { $name.StartsWith($_, [StringComparison]::OrdinalIgnoreCase) }).Count -gt 0 }).Count -gt 0
            }
            else {
                $read = Get-IadFactValue -Node $node -Path $condition.path -Platform $Platform -Assignment $Assignment -Reference $Reference
                $ok = switch -CaseSensitive ($condition.op) {
                    'in' { $read.Text -in $wanted }
                    'notIn' { $read.Exists -and $read.Text -notin $wanted }
                    'like' { @($wanted | Where-Object { $read.Text -like $_ }).Count -gt 0 }
                    'set' { $read.Text -ne '' }
                    'atLeast' { $number = 0; [double]::TryParse($read.Text, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$number) -and $number -ge $wanted[0] }
                }
            }
            if (-not $ok) { $match = $false; break }
        }
        if (-not $match) { continue }
        $read = Get-IadFactValue -Node $node -Path ([string](Get-IadObjectPropertyOrDefault $Fact 'path' '')) -Platform $Platform -Assignment $Assignment -Reference $Reference
        [pscustomobject]@{ Item = $Item; Value = $read.Text; Known = $read.Exists; Assignment = $Assignment }
    }
}

function Get-IadFactContext {
    <#
    .SYNOPSIS
        Builds what the rules and the documents need from a collection: the observations of each
        fact, the documentation model of each object, the conflicts and duplicates.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Collection, [Parameter(Mandatory = $true)][object[]]$Facts)
    $filters = @{}
    $tags = @{ '0' = 'Default' }
    $names = @{}
    $types = @{}
    foreach ($type in (Get-IadCatalog).types) { $types[$type.key] = $type }
    foreach ($item in $Collection.Objects) {
        if ($item.TypeKey -eq 'AssignmentFilter') { $filters[$item.Id] = $item.Name }
        if ($item.TypeKey -eq 'ScopeTag') { $tags[$item.Id] = $item.Name } elseif ($item.Id.Length -ge 20) { $names[$item.Id] = $item.Name }
    }
    foreach ($id in $Collection.Groups.Keys) { $names[$id] = Get-IadPropertyText -InputObject $Collection.Groups[$id] -Path 'displayName' }
    $platformFact = $Facts | Where-Object kind -EQ 'policyPerPlatform' | Select-Object -First 1
    $index = Get-IadLocationIndex -Facts $Facts
    # Object facts by type. The dates are compared with the date of the collection: the result does not depend on the day of the assessment.
    $objectFacts = @{}
    foreach ($fact in $Facts) { if ($fact.kind -eq 'object') { foreach ($key in @($fact.typeKey) + @(Get-IadObjectPropertyOrDefault $fact 'alsoIn' @())) { if (-not $objectFacts.ContainsKey($key)) { $objectFacts[$key] = [Collections.Generic.List[object]]::new() }; $objectFacts[$key].Add($fact) } } }
    $reference = ConvertTo-IadUtcDate -Value (Get-IadPropertyText -InputObject $Collection.Manifest -Path 'createdAt')
    if ($null -eq $reference) { $reference = [datetime]::UtcNow }

    $observations = @{}
    foreach ($fact in $Facts) { $observations[$fact.id] = [Collections.Generic.List[object]]::new() }
    $deduced = @{}
    $documents = [Collections.Generic.List[object]]::new()
    $assignmentOf = @{}
    foreach ($item in $Collection.Objects) {
        $type = $types[$item.TypeKey]
        $assignment = ConvertTo-IadAssignment -Object $item.Object -Groups $Collection.Groups -Filters $filters
        $assignmentOf["$($item.TypeKey)|$($item.Id)"] = $assignment
        $platform = Get-IadPlatform -Object $item.Object -Type $type
        if ($item.TypeKey -eq 'CompliancePolicy' -and $null -ne $platformFact) {
            $odataType = Get-IadPropertyText -InputObject $item.Object -Path '@odata.type'
            $platform = if ($platformFact.platforms.PSObject.Properties[$odataType]) { [string]$platformFact.platforms.$odataType } else { '?' }
            $observations[$platformFact.id].Add([pscustomobject]@{ Item = $item; Value = $platform; Known = ($platform -ne '?'); Assignment = $assignment })
        }
        if ($item.TypeKey -eq 'SettingsCatalogCompliancePolicy' -and $null -ne $platformFact) { $observations[$platformFact.id].Add([pscustomobject]@{ Item = $item; Value = $(if ($platform) { $platform } else { '?' }); Known = [bool]$platform; Assignment = $assignment }) }
        if ($type.chapter -in 'Compliance', 'Configuration', 'EndpointSecurity', 'Scripts', 'Updates' -and $platform -and $platform -ne '?') { foreach ($part in ($platform -split ', ')) { $deduced[$part] = $true } }
        $rows = @(Get-IadSettingRow -Item $item -Type $type -Labels $Collection.Labels -Names $names)
        foreach ($found in (Get-IadSettingObservation -Item $item -Type $type -Rows $rows -Index $index -Facts $Facts)) { $observations[$found.FactId].Add([pscustomobject]@{ Item = $item; Value = $found.Value; Known = $found.Known; Assignment = $assignment }) }
        if ($type.chapter -eq 'Scripts') { foreach ($fact in $Facts) { if ($fact.kind -eq 'secretIndicator' -and $item.TypeKey -in @($fact.typeKey) + @(Get-IadObjectPropertyOrDefault $fact 'alsoIn' @())) { $observations[$fact.id].Add([pscustomobject]@{ Item = $item; Value = ''; Known = (@($item.Contents).Count -gt 0); Assignment = $assignment }) } } }
        if ($objectFacts.ContainsKey($item.TypeKey)) { foreach ($fact in $objectFacts[$item.TypeKey]) { foreach ($found in (Get-IadObjectObservation -Item $item -Fact $fact -Platform $platform -Assignment $assignment -Reference $reference)) { $observations[$fact.id].Add($found) } } }
        $documents.Add([pscustomobject]@{
                typeKey     = $item.TypeKey; chapter = $type.chapter; id = $item.Id; name = $item.Name
                description = (Protect-IadText -Text (Get-IadPropertyText -InputObject $item.Object -Path 'description')); platform = $platform
                scopeTags   = @(@(Get-IadObjectPropertyOrDefault -Object $item.Object -Name 'roleScopeTagIds' -Default @()) + @(Get-IadObjectPropertyOrDefault -Object $item.Object -Name 'roleScopeTags' -Default @()) | ForEach-Object { if ($tags.ContainsKey([string]$_)) { $tags[[string]$_] } else { [string]$_ } })
                settings    = $rows; assignments = $assignment.Items; exposure = $assignment.Exposure; assignable = [bool]$type.assignments; contents = @($item.Contents)
            })
    }
    $managed = Get-IadObjectPropertyOrDefault -Object $Collection.Manifest -Name 'managedPlatforms' -Default $null
    $platforms = if ($null -ne $managed) { @($managed.PSObject.Properties | Where-Object { [int64]$_.Value -gt 0 } | ForEach-Object Name) } else { @($deduced.Keys | Sort-Object) }
    return [pscustomobject]@{
        Collection = $Collection; Observations = $observations; Platforms = @($platforms); PlatformsKnown = ($null -ne $managed)
        Facts = @($Facts); Documents = $documents.ToArray(); Reference = $reference; Conflicts = @(Get-IadConflict -Documents $documents.ToArray()); Assignments = $assignmentOf
    }
}

Export-ModuleMember -Function 'ConvertTo-IadAssignment', 'Get-IadPolicySetting', 'Get-IadFactContext', 'ConvertTo-IadReadableName', 'Get-IadPlatform'
