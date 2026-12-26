#Requires -Version 7.5
<#
.SYNOPSIS
    Reads the Intune configuration of the connected tenant, as described by the catalog. GET only.

.DESCRIPTION
    A type that is refused or fails is reported and never stops the others. Nothing is written here:
    the result goes to New-IadCollection, which removes the secrets before the first file.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
foreach ($name in 'Core', 'Catalog', 'Graph') { Import-Module (Join-Path $PSScriptRoot "SmartM365.IntuneAssessmentDesign.$name.psm1") -Scope Local }

function Get-IadReadPath {
    <#
    .SYNOPSIS
        Closed list of the addresses that a collection may read.
    #>
    param([string[]]$TypeKey)
    $keys = Get-IadTypeSelection -TypeKey $TypeKey
    # An address of the Entra option is refused unless the option was asked.
    $paths = @((Get-IadCatalog).types | Where-Object { -not $_.option -or $_.key -in $keys } | ForEach-Object { $_.endpoints } | ForEach-Object { $_.path }) + '/deviceManagement/roleAssignments', '/deviceManagement/configurationSettings', '/deviceManagement/complianceSettings', '/deviceManagement/reusableSettings', '/deviceManagement/managedDeviceOverview', '/organization', '/groups'
    return , [string[]]@($paths | Select-Object -Unique)
}

function Get-IadReadPermission {
    <#
    .SYNOPSIS
        Read permissions used by the chosen types.
    #>
    param([string[]]$TypeKey)
    $keys = Get-IadTypeSelection -TypeKey $TypeKey
    $types = (Get-IadCatalog).types | Where-Object { $_.key -in $keys }
    return , [string[]]@(@($types | ForEach-Object { $_.readPermissions }) + 'DeviceManagementManagedDevices.Read.All', 'Group.Read.All', 'Organization.Read.All' | Sort-Object -Unique)
}

function Test-IadTypeItem {
    # Does this object of a shared list belong to the type?
    param([Parameter(Mandatory = $true)]$Type, [Parameter(Mandatory = $true)]$Item)
    foreach ($rule in $Type.excludeWhen) { if ((Get-IadPropertyText -InputObject $Item -Path $rule.path) -eq [string]$rule.equals) { return $false } }
    if ($null -eq $Type.partition) { return $true }
    $value = Get-IadPropertyText -InputObject $Item -Path $Type.partition.path
    $include = @(Get-IadObjectPropertyOrDefault -Object $Type.partition -Name 'include' -Default @())
    $exclude = @(Get-IadObjectPropertyOrDefault -Object $Type.partition -Name 'exclude' -Default @())
    if ($include.Count -gt 0 -and @($include | Where-Object { $value -like $_ }).Count -eq 0) { return $false }
    return (@($exclude | Where-Object { $value -like $_ }).Count -eq 0)
}

function Add-IadDefinitionLabel {
    # Keeps the published names, then removes the definitions from the settings.
    param([AllowEmptyCollection()][object[]]$Setting, [Parameter(Mandatory = $true)][hashtable]$Labels)
    foreach ($item in $Setting) {
        foreach ($definition in @(Get-IadObjectPropertyOrDefault -Object $item -Name 'settingDefinitions' -Default @())) { Add-IadLabel -Definition $definition -Labels $Labels }
        foreach ($name in @($item.PSObject.Properties.Name)) { if ($name -like 'settingDefinitions*') { $item.PSObject.Properties.Remove($name) } }
    }
}

function Add-IadLabel {
    param([AllowNull()]$Definition, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $id = Get-IadPropertyText -InputObject $Definition -Path 'id'
    $name = Get-IadPropertyText -InputObject $Definition -Path 'displayName'
    if (-not $id -or -not $name -or $Labels.ContainsKey($id)) { return }
    $options = [ordered]@{}
    foreach ($option in @(Get-IadObjectPropertyOrDefault -Object $Definition -Name 'options' -Default @())) { $key = Get-IadPropertyText -InputObject $option -Path 'itemId'; if ($key) { $options[$key] = Get-IadPropertyText -InputObject $option -Path 'displayName' } }
    $Labels[$id] = [pscustomobject]@{ name = $name; options = [pscustomobject]$options }
}

function Get-IadDefinitionId {
    # Every setting id used in an object, nested ones included.
    param([AllowNull()]$InputObject)
    $stack = [Collections.Generic.Stack[object]]::new(); $stack.Push($InputObject)
    while ($stack.Count -gt 0) {
        $node = $stack.Pop()
        if ($null -eq $node -or $node -is [string] -or $node -is [ValueType]) { continue }
        if ($node -is [Collections.IList]) { foreach ($item in $node) { $stack.Push($item) }; continue }
        foreach ($property in $node.PSObject.Properties) { if ($property.Name -eq 'settingDefinitionId' -and $property.Value) { [string]$property.Value } else { $stack.Push($property.Value) } }
    }
}

function Read-IadObject {
    # One object: full read, lists below it, assignments.
    param([Parameter(Mandatory = $true)]$Type, [Parameter(Mandatory = $true)]$Listed, [Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][string]$Api, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $id = Get-IadPropertyText -InputObject $Listed -Path 'id'
    if (-not $id) { throw (New-IadException -Message "An object of $Path has no id.") }
    $root = '{0}/{1}' -f $Path, [Uri]::EscapeDataString($id)
    $object = $Listed
    if ($Type.itemRead) {
        $query = @(if ($Type.itemSelect) { '$select=' + $Type.itemSelect }; if ($Type.itemExpand) { '$expand=' + $Type.itemExpand }) -join '&'
        $object = Invoke-IadGraphGet -Path ($root + $(if ($query) { "?$query" })) -Api $Api
        if ($null -eq $object) { throw (New-IadException -Message "The answer of $Path/{id} is empty.") }
    }
    else { $object = Copy-IadJsonValue -Value $Listed }
    foreach ($child in $Type.children) {
        $expand = Get-IadPropertyText -InputObject $child -Path 'expand'
        $values = Get-IadGraphCollection -Path ("$root/$($child.path)" + $(if ($expand) { "?`$expand=$expand" })) -Api $Api
        if ($expand -eq 'settingDefinitions') { Add-IadDefinitionLabel -Setting $values -Labels $Labels }
        foreach ($next in @(Get-IadObjectPropertyOrDefault -Object $child -Name 'perItem' -Default @())) {
            foreach ($value in $values) {
                $nested = Get-IadGraphCollection -Path ('{0}/{1}/{2}/{3}' -f $root, $child.path.Split('?')[0], [Uri]::EscapeDataString([string]$value.id), $next.path) -Api $Api
                $value | Add-Member -NotePropertyName $next.name -NotePropertyValue $nested -Force
            }
        }
        $object | Add-Member -NotePropertyName $child.name -NotePropertyValue $values -Force
    }
    if ($Type.assignments -eq 'expand') {
        # No address of its own for these assignments. A cut list is refused, never taken as complete.
        $expanded = Invoke-IadGraphGet -Path "$root`?`$expand=assignments" -Api $Api
        if ($null -eq $expanded -or $null -eq $expanded.PSObject.Properties['assignments'] -or $expanded.PSObject.Properties['assignments@odata.nextLink']) { throw (New-IadException -Message "The assignments of $Path/{id} are not complete.") }
        $object | Add-Member -NotePropertyName assignments -NotePropertyValue @($expanded.assignments | Where-Object { $null -ne $_ }) -Force
    }
    elseif ($Type.assignments) { $object | Add-Member -NotePropertyName assignments -NotePropertyValue (Get-IadGraphCollection -Path "$root/assignments" -Api $Api) -Force }
    if ($Type.key -eq 'RoleDefinition') {
        # Graph gives the members of a role assignment only when it is read alone.
        $full = foreach ($assignment in $object.roleAssignments) {
            $one = Invoke-IadGraphGet -Path ('/deviceManagement/roleAssignments/' + [Uri]::EscapeDataString([string]$assignment.id))
            if ($null -eq $one -or $null -eq $one.PSObject.Properties['members']) { throw (New-IadException -Message 'The members of a role assignment were not returned.') }
            $one
        }
        $object | Add-Member -NotePropertyName roleAssignments -NotePropertyValue @($full) -Force
    }
    return $object
}

function ConvertTo-IadEntraObject {
    # Accounts are counted, never named: the id of a person is not needed.
    param([Parameter(Mandatory = $true)]$Object, [Parameter(Mandatory = $true)][string]$Path)
    if ($Path -like '/policies/mobile*') {
        $Object | Add-Member -NotePropertyName mobilityKind -NotePropertyValue $(if ($Path -like '*DeviceManagement*') { 'MDM' } else { 'MAM' }) -Force
        # One application has both scopes: the kind makes the id unique.
        $Object.id = '{0}-{1}' -f $Object.mobilityKind, $Object.id
        $Object | Add-Member -NotePropertyName includedGroups -NotePropertyValue @(@(Get-IadObjectPropertyOrDefault -Object $Object -Name 'includedGroups' -Default @()) | ForEach-Object { Get-IadPropertyText -InputObject $_ -Path 'displayName' }) -Force
        return $Object
    }
    $users = @(Get-IadPathValue -InputObject $Object -Path 'conditions.users' | ForEach-Object { $_.Value })
    foreach ($node in $users) {
        foreach ($side in 'include', 'exclude') {
            $values = @(Get-IadObjectPropertyOrDefault -Object $node -Name ($side + 'Users') -Default @())
            $accounts = @($values | Where-Object { $_ -match '^[0-9a-fA-F-]{36}$' })
            if ($accounts.Count -eq 0) { continue }
            $node.($side + 'Users') = @($values | Where-Object { $_ -notin $accounts })
            $node | Add-Member -NotePropertyName ($side + 'UserAccounts') -NotePropertyValue $accounts.Count -Force
        }
    }
    return $Object
}

function Get-IadReadFailure {
    # State and reason of a failed read. The reason never holds a value.
    param([Parameter(Mandatory = $true)][Management.Automation.ErrorRecord]$ErrorRecord)
    $status = Get-IadGraphStatus -ErrorRecord $ErrorRecord
    return [pscustomobject]@{ Status = $status; State = $(if ($status -in 401, 403) { 'Denied' } else { 'Failed' }); Reason = $(if ($status) { "HTTP $status" } else { $ErrorRecord.Exception.Message }) }
}

function Read-IadType {
    <#
    .SYNOPSIS
        Reads every object of a type. Returns key, state, reason and objects.
    #>
    param([Parameter(Mandatory = $true)]$Type, [Parameter(Mandatory = $true)][hashtable]$ListCache, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $objects = [Collections.Generic.List[object]]::new()
    $failures = [Collections.Generic.List[object]]::new()
    foreach ($endpoint in $Type.endpoints) {
        $path = $endpoint.path
        $api = Get-IadObjectPropertyOrDefault -Object $endpoint -Name 'api' -Default 'beta'
        $singleton = Get-IadObjectPropertyOrDefault -Object $endpoint -Name 'singleton' -Default $null
        $odataType = Get-IadObjectPropertyOrDefault -Object $endpoint -Name 'odataType' -Default ''
        $expand = Get-IadObjectPropertyOrDefault -Object $endpoint -Name 'expand' -Default ''
        try {
            if ($null -ne $singleton) {
                $object = Invoke-IadGraphGet -Path $path -Api $api
                if ($null -eq $object) { continue }
                foreach ($name in 'id', 'displayName') { if (-not (Get-IadPropertyText -InputObject $object -Path $name)) { $object | Add-Member -NotePropertyName $name -NotePropertyValue $singleton.$name -Force } }
                $objects.Add($object)
                continue
            }
            # Several types share one list: it is read once. A refusal is kept too.
            if (-not $ListCache.ContainsKey($path)) { try { $ListCache[$path] = Get-IadGraphCollection -Path ($path + $(if ($expand) { "?`$expand=$expand" })) -Api $api } catch { $ListCache[$path] = $_ } }
            if ($ListCache[$path] -is [Management.Automation.ErrorRecord]) { $failures.Add((Get-IadReadFailure -ErrorRecord $ListCache[$path])); continue }
        }
        catch {
            $failure = Get-IadReadFailure -ErrorRecord $_
            if ($failure.Status -notin $Type.absentStatus) { $failures.Add($failure) }
            continue
        }
        foreach ($listed in $ListCache[$path]) {
            if (-not (Test-IadTypeItem -Type $Type -Item $listed)) { continue }
            try {
                $object = Read-IadObject -Type $Type -Listed $listed -Path $path -Api $api -Labels $Labels
                # Graph leaves out the type of an object read under the address of this type.
                if ($odataType -and -not (Get-IadPropertyText -InputObject $object -Path '@odata.type')) { $object | Add-Member -NotePropertyName '@odata.type' -NotePropertyValue $odataType -Force }
                if ($Type.option) { $object = ConvertTo-IadEntraObject -Object $object -Path $path }
                $objects.Add($object)
            }
            catch {
                $failure = Get-IadReadFailure -ErrorRecord $_
                # Every read of this object is under its own address: 404 means it was deleted meanwhile.
                if ($failure.Status -eq 404) { Write-IadLog -Level WARN "$($Type.key): one object disappeared during the collection." ; continue }
                $failures.Add($failure)
            }
        }
    }
    $state = if ($failures.Count -gt 0) { $failures[0].State } elseif ($objects.Count -gt 0) { 'Read' } else { 'Empty' }
    $reason = if ($failures.Count -gt 0) { $failures[0].Reason + $(if ($objects.Count -gt 0 -or $failures.Count -gt 1) { ' ({0} read(s) failed, {1} object(s) read)' -f $failures.Count, $objects.Count }) } else { '' }
    return [pscustomobject]@{ key = $Type.key; state = $state; reason = $reason; objects = $objects.ToArray() }
}

function Get-IadGroupId {
    # Groups named by assignments and by role assignments.
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$TypeResult)
    $ids = foreach ($type in $TypeResult) {
        foreach ($object in $type.objects) {
            foreach ($path in 'assignments[].target.groupId', 'roleAssignments[].members[]', 'roleAssignments[].resourceScopes[]', 'conditions.users.includeGroups[]', 'conditions.users.excludeGroups[]') { foreach ($node in @(Get-IadPathValue -InputObject $object -Path $path)) { [string]$node.Value } }
        }
    }
    return , [string[]]@($ids | Where-Object { $_ -match '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$' -and $_ -ne [guid]::Empty } | Sort-Object -Unique)
}

function Read-IadGroup {
    <#
    .SYNOPSIS
        Name and rule of the groups used, never their members. A deleted group is not returned.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Id)
    $groups = [Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $Id.Count; $i += 15) {
        $filter = 'id in ({0})' -f ((@($Id)[$i..([Math]::Min($i + 14, $Id.Count - 1))] | ForEach-Object { "'$_'" }) -join ',')
        foreach ($group in (Get-IadGraphCollection -Path ('/groups?$select=id,displayName,groupTypes,membershipRule&$filter=' + [Uri]::EscapeDataString($filter)) -Api 'v1.0')) { $groups.Add([ordered]@{ id = $group.id; displayName = $group.displayName; membershipRule = (Get-IadObjectPropertyOrDefault -Object $group -Name 'membershipRule' -Default $null) }) }
    }
    return , $groups.ToArray()
}

function Read-IadManagedPlatform {
    <#
    .SYNOPSIS
        Number of managed devices for each platform. $null when unknown, or when there is no device
        yet: the platforms are then taken from the policies.
    #>
    $summary = (Invoke-IadGraphGet -Path '/deviceManagement/managedDeviceOverview' -Api 'v1.0').deviceOperatingSystemSummary
    $count = { param($pattern) $values = @($summary.PSObject.Properties | Where-Object { $_.Name -match $pattern -and $null -ne $_.Value } | ForEach-Object { [int64]$_.Value }); if ($values.Count -gt 0) { ($values | Measure-Object -Maximum).Maximum } else { 0 } }
    $platforms = [ordered]@{ 'Windows' = (& $count '^windowsCount$'); 'iOS/iPadOS' = (& $count '^iosCount$'); 'macOS' = (& $count '^macOSCount$'); 'Android' = (& $count '^(android|aosp)\w*Count$'); 'Linux' = (& $count '^linuxCount$') }
    if (($platforms.Values | Measure-Object -Sum).Sum -eq 0) { return $null }
    return [pscustomobject]$platforms
}

function Read-IadTenantSource {
    <#
    .SYNOPSIS
        Reads the connected tenant. Returns the source of New-IadCollection. Progress receives the
        type, its rank and the number of types.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$TenantProfile, [string[]]$TypeKey, [AllowNull()][scriptblock]$Progress)
    $catalog = Get-IadCatalog
    $keys = Get-IadTypeSelection -TypeKey $TypeKey
    Set-IadGraphReadPath -Path (Get-IadReadPath -TypeKey $TypeKey)
    $labels = @{}; $lists = @{}; $rank = 0
    $wanted = @($catalog.types | Where-Object { $_.key -in $keys })
    $results = foreach ($type in $catalog.types) {
        if ($type.key -notin $wanted.key) { [pscustomobject]@{ key = $type.key; state = 'NotRequested'; reason = ''; objects = @() }; continue }
        $rank++
        if ($Progress) { & $Progress $type $rank $wanted.Count }
        # Microsoft Graph refuses these addresses to an application: no request is sent.
        $result = if ($type.delegatedOnly -and (Get-IadPropertyText -InputObject $TenantProfile -Path 'AuthMode') -ne 'Delegated') { [pscustomobject]@{ key = $type.key; state = 'NotSupported'; reason = 'only with a delegated sign-in'; objects = @() } } else { Read-IadType -Type $type -ListCache $lists -Labels $labels }
        Write-IadLog -Level $(if ($result.state -in 'Read', 'Empty') { 'INFO' } else { 'WARN' }) -Message ('[{0}/{1}] {2}: {3}, {4} object(s){5}' -f $rank, $wanted.Count, $type.key, $result.state, $result.objects.Count, $(if ($result.reason) { ", $($result.reason)" }))
        $result
    }
    # Names that did not come with the policies: reusable settings, and any setting left.
    $ids = @{}
    foreach ($result in $results) { $format = ($catalog.types | Where-Object key -EQ $result.key).format; if ($format -eq 'catalog') { foreach ($id in @(Get-IadDefinitionId -InputObject $result.objects)) { if (-not $labels.ContainsKey($id)) { $ids[$id] = $result.key } } } }
    foreach ($id in $ids.Keys) {
        $list = switch ($ids[$id]) { 'ReusableSetting' { 'reusableSettings' } 'SettingsCatalogCompliancePolicy' { 'complianceSettings' } default { 'configurationSettings' } }
        try { Add-IadLabel -Definition (Invoke-IadGraphGet -Path ('/deviceManagement/{0}/{1}' -f $list, [Uri]::EscapeDataString($id))) -Labels $labels } catch { Write-IadLog -Level WARN "Name of a setting not read ($(Get-IadGraphStatus -ErrorRecord $_)): the document builds it from the technical name." }
    }
    $try = { param($what, $code) try { return (& $code) } catch { Write-IadLog -Level WARN ('{0} not read: {1}' -f $what, (Get-IadReadFailure -ErrorRecord $_).Reason); return $null } }
    $groupIds = Get-IadGroupId -TypeResult $results
    $groups = & $try 'Group names' { Read-IadGroup -Id $groupIds }
    $platforms = & $try 'Number of devices' { Read-IadManagedPlatform }
    $name = & $try 'Tenant name' { @((Invoke-IadGraphGet -Path '/organization?$select=id,displayName' -Api 'v1.0').value)[0].displayName }
    $source = [ordered]@{
        createdAt = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ'); fictitious = $false
        tenant    = [pscustomobject]@{ id = $TenantProfile.TenantId; displayName = $(if ($name) { [string]$name } else { $TenantProfile.Name }); environment = $TenantProfile.Environment }
        groups    = @($groups | Where-Object { $null -ne $_ }); types = @($results); labels = [pscustomobject]$labels
    }
    if ($null -ne $platforms) { $source.managedPlatforms = $platforms }
    return [pscustomobject]$source
}

Export-ModuleMember -Function 'Get-IadReadPath', 'Get-IadReadPermission', 'Read-IadType', 'Read-IadTenantSource'
