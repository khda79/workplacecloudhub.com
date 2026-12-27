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
        Write-IadProgress -Step Types -Index $rank -Count $wanted.Count -Detail $type.displayName.en
        # Microsoft Graph refuses these addresses to an application: no request is sent.
        $result = if ($type.delegatedOnly -and (Get-IadPropertyText -InputObject $TenantProfile -Path 'AuthMode') -ne 'Delegated') { [pscustomobject]@{ key = $type.key; state = 'NotSupported'; reason = 'only with a delegated sign-in'; objects = @() } } else { Read-IadType -Type $type -ListCache $lists -Labels $labels }
        Write-IadLog -Level $(if ($result.state -in 'Read', 'Empty') { 'INFO' } else { 'WARN' }) -Message ('[{0}/{1}] {2}: {3}, {4} object(s){5}' -f $rank, $wanted.Count, $type.key, $result.state, $result.objects.Count, $(if ($result.reason) { ", $($result.reason)" }))
        $result
    }
    Write-IadProgress -Step Names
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
    # Without the names, the documents show ids and the check of deleted groups is not possible.
    if ($null -eq $groups) { $source.groupsNotRead = $true }
    if ($null -ne $platforms) { $source.managedPlatforms = $platforms }
    return [pscustomobject]$source
}

Export-ModuleMember -Function 'Get-IadReadPath', 'Get-IadReadPermission', 'Read-IadType', 'Read-IadTenantSource'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA7GzZ8j7LXItZc
# mzoFqlUMAf72T271rJWk1VDKb8KkJqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIJ13Bo2Mgf5i8ShXOvwM5fW8nlfYkwv2dKZ1bp2/JC+MMA0GCSqG
# SIb3DQEBAQUABIIBgHgjOePJmXTdGNGhCcz6wWA87dmTjkkE9+dvjQcEe+TwYKsI
# Gr/KCMYkaoao7B/oJZ40JUHpy0yBMIhIxw8mDPZqoBIQm8YUifcFNHjxQqbw3ZG0
# 89FbWfiIkTe3sBWTC1U8txcSx8qsOGe/5N1pV+v3LtpO1BX+rHZ1cvzgAaXd1Utv
# GmiuS9oGHx5VfynIm5h0zMTi9bfySG35sDYBxUyCc8aotVeJ38SIuRqtZcV1woQZ
# AvUFSRw3Iwi7P3KDNsw/KYm1yB1etF/yl4v1H2byRkuVvDMkWyaRS0WSQ2k9QpIR
# G2Hj4UN05GqqAFWBKtyV0pF8JiyUKJz/ziHz1hsZDRw5hM3UWpTOkNP241zkKQ2f
# 8Vup299UznJVvOPX3xMPFIDyIjMGRbB4x3RMJCFwCDig/QQT/QPKjSAMQKAhu3ao
# zrLyWF6JL7WOfTITUJJ6ogaltMlxaKDIUI/s7jU9uodCTlY0KBOu8ePTrIJKFSzR
# lJzLDDDjirv6Pw++iKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwODUx
# MjdaMC8GCSqGSIb3DQEJBDEiBCCYNuvILKIwxonw75qwAhJC09x/2TeOyegdbrxK
# 15nLmjANBgkqhkiG9w0BAQEFAASCAgAMIsv/obkPaPN8aiBEaefDJqV4/rnWBeXX
# BasSUi/WDvK6+Nd9bFmROPjb5MYrykfqFPyOZxA0x2As7o+FvuLTr4BbRU5lu96p
# XivCQPEK+eoWl+bLz2o/DbidpY/nTKWW+yIsfR/VJ3az5ZdFXVdRHcQyju6HHCsX
# goCLTCWFuv+76D8edW8sQOH5uScw1jes1PjZl5lhm0KcrChkF5Phow8p4pbi9m6v
# N2wrYvXu+QvRkJ6Xa7aMlJ6MOZQx8fr8L7pWziwhQNEydeeS0fESHcD4t8QvFG+Y
# j8O89hs/FJIvdDfsabgJxjxj46FhLxFyx06zFIWIHT1mgXh7ORz/0H7C8/fPInOB
# WS/ZOtwlUJWhrJUppLmvkTmBYJVeXtbfvbDy0+zMVoE/VHcbcDCp1nNS5dAp25/9
# sGqYjG4Bu9vEjfIBvWazj5phQJ2BigJBCk0MwJJqtVZEjAk1JeScLrEeLs3ZlOCd
# 7R/4NyllkX10khAjj2eQoosOUSfcqXi7YGZ4BLIb+ocOyEaGufWjgSrxMB6h5dB+
# tvaT5mUAQaW0Ij0lxtVSgO+I5LO+xHde7tcQqcieksCuBIDFU6Cgm7cIeVNj5618
# zmsV+y878yKg+vOGtbHXk4EQJOvRukcodS4VrSEb89c7RIjLO6vyfsQWxPtVo1ko
# G7e7fIvuOQ==
# SIG # End signature block
