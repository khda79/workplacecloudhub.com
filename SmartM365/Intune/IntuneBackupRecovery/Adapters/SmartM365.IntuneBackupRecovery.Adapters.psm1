#Requires -Version 7.5
<#
.SYNOPSIS
    Adapter registry and Generic adapter of Smart Intune Backup & Recovery.

.DESCRIPTION
    Every catalog type names an adapter. The Generic adapter implements the export of a
    catalog type (item read, children, assignments, content files, flags, secrets not
    exported, references). Specialized adapters reuse it and add hooks for what differs.

    L1-B implements the export side of the contract: Export, Test (backup item checks),
    references and normalization. Restore operations arrive in L3.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
$appRoot = Split-Path -Path $PSScriptRoot -Parent
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Graph.psm1') -Scope Local

$script:IbrAdapters = [ordered]@{}
$script:IbrNavigationSuffixes = @('@odata.navigationLink', '@odata.associationLink', '@odata.context', '@odata.editLink', '@odata.id')
$script:IbrUnorderedArrayNames = @('roleScopeTagIds', 'roleScopeTags', 'platforms')

#region Registry

function Register-IbrAdapter {
    <#
    .SYNOPSIS
        Registers an adapter. Hooks: AfterItemRead (scriptblock receiving the export item, the type and the context).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [string]$Base = 'Generic',
        [hashtable]$Hooks = @{}
    )

    foreach ($hook in $Hooks.Keys) {
        if ($hook -notin @('AfterItemRead')) { throw "Adapter ${Name}: unknown hook '$hook'." }
    }
    if ($Name -ne 'Generic' -and -not $script:IbrAdapters.Contains($Base)) { throw "Adapter ${Name}: base adapter '$Base' is not registered." }
    $script:IbrAdapters[$Name] = [pscustomobject]@{ Name = $Name; Base = $Base; Hooks = $Hooks }
}

function Get-IbrAdapterName {
    [CmdletBinding()]
    [OutputType([string[]])]
    param()
    return [string[]]@($script:IbrAdapters.Keys)
}

function Get-IbrAdapter {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Name)
    if (-not $script:IbrAdapters.Contains($Name)) { throw "Adapter '$Name' is not registered." }
    return $script:IbrAdapters[$Name]
}

#endregion

#region Export item helpers

function New-IbrExportItem {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)]$Body)

    return [pscustomobject]@{
        TypeKey     = [string]$Type.key
        SourceId    = Get-IbrPropertyText -InputObject $Body -Path 'id'
        DisplayName = Get-IbrObjectDisplayName -InputObject $Body
        ODataType   = Get-IbrPropertyText -InputObject $Body -Path '@odata.type'
        Body        = $Body
        Assignments = $null
        Meta        = [pscustomobject]@{
            flags                = [Collections.Generic.List[string]]::new()
            warnings             = [Collections.Generic.List[string]]::new()
            secretsNotExported   = [Collections.Generic.List[string]]::new()
            references           = [Collections.Generic.List[object]]::new()
            navigationReferences = [Collections.Generic.List[object]]::new()
        }
        SideFiles   = [Collections.Generic.List[object]]::new()
    }
}

function Add-IbrExportWarning {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Item, [Parameter(Mandatory = $true)][string]$Message)
    $Item.Meta.warnings.Add($Message)
}

function Add-IbrExportReference {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Item,
        [Parameter(Mandatory = $true)][string]$Kind,
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Id
    )
    if ([string]::IsNullOrWhiteSpace($Id) -or $Id -eq '00000000-0000-0000-0000-000000000000') { return }
    foreach ($existing in $Item.Meta.references) { if ($existing.kind -eq $Kind -and $existing.path -eq $Path -and $existing.id -eq $Id) { return } }
    $Item.Meta.references.Add([pscustomobject][ordered]@{ kind = $Kind; path = $Path; id = $Id })
}

function Get-IbrItemUri {
    param([string]$EndpointPath, [string]$Id, [string]$Suffix = '')
    $uri = '{0}/{1}' -f $EndpointPath.TrimEnd('/'), [Uri]::EscapeDataString($Id)
    if ($Suffix) { $uri = '{0}/{1}' -f $uri, $Suffix.TrimStart('/') }
    return $uri
}

function Get-IbrIconExtension {
    param([string]$MimeType)
    switch -Regex ($MimeType) {
        'png' { return 'png' }
        'jpe?g' { return 'jpg' }
        'gif' { return 'gif' }
        default { return 'bin' }
    }
}

function Add-IbrContentFiles {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Item, [Parameter(Mandatory = $true)][psobject]$Type)

    foreach ($content in @($Type.contentFiles)) {
        $values = @(Get-IbrPathValue -InputObject $Item.Body -Path ([string]$content.path) | Where-Object { $_.Value -is [string] -and $_.Value })
        $index = 0
        foreach ($entry in $values) {
            $extension = [string]$content.extension
            if ($extension -eq 'icon') {
                $parentPath = $entry.Path.Substring(0, [Math]::Max(0, $entry.Path.LastIndexOf('.')))
                $mime = if ($parentPath) { Get-IbrPropertyText -InputObject $Item.Body -Path ($parentPath + '.type') } else { '' }
                $extension = 'icon.' + (Get-IbrIconExtension -MimeType $mime)
            }
            if ($values.Count -gt 1) { $extension = '{0}.{1}' -f $index, $extension }
            try {
                $bytes = [Convert]::FromBase64String([string]$entry.Value)
                $Item.SideFiles.Add([pscustomobject]@{ Extension = $extension; Bytes = $bytes; SourcePath = $entry.Path })
            }
            catch {
                Add-IbrExportWarning -Item $Item -Message ("Content at {0} is not valid base64; no side file written (the JSON keeps the original value)." -f $entry.Path)
            }
            $index++
        }
    }
}

function Add-IbrCatalogReferences {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Item, [Parameter(Mandatory = $true)][psobject]$Type)

    foreach ($reference in @($Type.references)) {
        foreach ($entry in @(Get-IbrPathValue -InputObject $Item.Body -Path ([string]$reference.path))) {
            if ($entry.Value -is [string] -or $entry.Value -is [ValueType]) { Add-IbrExportReference -Item $Item -Kind ([string]$reference.kind) -Path $entry.Path -Id ([string]$entry.Value) }
        }
    }
    if ($null -ne $Item.Assignments) {
        $index = 0
        foreach ($assignment in @($Item.Assignments)) {
            $groupId = Get-IbrPropertyText -InputObject $assignment -Path 'target.groupId'
            Add-IbrExportReference -Item $Item -Kind 'Group' -Path ("assignments[{0}].target.groupId" -f $index) -Id $groupId
            $filterId = Get-IbrPropertyText -InputObject $assignment -Path 'target.deviceAndAppManagementAssignmentFilterId'
            Add-IbrExportReference -Item $Item -Kind 'AssignmentFilter' -Path ("assignments[{0}].target.deviceAndAppManagementAssignmentFilterId" -f $index) -Id $filterId
            $index++
        }
    }
}

function Add-IbrSecretsNotExported {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Item, [Parameter(Mandatory = $true)][psobject]$Type)

    foreach ($path in @($Type.secretProperties)) {
        foreach ($entry in @(Get-IbrPathValue -InputObject $Item.Body -Path ([string]$path))) {
            if ($null -eq $entry.Value -or ($entry.Value -is [string] -and -not $entry.Value)) { $Item.Meta.secretsNotExported.Add($entry.Path) }
        }
    }
}

#endregion

#region Generic export

function Export-IbrItem {
    <#
    .SYNOPSIS
        Exports one object of a catalog type: full read, children, assignments, content files,
        flags, secrets not exported, references, then the adapter hooks.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Type,
        [Parameter(Mandatory = $true)]$ListItem,
        [Parameter(Mandatory = $true)][string]$EndpointPath,
        [hashtable]$Context = @{}
    )

    $adapter = Get-IbrAdapter -Name ([string]$Type.adapter)
    $id = Get-IbrPropertyText -InputObject $ListItem -Path 'id'
    if (-not $id) { throw "[$($Type.key)] An object returned by $EndpointPath has no id." }
    $step = '{0} {1}' -f $Type.key, $id

    $body = $ListItem
    if ([bool]$Type.itemRead) {
        $expand = [string](Get-IbrObjectPropertyOrDefault $Type 'itemExpand' '')
        $suffix = if ($expand) { '?$expand=' + $expand } else { '' }
        $body = Invoke-IbrGraphRequest -Method GET -Uri ((Get-IbrItemUri -EndpointPath $EndpointPath -Id $id) + $suffix) -Api ([string]$Type.api) -Step $step
        if ($null -eq $body) { throw "[$step] The item read returned no content." }
    }
    else {
        $body = Copy-IbrJsonValue $ListItem
    }
    $item = New-IbrExportItem -Type $Type -Body $body

    foreach ($child in @($Type.children)) {
        try {
            $values = @(Get-IbrGraphCollection -Uri (Get-IbrItemUri -EndpointPath $EndpointPath -Id $id -Suffix ([string]$child.path)) -Api ([string]$Type.api) -Step ("{0} {1}" -f $step, $child.name))
            $item.Body | Add-Member -NotePropertyName ([string]$child.name) -NotePropertyValue @($values) -Force
        }
        catch {
            if ([bool](Get-IbrObjectPropertyOrDefault $child 'optional' $false)) { Add-IbrExportWarning -Item $item -Message ("Optional child {0} not read: {1}" -f $child.name, $_.Exception.Message) }
            else { throw }
        }
    }

    if ($null -ne $Type.assignments) {
        $item.Assignments = @(Get-IbrGraphCollection -Uri (Get-IbrItemUri -EndpointPath $EndpointPath -Id $id -Suffix ([string]$Type.assignments.path)) -Api ([string]$Type.api) -Step ("{0} assignments" -f $step))
    }

    foreach ($flag in @(Get-IbrItemFlag -Type $Type -Item $item.Body)) { $item.Meta.flags.Add($flag) }
    Add-IbrSecretsNotExported -Item $item -Type $Type
    Add-IbrContentFiles -Item $item -Type $Type

    if ($adapter.Hooks.ContainsKey('AfterItemRead')) { & $adapter.Hooks['AfterItemRead'] $item $Type (@{ EndpointPath = $EndpointPath } + $Context) }

    Add-IbrCatalogReferences -Item $item -Type $Type
    return $item
}

function Get-IbrObjectPropertyOrDefault {
    param($Object, [string]$Name, $Default)
    if ($null -eq $Object) { return $Default }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return $Default }
    return $property.Value
}

#endregion

#region Backup item checks and normalization

function Test-IbrBackupItem {
    <#
    .SYNOPSIS
        Checks a saved backup item envelope; returns the list of problems (empty when valid).
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)]$Envelope, [Parameter(Mandatory = $true)][psobject]$Type)

    $problems = [Collections.Generic.List[string]]::new()
    $meta = Get-IbrObjectPropertyOrDefault $Envelope 'ibr' $null
    $object = Get-IbrObjectPropertyOrDefault $Envelope 'object' $null
    if ($null -eq $meta) { $problems.Add('Missing ibr metadata.') }
    if ($null -eq $object) { $problems.Add('Missing object.'); return [string[]]$problems.ToArray() }
    if ($null -ne $meta -and [string]$meta.typeKey -ne [string]$Type.key) { $problems.Add(("Type key {0} does not match {1}." -f $meta.typeKey, $Type.key)) }
    if (-not (Get-IbrPropertyText -InputObject $object -Path 'id')) { $problems.Add('Object has no id.') }
    foreach ($key in @($Type.matchKey)) {
        if (@(Get-IbrPathValue -InputObject $object -Path ([string]$key)).Count -eq 0) { $problems.Add("Match key property '$key' is missing.") }
    }
    return [string[]]$problems.ToArray()
}

function Remove-IbrPathProperty {
    param($InputObject, [string]$Path)
    $segments = @(Split-IbrObjectPath -Path $Path)
    $parents = @([pscustomobject]@{ Value = $InputObject; Path = '' })
    if ($segments.Count -gt 1) {
        $parentPath = ($segments[0..($segments.Count - 2)] | ForEach-Object { if ($_.IsArray) { $_.Name + '[]' } else { $_.Name } }) -join '.'
        $parents = @(Get-IbrPathValue -InputObject $InputObject -Path $parentPath)
    }
    $last = $segments[-1].Name
    foreach ($parent in $parents) {
        if ($null -ne $parent.Value -and $parent.Value -isnot [string] -and $parent.Value -isnot [ValueType] -and $parent.Value.PSObject.Properties[$last]) {
            $parent.Value.PSObject.Properties.Remove($last)
        }
    }
}

function ConvertTo-IbrSortedValue {
    param($Value, [string]$Name = '')
    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return $Value }
    if ($Value -is [Collections.IList]) {
        $items = @($Value | ForEach-Object { ConvertTo-IbrSortedValue -Value $_ })
        if ($Name -in $script:IbrUnorderedArrayNames -and @($items | Where-Object { $_ -isnot [string] }).Count -eq 0) { $items = @($items | Sort-Object) }
        return , $items
    }
    $sorted = [ordered]@{}
    foreach ($property in @($Value.PSObject.Properties | Sort-Object Name)) {
        $isLink = $false
        foreach ($suffix in $script:IbrNavigationSuffixes) { if ($property.Name.EndsWith($suffix)) { $isLink = $true } }
        if ($isLink) { continue }
        $sorted[$property.Name] = ConvertTo-IbrSortedValue -Value $property.Value -Name $property.Name
    }
    return [pscustomobject]$sorted
}

function ConvertTo-IbrComparable {
    <#
    .SYNOPSIS
        Returns a normalized copy of an object for comparison: generated and read-only
        properties removed, OData links removed, keys sorted, unordered arrays sorted.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$InputObject,
        [Parameter(Mandatory = $true)][psobject]$Type,
        [string[]]$GlobalGeneratedProperties = @('id', 'createdDateTime', 'lastModifiedDateTime', 'version', '@odata.context')
    )

    $copy = Copy-IbrJsonValue $InputObject
    foreach ($path in @($GlobalGeneratedProperties) + @($Type.generatedProperties)) { Remove-IbrPathProperty -InputObject $copy -Path ([string]$path) }
    return (ConvertTo-IbrSortedValue -Value $copy)
}

#endregion

# Specialized adapters (explicit list: no wildcard loading).
Register-IbrAdapter -Name 'Generic'
foreach ($adapterFile in @(
        'SmartM365.IntuneBackupRecovery.Adapter.DeviceConfiguration.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.SettingsCatalog.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.AdminTemplates.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.EndpointSecurityIntents.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.Compliance.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.Scripts.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.Autopilot.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.EnrollmentConfiguration.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.Apps.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.AppProtection.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.AppConfiguration.ps1'
    )) {
    . (Join-Path -Path $PSScriptRoot -ChildPath $adapterFile)
}

Export-ModuleMember -Function @(
    'Register-IbrAdapter', 'Get-IbrAdapterName', 'Get-IbrAdapter', 'Export-IbrItem',
    'Test-IbrBackupItem', 'ConvertTo-IbrComparable'
)
