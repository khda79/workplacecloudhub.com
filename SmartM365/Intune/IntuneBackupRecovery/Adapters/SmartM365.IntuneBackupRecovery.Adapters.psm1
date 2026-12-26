#Requires -Version 7.5
<#
.SYNOPSIS
    Adapter registry and Generic adapter of Smart Intune Backup & Recovery.

.DESCRIPTION
    Every catalog type names an adapter. The Generic adapter implements the export of a
    catalog type (item read, children, assignments, content files, flags, secrets not
    exported, references). Specialized adapters reuse it and add hooks for what differs.

    Export side: Export, Test (backup item checks), references and normalization.
    Restore side: write body, create, update, assignments, target state, delete (rollback),
    plan checks and deferred operations. Hooks of specialized adapters:
      AfterItemRead  (Item, Type, Context)              export
      PlanCheck      (Envelope, Type, Context)          returns limitation / block records
      BeforeWrite    (Object, Envelope, Type, Context)  changes the mapped object, returns limitations
      CreateOverride (Body, Envelope, Type, Context)    replaces the POST, returns the created object
      UpdateOverride (Body, Envelope, Type, Context)    replaces the PATCH/PUT
      PreviewWrites  (Object, Root, TargetId, Type, Context) extra writes of an update (change preview)
      AfterWrite     (Body, Envelope, Type, Context)    sub-resources after create or update
      Deferred       (Envelope, Type, Context)          returns the request left once every object exists
                                                        (relationships: Suffix, Body), sent by the engine
    Context keys: EndpointPath, TargetId, Operation, MapId (scriptblock Kind, Id -> target id),
    Limitations (list of strings the hook can add to).

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
$appRoot = Split-Path -Path $PSScriptRoot -Parent
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Graph.psm1') -Scope Local

$script:IbrAdapters = [ordered]@{}
$script:IbrNavigationSuffixes = @('@odata.navigationLink', '@odata.associationLink', '@odata.context', '@odata.editLink', '@odata.id', '@odata.bind', '@odata.nextLink', '@odata.count')
$script:IbrWriteLinkSuffixes = @('@odata.navigationLink', '@odata.associationLink', '@odata.context', '@odata.editLink', '@odata.nextLink', '@odata.count')
$script:IbrAdapterHooks = @('AfterItemRead', 'PlanCheck', 'BeforeWrite', 'CreateOverride', 'UpdateOverride', 'PreviewWrites', 'AfterWrite', 'Deferred')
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
        if ($hook -notin $script:IbrAdapterHooks) { throw "Adapter ${Name}: unknown hook '$hook'." }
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
            # Known limitations of this object (content Graph does not return): the object is
            # saved, but the backup is never complete for it and it is never restored automatically.
            limitations          = [Collections.Generic.List[string]]::new()
            secretsNotExported   = [Collections.Generic.List[string]]::new()
            secretsIncluded      = [Collections.Generic.List[string]]::new()
            references           = [Collections.Generic.List[object]]::new()
            navigationReferences = [Collections.Generic.List[object]]::new()
        }
        SideFiles   = [Collections.Generic.List[object]]::new()
        # Secret values read with "Include secrets": written only to secrets.json of an encrypted
        # backup, never to the object file, the logs or the reports.
        Secrets     = [Collections.Generic.List[object]]::new()
    }
}

function Add-IbrExportWarning {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Item, [Parameter(Mandatory = $true)][string]$Message)
    $Item.Meta.warnings.Add($Message)
}

function Add-IbrExportLimitation {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Item, [Parameter(Mandatory = $true)][string]$Message)
    if (-not $Item.Meta.limitations.Contains($Message)) { $Item.Meta.limitations.Add($Message) }
    if (-not $Item.Meta.flags.Contains('ContentNotReturned')) { $Item.Meta.flags.Add('ContentNotReturned') }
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
        # Required content that Graph does not return is a known limitation, not an error.
        if ($values.Count -eq 0 -and [bool](Get-IbrObjectPropertyOrDefault $content 'required' $false)) {
            $message = [string](Get-IbrObjectPropertyOrDefault $content 'missingLimitation' '')
            if (-not $message) { $message = 'Content {0} not returned by Microsoft Graph: keep the original file separately.' -f $content.path }
            Add-IbrExportLimitation -Item $Item -Message $message
        }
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
        # itemSelect: properties that Graph returns only when the request names them (reusable settings).
        $select = [string](Get-IbrObjectPropertyOrDefault $Type 'itemSelect' '')
        $query = @(if ($select) { '$select=' + $select }) + @(if ($expand) { '$expand=' + $expand })
        $suffix = if ($query.Count) { '?' + ($query -join '&') } else { '' }
        $body = Invoke-IbrGraphRequest -Method GET -Uri ((Get-IbrItemUri -EndpointPath $EndpointPath -Id $id) + $suffix) -Api ([string]$Type.api) -Step $step
        if ($null -eq $body) { throw "[$step] The item read returned no content." }
        foreach ($name in @(Get-IbrObjectPropertyOrDefault $Type 'requiredContent' @())) { if ($null -eq (Get-IbrObjectPropertyOrDefault $body $name $null)) { throw "[$step] Graph did not return $name, the content of the object: it is not saved." } }
    }
    else {
        $body = Copy-IbrJsonValue $ListItem
    }
    $item = New-IbrExportItem -Type $Type -Body $body

    foreach ($child in @($Type.children)) {
        try {
            $values = @(Get-IbrGraphCollection -Uri (Get-IbrItemUri -EndpointPath $EndpointPath -Id $id -Suffix ([string]$child.path)) -Api ([string]$Type.api) -Step ("{0} {1}" -f $step, $child.name))
            # Next level of a child collection (perItem): one GET per child value, because Graph refuses a
            # nested $expand on a child collection (definitionValues -> presentationValues with presentation).
            $childBase = ([string]$child.path).Split('?')[0]
            foreach ($perItem in @(Get-IbrObjectPropertyOrDefault $child 'perItem' @())) {
                foreach ($value in @($values | Where-Object { $null -ne $_ })) {
                    $valueId = Get-IbrPropertyText -InputObject $value -Path 'id'
                    if (-not $valueId) { throw "[$step] A value of the child $($child.name) has no id: its $($perItem.name) cannot be read." }
                    $suffix = '{0}/{1}/{2}' -f $childBase, $valueId, [string]$perItem.path
                    $nested = @(Get-IbrGraphCollection -Uri (Get-IbrItemUri -EndpointPath $EndpointPath -Id $id -Suffix $suffix) -Api ([string]$Type.api) -Step ("{0} {1} {2}" -f $step, $child.name, $perItem.name))
                    $value | Add-Member -NotePropertyName ([string]$perItem.name) -NotePropertyValue @($nested) -Force
                }
            }
            $item.Body | Add-Member -NotePropertyName ([string]$child.name) -NotePropertyValue @($values) -Force
        }
        catch {
            if ([bool](Get-IbrObjectPropertyOrDefault $child 'optional' $false)) { Add-IbrExportWarning -Item $item -Message ("Optional child {0} not read: {1}" -f $child.name, $_.Exception.Message) }
            else { throw }
        }
    }

    if ($null -ne $Type.assignments) {
        $assignmentPath = [string]$Type.assignments.path
        if ([string](Get-IbrObjectPropertyOrDefault $Type.assignments 'read' 'path') -eq 'expand') {
            # The service has no GET route for the assignments segment (shell and custom attribute scripts,
            # global-run11 and cleanup12 reads): they are read with $expand on the item. A truncated
            # expansion is refused, never taken as the full list.
            $expanded = Invoke-IbrGraphRequest -Method GET -Uri ((Get-IbrItemUri -EndpointPath $EndpointPath -Id $id) + '?$expand=' + $assignmentPath) -Api ([string]$Type.api) -Step ("{0} assignments" -f $step)
            if ($null -eq $expanded -or $null -eq $expanded.PSObject.Properties[$assignmentPath]) { throw "[$step assignments] The item read returned no $assignmentPath expansion." }
            if ($expanded.PSObject.Properties[$assignmentPath + '@odata.nextLink']) { throw "[$step assignments] The $assignmentPath expansion is paged; the full list cannot be read this way." }
            $item.Assignments = @($expanded.$assignmentPath | Where-Object { $null -ne $_ })
        }
        else {
            $item.Assignments = @(Get-IbrGraphCollection -Uri (Get-IbrItemUri -EndpointPath $EndpointPath -Id $id -Suffix $assignmentPath) -Api ([string]$Type.api) -Step ("{0} assignments" -f $step))
        }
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

function Test-IbrBackupEnvelope {
    <#
    .SYNOPSIS
        Checks that the content of an object file has the shape every later step relies on; returns
        the list of problems (empty when usable). The hash of a file says that it did not change,
        not that it can be used. When this list is not empty the content must not be used at all:
        without its references, flags or assignments file name, an object could be restored with ids
        of the source tenant or without its assignments, and nothing would say it.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][AllowNull()]$Envelope)

    if ($Envelope -isnot [Management.Automation.PSCustomObject]) { return [string[]]@('The file does not hold an object of a backup.') }
    $problems = [Collections.Generic.List[string]]::new()
    # Read without a function: PowerShell would turn a returned list of one element into that element.
    $metaProperty = $Envelope.PSObject.Properties['ibr']
    $meta = if ($null -ne $metaProperty -and $metaProperty.Value -is [Management.Automation.PSCustomObject]) { $metaProperty.Value } else { $null }
    if ($meta -isnot [Management.Automation.PSCustomObject]) { $problems.Add('Missing or invalid ibr metadata.') }
    else {
        $sourceId = $meta.PSObject.Properties['sourceId']
        if ($null -eq $sourceId -or $sourceId.Value -isnot [string] -or [string]::IsNullOrWhiteSpace($sourceId.Value)) { $problems.Add('Missing or invalid identity: ibr.sourceId.') }
        foreach ($name in @('references', 'flags', 'secretsNotExported')) {
            $property = $meta.PSObject.Properties[$name]
            if ($null -eq $property -or $property.Value -isnot [Collections.IList]) { $problems.Add("Missing or invalid list: ibr.$name.") }
        }
        $references = $meta.PSObject.Properties['references']
        if ($null -ne $references -and $references.Value -is [Collections.IList]) {
            foreach ($reference in $references.Value) {
                $valid = $reference -is [Management.Automation.PSCustomObject]
                if ($valid) { foreach ($name in 'kind', 'path', 'id') { $property = $reference.PSObject.Properties[$name]; if ($null -eq $property -or [string]$property.Value -eq '') { $valid = $false; break } } }
                if (-not $valid) { $problems.Add('Invalid entry in ibr.references.'); break }
            }
        }
        $assignmentsFile = $meta.PSObject.Properties['assignmentsFile']
        if ($null -eq $assignmentsFile -or $assignmentsFile.Value -isnot [string]) { $problems.Add('Missing or invalid name: ibr.assignmentsFile.') }
    }
    $object = $Envelope.PSObject.Properties['object']
    if ($null -eq $object -or $object.Value -isnot [Management.Automation.PSCustomObject]) { $problems.Add('Missing or invalid object.') }
    return [string[]]$problems.ToArray()
}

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
    if ($null -ne $meta) {
        $typeKey = Get-IbrPropertyText -InputObject $meta -Path 'typeKey'
        if (-not $typeKey) { $problems.Add('Missing type key: ibr.typeKey.') }
        elseif ($typeKey -ne [string]$Type.key) { $problems.Add(("Type key {0} does not match {1}." -f $typeKey, $Type.key)) }
    }
    try { Assert-IbrTypeEndpoint -Type $Type -Endpoint (Get-IbrPropertyText -InputObject $Envelope -Path 'ibr.endpoint') } catch { $problems.Add($_.Exception.Message) }
    if (-not (Get-IbrPropertyText -InputObject $object -Path 'id')) { $problems.Add('Object has no id.') }
    foreach ($name in @(Get-IbrObjectPropertyOrDefault $Type 'requiredContent' @())) { if ($null -eq (Get-IbrObjectPropertyOrDefault $object $name $null)) { $problems.Add("The content of the object is missing: $name.") } }
    # Collections the backup reads apart (settings, definition values, translations, relationships): always written, as a
    # list. Only an optional one can be absent: the backup could not read it and holds a warning.
    foreach ($child in @($Type.children)) {
        $name = [string]$child.name
        $settings = $name -eq 'settings' -and [string]$Type.adapter -eq 'SettingsCatalog'
        $property = $object.PSObject.Properties[$name]
        if ($null -eq $property -and [bool](Get-IbrObjectPropertyOrDefault $child 'optional' $false)) { continue }
        $valid = $null -ne $property -and $property.Value -is [Collections.IList]
        if ($valid) {
            foreach ($entry in $property.Value) {
                if ($entry -isnot [Management.Automation.PSCustomObject]) { $valid = $false; break }
                if ($settings) {
                    $instance = $entry.PSObject.Properties['settingInstance']
                    $definition = if ($null -ne $instance -and $instance.Value -is [Management.Automation.PSCustomObject]) { $instance.Value.PSObject.Properties['settingDefinitionId'] } else { $null }
                    if ($null -eq $definition -or [string]$definition.Value -eq '') { $valid = $false; break }
                }
            }
        }
        if (-not $valid) { $problems.Add("The list '$name' of the object is missing or invalid.") }
    }
    # Keys that only some objects of the type have (platform of an enrollment restriction): compared when present, never required.
    $optionalKeys = @(Get-IbrObjectPropertyOrDefault $Type 'matchKeyOptional' @())
    $missingKeys = @(foreach ($key in @($Type.matchKey | Where-Object { $_ -notin $optionalKeys })) { if ($null -eq $object.PSObject.Properties[[string]$key] -and @(Get-IbrPathValue -InputObject $object -Path ([string]$key)).Count -eq 0) { $key } })
    # matchKeyMode AnyOf: platform-specific keys (bundleId or packageId), one present is enough.
    $anyOf = [string](Get-IbrObjectPropertyOrDefault $Type 'matchKeyMode' 'AllOf') -eq 'AnyOf'
    if (-not $anyOf -or $missingKeys.Count -eq @($Type.matchKey).Count) {
        foreach ($key in $missingKeys) { $problems.Add("Match key property '$key' is missing.") }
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

#region Restore side

function Get-IbrRestoreSpec {
    <#
    .SYNOPSIS
        Returns the restore block of a catalog type, or $null for export-only types.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Type)
    return (Get-IbrObjectPropertyOrDefault $Type 'restore' $null)
}

function Get-IbrRestoreIgnorePath {
    <#
    .SYNOPSIS
        Paths ignored when an expected object is compared with the target: server-managed
        properties removed before writing and documented compare exclusions.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Type)
    $spec = Get-IbrRestoreSpec -Type $Type
    if ($null -eq $spec) { return [string[]]@() }
    # sideWritten: removed from the body but written by the adapter (targetApps, categories/$ref): still compared.
    $sideWritten = @(Get-IbrObjectPropertyOrDefault $spec 'sideWritten' @())
    $paths = @(Get-IbrObjectPropertyOrDefault $spec 'removeOnWrite' @()) + @(Get-IbrObjectPropertyOrDefault $spec 'removeOnUpdate' @()) | Where-Object { $_ -and $_ -notin $sideWritten }
    $paths = @($paths) + @(Get-IbrObjectPropertyOrDefault $spec 'compareIgnore' @())
    return [string[]]@($paths | Where-Object { $_ } | Select-Object -Unique)
}

function Remove-IbrWriteLinkProperty {
    param($Value)
    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return }
    if ($Value -is [Collections.IList]) { foreach ($element in $Value) { Remove-IbrWriteLinkProperty -Value $element }; return }
    foreach ($property in @($Value.PSObject.Properties)) {
        $isLink = $false
        foreach ($suffix in $script:IbrWriteLinkSuffixes) { if ($property.Name.EndsWith($suffix)) { $isLink = $true } }
        if ($isLink) { $Value.PSObject.Properties.Remove($property.Name); continue }
        Remove-IbrWriteLinkProperty -Value $property.Value
    }
}

function Get-IbrOmitWhenNullPath {
    <#
    .SYNOPSIS
        Top-level properties (catalog restore.omitWhenNull) that Intune returns null and refuses null in a
        write, for the Graph type of the object: left out of the body when their value is null, always sent
        otherwise. An object read from a typed collection can come without @odata.type (Windows app
        protection, test tenant 2026-12-23): the type is then the one its collection fixes.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [AllowNull()]$Object, [AllowEmptyString()][string]$EndpointPath = '')
    $spec = Get-IbrRestoreSpec -Type $Type
    if ($null -eq $spec -or $null -eq $Object) { return }
    $objectType = [string](Get-IbrObjectPropertyOrDefault $Object '@odata.type' '')
    if (-not $objectType -and $EndpointPath) {
        $segment = ($EndpointPath.Split('?')[0].TrimEnd('/') -split '/')[-1]
        if ($segment -match '^[A-Za-z0-9]+s$') { $objectType = '#microsoft.graph.' + $segment.Substring(0, $segment.Length - 1) }
    }
    foreach ($rule in @(Get-IbrObjectPropertyOrDefault $spec 'omitWhenNull' @())) {
        if ($null -eq $rule -or [string]$rule.odataType -ne $objectType) { continue }
        $property = $Object.PSObject.Properties[[string]$rule.path]
        if ($null -ne $property -and $null -eq $property.Value) { [string]$rule.path }
    }
}

function ConvertTo-IbrWriteBody {
    <#
    .SYNOPSIS
        Builds the request body for a create or an update from a mapped object: generated,
        server-managed and link properties removed, children kept only when the catalog
        sends them in the body.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$InputObject,
        [Parameter(Mandatory = $true)][psobject]$Type,
        [ValidateSet('Create', 'Update')][string]$Operation = 'Create',
        # Collection of the object: gives its Graph type when the object was read without @odata.type.
        [AllowEmptyString()][string]$EndpointPath = '',
        [string[]]$GlobalGeneratedProperties = @('id', 'createdDateTime', 'lastModifiedDateTime', 'version', '@odata.context')
    )

    $spec = Get-IbrRestoreSpec -Type $Type
    $body = Copy-IbrJsonValue $InputObject
    $remove = [Collections.Generic.List[string]]::new()
    foreach ($path in @($GlobalGeneratedProperties) + @($Type.generatedProperties)) { $remove.Add([string]$path) }
    if ($null -ne $spec) {
        # Generated for the other types, but part of the create request of this one (version of terms and conditions).
        if ($Operation -eq 'Create') { foreach ($path in @(Get-IbrObjectPropertyOrDefault $spec 'sendOnCreate' @())) { $null = $remove.Remove([string]$path) } }
        foreach ($path in @(Get-IbrObjectPropertyOrDefault $spec 'removeOnWrite' @())) { $remove.Add([string]$path) }
        if ($Operation -eq 'Update') {
            foreach ($path in @(Get-IbrObjectPropertyOrDefault $spec 'removeOnUpdate' @())) { $remove.Add([string]$path) }
            # Create-only properties of this object's Graph type: sent on create, never on update.
            foreach ($rule in @(Get-IbrCreateOnlyRule -Type $Type -Object $InputObject)) { $remove.Add([string]$rule.path) }
        }
    }
    foreach ($path in @(Get-IbrOmitWhenNullPath -Type $Type -Object $InputObject -EndpointPath $EndpointPath)) { $remove.Add([string]$path) }
    $bodyChildren = if ($null -ne $spec) { @(Get-IbrObjectPropertyOrDefault $spec 'bodyChildren' @()) } else { @() }
    foreach ($child in @($Type.children)) { if ([string]$child.name -notin $bodyChildren) { $remove.Add([string]$child.name) } }
    $remove.Add('assignments')
    Remove-IbrObjectProperty -InputObject $body -Path @($remove) -Confirm:$false
    Remove-IbrWriteLinkProperty -Value $body
    return $body
}

function Get-IbrCreateOnlyRule {
    <#
    .SYNOPSIS
        Create-only rules (catalog restore.createOnly) that apply to an object: properties Intune
        accepts on create but refuses in an update, for the object's @odata.type or settingDefinitionId (or every object).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Type, [AllowNull()]$Object)
    $spec = Get-IbrRestoreSpec -Type $Type
    if ($null -eq $spec -or $null -eq $Object) { return }
    $objectType = [string](Get-IbrObjectPropertyOrDefault $Object '@odata.type' '')
    foreach ($rule in @(Get-IbrObjectPropertyOrDefault $spec 'createOnly' @())) {
        if ($null -eq $rule) { continue }
        $ruleType = [string](Get-IbrObjectPropertyOrDefault $rule 'odataType' '')
        $ruleDefinition = [string](Get-IbrObjectPropertyOrDefault $rule 'settingDefinitionId' '')
        if ($ruleDefinition -and $ruleDefinition -ne [string](Get-IbrObjectPropertyOrDefault $Object 'settingDefinitionId' '')) { continue }
        if (-not $ruleType -or $ruleType -eq $objectType) { $rule }
    }
}

function Get-IbrLinkedChildSpec {
    <#
    .SYNOPSIS
        Children of a type that are objects of their own (catalog restore.linkedChildren): created
        after their parent in their own collection, with a link to it (assignments of a role).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Type)
    $spec = Get-IbrRestoreSpec -Type $Type
    if ($null -eq $spec) { return }
    return @(Get-IbrObjectPropertyOrDefault $spec 'linkedChildren' @() | Where-Object { $null -ne $_ })
}

function Get-IbrLinkedChild {
    # Values of a linked child in an object read from Graph or from a backup.
    param([AllowNull()]$Object, [Parameter(Mandatory = $true)][psobject]$ChildSpec)
    if ($null -eq $Object -or -not $Object.PSObject.Properties[[string]$ChildSpec.name]) { return }
    return @($Object.PSObject.Properties[[string]$ChildSpec.name].Value | Where-Object { $null -ne $_ })
}

function Set-IbrListOrder {
    <#
    .SYNOPSIS
        Sorts in place the lists whose order means nothing (catalog restore.unorderedLists), so that
        two objects with the same values in another order are equal.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Changes a copy in memory only.')]
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Type, [AllowNull()]$InputObject)
    if ($null -eq $InputObject) { return }
    foreach ($rule in @(Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $Type) 'unorderedLists' @() | Where-Object { $null -ne $_ })) {
        $property = $InputObject.PSObject.Properties[[string]$rule.name]
        if ($null -eq $property -or $null -eq $property.Value) { continue }
        $keys = [string[]]@($rule.key)
        $property.Value = @($property.Value | Where-Object { $null -ne $_ } | Sort-Object -Property { $entry = $_; ($keys | ForEach-Object { Get-IbrPropertyText $entry $_ }) -join '|' })
    }
}

function Resolve-IbrCreateOnlyDifference {
    <#
    .SYNOPSIS
        Before an update: finds create-only properties whose backup value differs from the target.
        The update cannot change them, so the expected object takes the target value (the update
        and its validation then leave them out) and a message says the object must be deleted and
        created again to apply the backup value. The tool never recreates the object itself.
        Returns the messages; changes Object in place.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [AllowNull()]$Object, [AllowNull()]$CurrentObject)
    $messages = [Collections.Generic.List[string]]::new()
    if ($null -eq $Object -or $null -eq $CurrentObject) { return [string[]]@() }
    foreach ($rule in @(Get-IbrCreateOnlyRule -Type $Type -Object $Object)) {
        $name = [string]$rule.path
        $wanted = $Object.PSObject.Properties[$name]
        if ($null -eq $wanted) { continue }
        $current = $CurrentObject.PSObject.Properties[$name]
        $currentValue = if ($null -ne $current) { $current.Value } else { $null }
        # Linked children have ids of their tenant: only what the tool writes is compared, in any order.
        $linked = @(Get-IbrLinkedChildSpec -Type $Type | Where-Object { [string]$_.name -eq $name }) | Select-Object -First 1
        $texts = foreach ($value in @(@{ v = $wanted.Value }, @{ v = $currentValue })) {
            $holder = [pscustomobject]@{ $name = Copy-IbrJsonValue $value.v }
            if ($null -ne $linked) {
                Remove-IbrObjectProperty -InputObject $holder -Path @(@('id', 'createdDateTime', 'lastModifiedDateTime') + @(Get-IbrObjectPropertyOrDefault $linked 'removeOnWrite' @()) | Select-Object -Unique | ForEach-Object { '{0}[].{1}' -f $name, $_ }) -Confirm:$false
                Set-IbrListOrder -Type $Type -InputObject $holder
            }
            ConvertTo-Json -InputObject (ConvertTo-IbrSortedValue -Value $holder) -Depth 30 -Compress
        }
        $same = $texts[0] -eq $texts[1]
        if ($same) { continue }
        $messages.Add(('{0} differs between the backup and the target and cannot be changed by an update ({1}). The target keeps its value; delete the object and create it again to apply the backup value. The tool never recreates it automatically.' -f $name, [string]$rule.reason))
        if ($null -ne $current) { $wanted.Value = Copy-IbrJsonValue $currentValue } else { $Object.PSObject.Properties.Remove($name) }
    }
    return [string[]]$messages.ToArray()
}

function Get-IbrTargetPath {
    param([psobject]$Type, [string]$EndpointPath)
    $spec = Get-IbrRestoreSpec -Type $Type
    $createPath = if ($null -ne $spec) { [string](Get-IbrObjectPropertyOrDefault $spec 'createPath' '') } else { '' }
    if ($createPath) { return $createPath }
    return $EndpointPath
}

function New-IbrChildWriteBody {
    param($Child, $ChildSpec, [ValidateSet('Create', 'Update')][string]$Operation = 'Create')
    $body = Copy-IbrJsonValue $Child
    $remove = @('id', 'createdDateTime', 'lastModifiedDateTime', '@odata.context') + @(Get-IbrObjectPropertyOrDefault $ChildSpec 'removeOnWrite' @())
    if ($Operation -eq 'Update') {
        $remove += @(Get-IbrObjectPropertyOrDefault $ChildSpec 'removeOnUpdate' @())
        # Intune refuses to take the default flag off a child (HTTP 400, test tenant, 2026-12-25): it does it itself
        # when another child becomes the default. The post-write validation still compares the flag.
        $flag = [string](Get-IbrObjectPropertyOrDefault $ChildSpec 'defaultFlag' '')
        if ($flag -and (Get-IbrPropertyText $body $flag) -ne 'True') { $remove += $flag }
    }
    Remove-IbrObjectProperty -InputObject $body -Path $remove -Confirm:$false
    Remove-IbrWriteLinkProperty -Value $body
    return $body
}

function Get-IbrChildWriteOrder {
    <#
    .SYNOPSIS
        The children in the order they are written: the default one first (child spec defaultFlag),
        the others in the order of the backup. Used by the preview and by the write.
    #>
    [CmdletBinding()]
    param([AllowNull()][AllowEmptyCollection()][object[]]$Child, [Parameter(Mandatory = $true)][psobject]$ChildSpec)
    $values = @($Child | Where-Object { $null -ne $_ })
    $flag = [string](Get-IbrObjectPropertyOrDefault $ChildSpec 'defaultFlag' '')
    if (-not $flag) { return $values }
    return @(@($values | Where-Object { (Get-IbrPropertyText $_ $flag) -eq 'True' }) + @($values | Where-Object { (Get-IbrPropertyText $_ $flag) -ne 'True' }))
}

function Test-IbrChildWriteNeeded {
    <#
    .SYNOPSIS
        True when a child of the backup (childrenAfterCreate) must be written over the child the
        target already holds: a property of its write body is missing or differs on the target.
        An identical child is not written again (no PATCH without a change).
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)]$Child, [Parameter(Mandatory = $true)][psobject]$ChildSpec, [AllowNull()]$Current)
    if ($null -eq $Current) { return $true }
    $body = New-IbrChildWriteBody -Child $Child -ChildSpec $ChildSpec -Operation Update
    foreach ($property in @($body.PSObject.Properties)) {
        $actual = $Current.PSObject.Properties[$property.Name]
        if ($null -eq $actual) { return $true }
        $expectedText = ConvertTo-Json -InputObject $property.Value -Depth 30 -Compress
        $actualText = ConvertTo-Json -InputObject $actual.Value -Depth 30 -Compress
        if ($expectedText -cne $actualText) { return $true }
    }
    return $false
}

function Invoke-IbrChildrenWrite {
    param([psobject]$Type, $Object, [string]$Path, [string]$TargetId, [ValidateSet('Create', 'Update')][string]$Operation, [string]$Step)

    $spec = Get-IbrRestoreSpec -Type $Type
    foreach ($childSpec in @(Get-IbrObjectPropertyOrDefault $spec 'childrenAfterCreate' @())) {
        $values = @(Get-IbrPathValue -InputObject $Object -Path ([string]$childSpec.name + '[]') | ForEach-Object Value)
        if ($values.Count -eq 0) { continue }
        $childUri = Get-IbrItemUri -EndpointPath $Path -Id $TargetId -Suffix ([string]$childSpec.path)
        $matchKey = [string](Get-IbrObjectPropertyOrDefault $childSpec 'matchKey' '')
        $existing = @()
        if ($Operation -eq 'Update' -and $matchKey) { $existing = @(Get-IbrGraphCollection -Uri $childUri -Api ([string]$Type.api) -Step ("{0} {1}" -f $Step, $childSpec.name)) }
        foreach ($value in @(Get-IbrChildWriteOrder -Child $values -ChildSpec $childSpec)) {
            $current = $null
            if ($matchKey) { $current = @($existing | Where-Object { (Get-IbrPropertyText $_ $matchKey) -eq (Get-IbrPropertyText $value $matchKey) }) | Select-Object -First 1 }
            if ($null -ne $current) {
                if (-not (Test-IbrChildWriteNeeded -Child $value -ChildSpec $childSpec -Current $current)) { continue }
                $body = New-IbrChildWriteBody -Child $value -ChildSpec $childSpec -Operation Update
                [void](Invoke-IbrGraphRequest -Method PATCH -Uri ('{0}/{1}' -f $childUri, [Uri]::EscapeDataString([string]$current.id)) -Api ([string]$Type.api) -Body $body -Step ("{0} {1}" -f $Step, $childSpec.name))
            }
            else {
                $body = New-IbrChildWriteBody -Child $value -ChildSpec $childSpec
                [void](Invoke-IbrGraphRequest -Method POST -Uri $childUri -Api ([string]$Type.api) -Body $body -Step ("{0} {1}" -f $Step, $childSpec.name))
            }
        }
    }
}

function New-IbrLinkedChildObject {
    <#
    .SYNOPSIS
        Creates the linked children of an object just created (assignments of a role), with the ids
        of the target. The id of each one is added to Context.LinkedIds as soon as Graph gives it:
        the rollback removes these children and no other one.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Called by New-IbrTargetObject after its own confirmation.')]
    param([Parameter(Mandatory = $true)][psobject]$Type, [AllowNull()]$Object, [Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][string]$TargetId, [Parameter(Mandatory = $true)][hashtable]$Context, [string]$Step = '')
    if (-not $Context.ContainsKey('LinkedIds')) { $Context.LinkedIds = [Collections.Generic.List[string]]::new() }
    foreach ($childSpec in @(Get-IbrLinkedChildSpec -Type $Type)) {
        foreach ($child in @(Get-IbrLinkedChild -Object $Object -ChildSpec $childSpec)) {
            $body = Copy-IbrJsonValue $child
            Remove-IbrObjectProperty -InputObject $body -Path @(@('id', 'createdDateTime', 'lastModifiedDateTime') + @(Get-IbrObjectPropertyOrDefault $childSpec 'removeOnWrite' @()) | Select-Object -Unique) -Confirm:$false
            Remove-IbrWriteLinkProperty -Value $body
            $body | Add-Member -NotePropertyName ([string]$childSpec.parentProperty + '@odata.bind') -NotePropertyValue ("https://graph.microsoft.com/{0}{1}('{2}')" -f [string]$Type.api, $Path, $TargetId) -Force
            $created = Invoke-IbrGraphRequest -Method POST -Uri ([string]$childSpec.path) -Api ([string]$Type.api) -Body $body -Step ('{0} {1}' -f $Step, $childSpec.name)
            $childId = Get-IbrPropertyText $created 'id'
            if (-not $childId) { throw ('[{0} {1}] Graph returned no id for the created object.' -f $Step, $childSpec.name) }
            $Context.LinkedIds.Add($childId)
        }
    }
}

function Get-IbrCreatedLinkedChild {
    <#
    .SYNOPSIS
        Addresses of the linked children that the rollback of a creation removes before the object:
        only the ones the journal recorded (linkedIds). Throws when the object holds any other one:
        the rollback then writes nothing.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [AllowNull()]$Body, [AllowEmptyCollection()][string[]]$KnownId = @())
    $paths = [Collections.Generic.List[string]]::new()
    foreach ($childSpec in @(Get-IbrLinkedChildSpec -Type $Type)) {
        foreach ($child in @(Get-IbrLinkedChild -Object $Body -ChildSpec $childSpec)) {
            $id = Get-IbrPropertyText $child 'id'
            if (-not $id -or $id -notin $KnownId) { throw ("The object holds a value of {0} not made by this restore, or that its journal does not record ('{1}'). The object is kept. Check it, remove it by hand, then run the rollback again." -f $childSpec.name, (Get-IbrObjectDisplayName $child)) }
            $paths.Add(('{0}/{1}' -f [string]$childSpec.path, [Uri]::EscapeDataString($id)))
        }
    }
    return $paths.ToArray()
}

function Get-IbrAssignSuffix {
    # Last segment of the action that writes the assignments: assign, or the one the catalog names (update for a policy set).
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$Type)
    $assign = Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $Type) 'assign' $null
    if ($null -eq $assign) { return 'assign' }
    return [string](Get-IbrObjectPropertyOrDefault $assign 'action' 'assign')
}

function Invoke-IbrAdapterHook {
    <#
    .SYNOPSIS
        Runs a hook of the type's adapter when it exists; returns its output.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][string]$Hook, [object[]]$Arguments = @())
    $adapter = Get-IbrAdapter -Name ([string]$Type.adapter)
    if (-not $adapter.Hooks.ContainsKey($Hook)) { return $null }
    return (& $adapter.Hooks[$Hook] @Arguments)
}

function Test-IbrAdapterHook {
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][string]$Hook)
    return (Get-IbrAdapter -Name ([string]$Type.adapter)).Hooks.ContainsKey($Hook)
}

function New-IbrTargetObject {
    <#
    .SYNOPSIS
        Creates an object in the target from a write body; writes children and sub-resources.
        Returns the created object (with its new id).
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][psobject]$Type,
        [Parameter(Mandatory = $true)]$Body,
        [Parameter(Mandatory = $true)]$Envelope,
        [Parameter(Mandatory = $true)][string]$EndpointPath,
        [Parameter(Mandatory = $true)][hashtable]$Context
    )

    $path = Get-IbrTargetPath -Type $Type -EndpointPath $EndpointPath
    $step = 'Create {0} {1}' -f $Type.key, (Get-IbrObjectDisplayName $Body)
    $Context.EndpointPath = $path
    $Context.Operation = 'Create'
    if (-not $PSCmdlet.ShouldProcess($path, 'Create object')) { return $null }
    $created = if (Test-IbrAdapterHook -Type $Type -Hook 'CreateOverride') {
        Invoke-IbrAdapterHook -Type $Type -Hook 'CreateOverride' -Arguments @($Body, $Envelope, $Type, $Context)
    }
    else {
        Invoke-IbrGraphRequest -Method POST -Uri $path -Api ([string]$Type.api) -Body $Body -Step $step
    }
    $id = Get-IbrPropertyText $created 'id'
    if (-not $id) { throw "[$step] Graph returned no id for the created object." }
    $Context.TargetId = $id
    try {
        Invoke-IbrChildrenWrite -Type $Type -Object $Envelope.object -Path $path -TargetId $id -Operation Create -Step $step
        New-IbrLinkedChildObject -Type $Type -Object $(if ($null -ne $Context['Object']) { $Context.Object } else { $Envelope.object }) -Path $path -TargetId $id -Context $Context -Step $step
        [void](Invoke-IbrAdapterHook -Type $Type -Hook 'AfterWrite' -Arguments @($Body, $Envelope, $Type, $Context))
    }
    catch {
        # The object exists: a later write of the creation (children, sub-resources, priority) failed. The id
        # travels with the error, so the journal records the creation as done and its rollback can delete it.
        $_.Exception.Data['IbrCreatedTargetId'] = $id
        throw
    }
    return $created
}

function Update-IbrTargetObject {
    <#
    .SYNOPSIS
        Updates an existing target object (PATCH or PUT from the catalog, or the adapter override).
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][psobject]$Type,
        [Parameter(Mandatory = $true)]$Body,
        [Parameter(Mandatory = $true)]$Envelope,
        [Parameter(Mandatory = $true)][string]$EndpointPath,
        [Parameter(Mandatory = $true)][string]$TargetId,
        [Parameter(Mandatory = $true)][hashtable]$Context
    )

    $spec = Get-IbrRestoreSpec -Type $Type
    $method = if ($null -ne $spec) { [string]$spec.update } else { 'None' }
    $path = Get-IbrTargetPath -Type $Type -EndpointPath $EndpointPath
    $step = 'Update {0} {1}' -f $Type.key, $TargetId
    $Context.EndpointPath = $path
    $Context.Operation = 'Update'
    $Context.TargetId = $TargetId
    if (-not $PSCmdlet.ShouldProcess($TargetId, 'Update object')) { return }
    if ($method -eq 'Adapter' -or (Test-IbrAdapterHook -Type $Type -Hook 'UpdateOverride')) {
        [void](Invoke-IbrAdapterHook -Type $Type -Hook 'UpdateOverride' -Arguments @($Body, $Envelope, $Type, $Context))
    }
    elseif ($method -in @('PATCH', 'PUT')) {
        [void](Invoke-IbrGraphRequest -Method $method -Uri (Get-IbrItemUri -EndpointPath $path -Id $TargetId) -Api ([string]$Type.api) -Body $Body -Step $step)
    }
    else { throw "[$step] The catalog does not allow updates of $($Type.key)." }
    Invoke-IbrChildrenWrite -Type $Type -Object $Envelope.object -Path $path -TargetId $TargetId -Operation Update -Step $step
    [void](Invoke-IbrAdapterHook -Type $Type -Hook 'AfterWrite' -Arguments @($Body, $Envelope, $Type, $Context))
}

function ConvertTo-IbrAssignmentWriteBody {
    <#
    .SYNOPSIS
        Cleans assignments for writing: ids, source information and links removed; the catalog
        assignment @odata.type is added when Graph requires it. Empty settings become null: Intune
        returns {} for the uninstall intent of an app and answers HTTP 500 when it is sent back
        (test tenant, rr-edge, 2026-12-23), but accepts null.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Assignment, [Parameter(Mandatory = $true)][psobject]$Type)
    $spec = Get-IbrRestoreSpec -Type $Type
    $assign = if ($null -ne $spec) { Get-IbrObjectPropertyOrDefault $spec 'assign' $null } else { $null }
    $odataType = if ($null -ne $assign) { [string](Get-IbrObjectPropertyOrDefault $assign 'odataType' '') } else { '' }
    # Company portal profiles: a target without filter is sent without filter values.
    $omitFilter = $null -ne $assign -and [bool](Get-IbrObjectPropertyOrDefault $assign 'omitEmptyFilter' $false)
    $result = [Collections.Generic.List[object]]::new()
    foreach ($entry in $Assignment) {
        if ($null -eq $entry) { continue }
        $copy = Copy-IbrJsonValue $entry
        Remove-IbrObjectProperty -InputObject $copy -Path @('id', 'source', 'sourceId', '@odata.context', 'target.targetType', 'target.entraObjectId') -Confirm:$false
        Remove-IbrWriteLinkProperty -Value $copy
        if ($omitFilter -and $copy.PSObject.Properties['target'] -and -not (Get-IbrPropertyText $copy.target 'deviceAndAppManagementAssignmentFilterId')) {
            Remove-IbrObjectProperty -InputObject $copy -Path @('target.deviceAndAppManagementAssignmentFilterId', 'target.deviceAndAppManagementAssignmentFilterType') -Confirm:$false
        }
        $settings = $copy.PSObject.Properties['settings']
        if ($null -ne $settings -and $settings.Value -is [Management.Automation.PSCustomObject] -and @($settings.Value.PSObject.Properties).Count -eq 0) { $settings.Value = $null }
        if ($odataType -and -not $copy.PSObject.Properties['@odata.type']) { $copy | Add-Member -NotePropertyName '@odata.type' -NotePropertyValue $odataType }
        $result.Add($copy)
    }
    return $result.ToArray()
}

function Get-IbrRefusedAssignmentTarget {
    <#
    .SYNOPSIS
        Returns the reasons why assignments cannot be written for a type (catalog
        restore.assign.refusedTargets); nothing when every target is accepted. A rule names a
        target type (odataType), or any target that carries an assignment filter (withFilter).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()][AllowEmptyCollection()][object[]]$Assignment, [Parameter(Mandatory = $true)][psobject]$Type)
    $spec = Get-IbrRestoreSpec -Type $Type
    $assign = if ($null -ne $spec) { Get-IbrObjectPropertyOrDefault $spec 'assign' $null } else { $null }
    if ($null -eq $assign) { return }
    foreach ($rule in @(Get-IbrObjectPropertyOrDefault $assign 'refusedTargets' @())) {
        if ([bool](Get-IbrObjectPropertyOrDefault $rule 'withFilter' $false)) {
            # An empty or all-zero filter id, or the filter type none, means no filter.
            $found = @($Assignment | Where-Object {
                    $filterId = Get-IbrPropertyText $_ 'target.deviceAndAppManagementAssignmentFilterId'
                    $null -ne $_ -and $filterId -and $filterId -ne '00000000-0000-0000-0000-000000000000' -and (Get-IbrPropertyText $_ 'target.deviceAndAppManagementAssignmentFilterType') -ne 'none'
                })
            $label = 'with an assignment filter'
        }
        else {
            $found = @($Assignment | Where-Object { $null -ne $_ -and (Get-IbrPropertyText $_ 'target.@odata.type') -eq [string]$rule.odataType })
            $label = 'of type ' + ([string]$rule.odataType -replace '^#microsoft\.graph\.', '')
        }
        if ($found.Count -gt 0) { '{0} assignment(s) {1} refused: {2}.' -f $found.Count, $label, [string]$rule.reason }
    }
}

function Set-IbrTargetAssignment {
    <#
    .SYNOPSIS
        Writes the final assignment list of a target object (already mapped and merged).
        Action types replace the whole list; PerAssignment types add missing ones and, when
        Replace is set, delete the ones not in the list.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][psobject]$Type,
        [Parameter(Mandatory = $true)][string]$EndpointPath,
        [Parameter(Mandatory = $true)][string]$TargetId,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Assignment,
        [AllowEmptyCollection()][object[]]$CurrentAssignment = @(),
        [scriptblock]$KeyOf = { param($a) ConvertTo-Json -InputObject $a.target -Compress -Depth 20 }
    )

    $spec = Get-IbrRestoreSpec -Type $Type
    $assign = if ($null -ne $spec) { Get-IbrObjectPropertyOrDefault $spec 'assign' $null } else { $null }
    if ($null -eq $assign) { throw "[$($Type.key)] The catalog defines no assignment write for this type." }
    $path = Get-IbrTargetPath -Type $Type -EndpointPath $EndpointPath
    $step = 'Assign {0} {1}' -f $Type.key, $TargetId
    $clean = @(ConvertTo-IbrAssignmentWriteBody -Assignment $Assignment -Type $Type)
    # Last guard for every caller (restore, resume, rollback); the plan already blocks these objects.
    $refused = @(Get-IbrRefusedAssignmentTarget -Assignment $clean -Type $Type)
    if ($refused.Count -gt 0) { throw ('[{0}] Assignments not sent: {1}' -f $Type.key, ($refused -join ' ')) }
    if (-not $PSCmdlet.ShouldProcess($TargetId, 'Set assignments')) { return }
    if ([string]$assign.method -eq 'Action') {
        $body = [pscustomobject]@{ ([string]$assign.bodyProperty) = $clean }
        [void](Invoke-IbrGraphRequest -Method POST -Uri (Get-IbrItemUri -EndpointPath $path -Id $TargetId -Suffix (Get-IbrAssignSuffix -Type $Type)) -Api ([string]$Type.api) -Body $body -Step $step)
        return
    }
    $collection = Get-IbrItemUri -EndpointPath $path -Id $TargetId -Suffix ([string]$assign.path)
    $currentKeys = @{}
    foreach ($entry in @($CurrentAssignment)) { if ($null -ne $entry) { $currentKeys[(& $KeyOf $entry)] = $entry } }
    $wantedKeys = @{}
    foreach ($entry in $clean) {
        $key = & $KeyOf $entry
        $wantedKeys[$key] = $true
        if (-not $currentKeys.ContainsKey($key)) { [void](Invoke-IbrGraphRequest -Method POST -Uri $collection -Api ([string]$Type.api) -Body $entry -Step $step) }
    }
    foreach ($key in @($currentKeys.Keys)) {
        if (-not $wantedKeys.ContainsKey($key)) {
            $id = Get-IbrPropertyText $currentKeys[$key] 'id'
            if ($id) { [void](Invoke-IbrGraphRequest -Method DELETE -Uri ('{0}/{1}' -f $collection, [Uri]::EscapeDataString($id)) -Api ([string]$Type.api) -Step $step) }
        }
    }
}

function Get-IbrTargetObjectState {
    <#
    .SYNOPSIS
        Reads a target object the same way the backup does (item read, children, assignments).
        Returns the export item, or $null when the object does not exist (HTTP 404, or HTTP 400
        ResourceNotFound on the GET of this id). Any other error is thrown.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Type,
        [Parameter(Mandatory = $true)][string]$EndpointPath,
        [Parameter(Mandatory = $true)][string]$TargetId
    )

    $path = Get-IbrTargetPath -Type $Type -EndpointPath $EndpointPath
    try {
        $listItem = if ([bool]$Type.itemRead) { [pscustomobject]@{ id = $TargetId } } else { Invoke-IbrGraphRequest -Method GET -Uri (Get-IbrItemUri -EndpointPath $path -Id $TargetId) -Api ([string]$Type.api) -Step ('Read {0} {1}' -f $Type.key, $TargetId) }
        if ($null -eq $listItem) { return $null }
        return (Export-IbrItem -Type $Type -ListItem $listItem -EndpointPath $path)
    }
    catch {
        # HTTP 404, or HTTP 400 ResourceNotFound on the GET of this id (Intune, just after a delete).
        if (Test-IbrGraphObjectNotFound -ErrorRecord $_ -Id $TargetId) { return $null }
        throw
    }
}

function Remove-IbrTargetAssignment {
    <#
    .SYNOPSIS
        Deletes one assignment of a target object, for the types that write them one by one.
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][string]$EndpointPath, [Parameter(Mandatory = $true)][string]$TargetId, [Parameter(Mandatory = $true)][string]$AssignmentId)
    $assign = Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $Type) 'assign' $null
    if ($null -eq $assign -or [string]$assign.method -ne 'PerAssignment') { throw "[$($Type.key)] The assignments of this type are not written one by one." }
    $collection = Get-IbrItemUri -EndpointPath (Get-IbrTargetPath -Type $Type -EndpointPath $EndpointPath) -Id $TargetId -Suffix ([string]$assign.path)
    if ($PSCmdlet.ShouldProcess("$TargetId $AssignmentId", 'Delete assignment made by the restore run')) {
        [void](Invoke-IbrGraphRequest -Method DELETE -Uri ('{0}/{1}' -f $collection, [Uri]::EscapeDataString($AssignmentId)) -Api ([string]$Type.api) -Step ('Unassign {0} {1}' -f $Type.key, $TargetId))
    }
}

function Remove-IbrTargetObject {
    <#
    .SYNOPSIS
        Deletes a target object (rollback of an object created by a run, after confirmation).
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][string]$EndpointPath, [Parameter(Mandatory = $true)][string]$TargetId)
    $path = Get-IbrTargetPath -Type $Type -EndpointPath $EndpointPath
    if ($PSCmdlet.ShouldProcess($TargetId, 'Delete object created by the restore run')) {
        [void](Invoke-IbrGraphRequest -Method DELETE -Uri (Get-IbrItemUri -EndpointPath $path -Id $TargetId) -Api ([string]$Type.api) -Step ('Delete {0} {1}' -f $Type.key, $TargetId))
    }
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
        'SmartM365.IntuneBackupRecovery.Adapter.AppConfiguration.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.Roles.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.PolicySet.ps1',
        'SmartM365.IntuneBackupRecovery.Adapter.CompanyPortal.ps1'
    )) {
    . (Join-Path -Path $PSScriptRoot -ChildPath $adapterFile)
}

Export-ModuleMember -Function @(
    'Register-IbrAdapter', 'Get-IbrAdapterName', 'Get-IbrAdapter', 'Export-IbrItem',
    'Test-IbrBackupEnvelope', 'Test-IbrBackupItem', 'ConvertTo-IbrComparable', 'Update-IbrSettingReference', 'Set-IbrAddressGroupId',
    'Get-IbrLinkedChildSpec', 'Get-IbrLinkedChild', 'Get-IbrCreatedLinkedChild', 'Set-IbrListOrder', 'Get-IbrAssignSuffix',
    'Get-IbrItemUri', 'Get-IbrRestoreSpec', 'Get-IbrRestoreIgnorePath', 'ConvertTo-IbrWriteBody', 'Get-IbrOmitWhenNullPath', 'Get-IbrCreateOnlyRule', 'Resolve-IbrCreateOnlyDifference', 'Invoke-IbrAdapterHook', 'Test-IbrAdapterHook',
    'New-IbrTargetObject', 'Update-IbrTargetObject', 'ConvertTo-IbrAssignmentWriteBody', 'Get-IbrRefusedAssignmentTarget', 'Set-IbrTargetAssignment',
    'Get-IbrTargetObjectState', 'Remove-IbrTargetAssignment', 'Remove-IbrTargetObject', 'Get-IbrObjectPropertyOrDefault', 'Get-IbrChildWriteOrder', 'Test-IbrChildWriteNeeded'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBdf4H4aM6ZHYsL
# P15oVOE66SuCimIfsN7iRu6a0NY8GqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILHe7/Rzkscbdw+KBQ3UcGra4TxkOXWN7le681tar0sqMA0GCSqG
# SIb3DQEBAQUABIIBgIb9AOrady0FvFZbnPg11KYLNPe8VBUCplnsh8dzLDRq+CQq
# 6/a/W4FiXRoX/LVEEWKd9cGFg+yf2htZWT0cVrQU7ePjzZOc+vjK3+fXpThPsYrE
# omSD5fsewTI/AnqgrDbugCv2JVlsg8UaBbKLyrkGB1z24w6gjbkimzshEFNkMVJJ
# xPjQ2gJzuDh81/YG0uvBp3DIr11B9GuRh6RkpSmL1nKsQRzWEh0UHnLZUAxJ0wcO
# TK75lm1ltCD1l8JNSrtmECSBPPlcn/+AfYL3ORXaH0kdoRc+GnuTeJlrTnOH/gIe
# zvKDpv49htV0pyIUysjEJALGUc1whY0iHrhcSfz40Zb5uK6/os8B8zOJLct6lDib
# gjl0tsAqnwg9z6nLWbgf2x+QM8k+FoBobsOwo+xSpOzRl733jQOBPcQi0pT3Tl4T
# GGDC9wJdB20AZUHWsjl3l7x5Vs7ZzP8pv25foBSjMsyQ2+4HB+Kj+RAyW2+I3eDK
# TkJ8rn+NK23533jfUaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjUxOTU0
# NThaMC8GCSqGSIb3DQEJBDEiBCDjP71eSgY/XMeAU/46qf0UeRJUUILFm7nTO7y7
# S7IEIDANBgkqhkiG9w0BAQEFAASCAgAl6GhVtRbHXsK8qjLqji5jR/6wHY7NHIxw
# Er7SNt2Wa9BgaXe/USQg51BNbogc1kvzAbkRlcFRXVXlzx1psQnexpB3KBk1G/J4
# mmEDHYwOSfIdAz1OaIjqCMaObWFZQ3QW4jKj6KTxW3SnasPATJ+K3zkSz5E2/3E4
# Z9LCr6ML32eqWqSR630gzdXQF4LxaFpo+pPC+quyAWx+7Nvixa+kri5mOJCXrwD6
# XLRvK/EhWeXK9krzs4duKJ7djBm0wBx01s513XY6ShjIoW+YHXdak74Hhs605K2G
# rnCXzCu0pQf1zmkB03etpENlEjRzJr6Uiaj4yuH1JT48b4ePmwTDJlk747m5kPrD
# w+FCCkn/UxEYoyMK91Aaax50RhT51MUMpcV6eWnPJ7/My7SA/wER/4c/DTiPx9PN
# BDCGL5q7ARKUsYkWQqEf6MN3kNwsmaj0YExmMIJ2EGNATKss7gicX+kDQdiPSUD2
# 1H8HCdu4v5oR+acDbRSsUZh+qJIW5Lar+gxGarr4+yqamKLdlGOZzo3FIapJtxAI
# 9h1QimxWN9H+V62OeVcepRwF5G/wYhCTnWPrPWQZywzRPUi3COfjj8uFRr9cjnGJ
# l2JE9QPIsPBH0CZ8zb0f/1z4B29AcS0OB5My5idGaqC1cvajslJ8CsyLdnu1Gvil
# kE3bL4TDSw==
# SIG # End signature block
