#Requires -Version 7.5
<#
.SYNOPSIS
    Texts and rows shown by the backup viewer: filters, sheet of an object, health of a backup.

.DESCRIPTION
    Dot-sourced by the viewer, after Gui.Masking.ps1, Viewer.Menu.ps1 and Viewer.Data.ps1. Works on
    the backup returned by Open-IbrViewerBackup, which has no secret value. Every value of an object
    goes through Get-IbrGuiDisplayObject, so scripts and custom values stay hidden until
    "Show content" is asked for. Nothing here reads or writes a file.

.VERSION
    0.4.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

$script:IbrViewerJsonLimit = 200000
# Shown in Overview, Scope tags or Assignments, not repeated in the properties.
$script:IbrViewerSkippedProperty = @('id', 'displayName', 'name', 'description', '@odata.type', 'createdDateTime', 'lastModifiedDateTime', 'roleScopeTagIds', 'roleScopeTags', 'version', 'assignments')

function ConvertTo-IbrViewerLabel {
    <#
    .SYNOPSIS
        Readable label of a Graph property: runAsAccount gives "Run as account".
    #>
    param([AllowEmptyString()][string]$Name)
    $text = ($Name -replace '^@odata\.', 'odata ' -creplace '([a-z])(\d+)([A-Z])', '$1 $2 $3' -creplace '([a-z0-9])([A-Z])', '$1 $2' -creplace '([A-Z]+)([A-Z][a-z])', '$1 $2').Trim()
    if (-not $text) { return '' }
    $words = @($text -split ' ' | ForEach-Object { if ($_ -cmatch '^[A-Z0-9]{2,}$') { $_ } else { $_.ToLowerInvariant() } })
    $label = $words -join ' '
    return $label.Substring(0, 1).ToUpperInvariant() + $label.Substring(1)
}

function ConvertTo-IbrViewerText {
    <#
    .SYNOPSIS
        Readable text of a simple value: Yes/No, times, and scripts saved as base64.
    #>
    param([AllowNull()]$Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [bool]) { return $(if ($Value) { 'Yes' } else { 'No' }) }
    $text = [string]$Value
    if ($text -match '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}') { return (Format-IbrViewerTime -Time $text) }
    if ($text.Length -ge 24 -and $text.Length % 4 -eq 0 -and $text -cmatch '^[A-Za-z0-9+/]+={0,2}$') {
        try {
            $decoded = [Text.UTF8Encoding]::new($false, $true).GetString([Convert]::FromBase64String($text)).TrimStart([char]0xFEFF)
            if ($decoded -and $decoded -notmatch '[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFD]') { return $decoded }
        }
        catch { Write-Verbose 'Not a text in base64.' }
        if ($text.Length -gt 200) { return '(binary content, {0} characters in base64)' -f $text.Length }
    }
    return $text
}

function Add-IbrViewerPropertyRow {
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][Collections.Generic.List[object]]$Rows, [string]$Label, [string]$Path, [AllowNull()]$Value)
    if ($null -eq $Value -or ($Value -is [string] -and -not $Value)) { return }
    if ($Value -is [string] -or $Value -is [ValueType]) { $Rows.Add([pscustomobject]@{ Property = $Label; Value = (ConvertTo-IbrViewerText -Value $Value); Path = $Path }); return }
    if ($Value -is [Collections.IEnumerable]) {
        $items = @($Value)
        if ($items.Count -and @($items | Where-Object { $_ -isnot [string] -and $_ -isnot [ValueType] }).Count -eq 0) {
            $Rows.Add([pscustomobject]@{ Property = $Label; Value = (@($items | ForEach-Object { ConvertTo-IbrViewerText -Value $_ }) -join ', '); Path = $Path })
            return
        }
        for ($index = 0; $index -lt $items.Count; $index++) { Add-IbrViewerPropertyRow -Rows $Rows -Label $(if ($items.Count -gt 1) { '{0} {1}' -f $Label, ($index + 1) } else { $Label }) -Path ('{0}[{1}]' -f $Path, $index) -Value $items[$index] }
        return
    }
    # Settings Catalog: one line per setting, named by its definition.
    $instance = Get-IbrObjectPropertyOrDefault $Value 'settingInstance' $null
    if ($null -ne $instance) { Add-IbrViewerPropertyRow -Rows $Rows -Label '' -Path ($Path + '.settingInstance') -Value $instance; return }
    $definition = [string](Get-IbrObjectPropertyOrDefault $Value 'settingDefinitionId' '')
    if ($definition) {
        foreach ($property in $Value.PSObject.Properties) {
            if ($property.Name -notmatch '(SettingValue|SettingCollectionValue)$' -or $null -eq $property.Value) { continue }
            $entries = @($property.Value)
            for ($index = 0; $index -lt $entries.Count; $index++) {
                $entryPath = $Path + '.' + $property.Name + $(if ($property.Name -like '*CollectionValue') { '[{0}]' -f $index } else { '' })
                $setting = Get-IbrObjectPropertyOrDefault $entries[$index] 'value' $null
                if ($null -ne $setting) {
                    $text = ConvertTo-IbrViewerText -Value $setting
                    # A choice repeats the name of its setting: only the choice is kept.
                    if ($text.StartsWith($definition + '_', [StringComparison]::OrdinalIgnoreCase)) { $text = $text.Substring($definition.Length + 1) }
                    $Rows.Add([pscustomobject]@{ Property = $definition; Value = $text; Path = $entryPath + '.value' })
                }
                $children = @(Get-IbrObjectPropertyOrDefault $entries[$index] 'children' @())
                for ($child = 0; $child -lt $children.Count; $child++) { Add-IbrViewerPropertyRow -Rows $Rows -Label '' -Path ('{0}.children[{1}]' -f $entryPath, $child) -Value $children[$child] }
            }
        }
        return
    }
    foreach ($property in $Value.PSObject.Properties) {
        if ($property.Name -eq '@odata.type' -or (-not $Path -and $property.Name -in $script:IbrViewerSkippedProperty)) { continue }
        $name = ConvertTo-IbrViewerLabel -Name $property.Name
        Add-IbrViewerPropertyRow -Rows $Rows -Label $(if ($Label) { '{0} > {1}' -f $Label, $name } else { $name }) -Path $(if ($Path) { '{0}.{1}' -f $Path, $property.Name } else { $property.Name }) -Value $property.Value
    }
}

function Get-IbrViewerNameMap {
    <#
    .SYNOPSIS
        Names saved in the backup for the ids an object refers to. An id without a name is left out.
    #>
    param([AllowNull()]$Envelope, [AllowNull()]$References)
    $map = @{}
    if ($null -eq $Envelope) { return $map }
    foreach ($reference in @(Get-IbrObjectPropertyOrDefault $Envelope.ibr 'references' @() | Where-Object { $_ })) {
        $entry = Get-IbrObjectPropertyOrDefault (Get-IbrObjectPropertyOrDefault $References ([string]$reference.kind) $null) ([string]$reference.id) $null
        if ($null -ne $entry -and (Get-IbrObjectPropertyOrDefault $entry 'resolved' $false)) { $map[[string]$reference.id] = [string]$entry.displayName }
    }
    return $map
}

function ConvertTo-IbrViewerNamedText {
    <#
    .SYNOPSIS
        Replaces the known ids of a value by their names. A short id such as 1 is a scope tag only in
        a property of scope tags.
    #>
    param([AllowEmptyString()][string]$Text, [string]$Path = '', [Parameter(Mandatory = $true)][hashtable]$Name, [switch]$KeepId)
    if (-not $Name.Count -or -not $Text) { return $Text }
    $parts = foreach ($part in ($Text -split ', ')) {
        if ($Name.ContainsKey($part) -and ($part.Length -ge 32 -or $Path -match '(?i)scopeTag')) { if ($KeepId) { '{0} ({1})' -f $Name[$part], $part } else { $Name[$part] } } else { $part }
    }
    return @($parts) -join ', '
}

function Add-IbrViewerPermissionRow {
    # "Microsoft.Intune_MobileApps_Read" is the action Read on Mobile apps.
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][Collections.Generic.List[object]]$Rows, [string]$Label, [string]$Path, [AllowEmptyCollection()][object[]]$Action = @())
    $resources = [ordered]@{}
    foreach ($entry in @($Action | Where-Object { $_ } | Sort-Object -Unique)) {
        $resource = [string]$entry; $verb = 'Allowed'
        if ($entry -match '^Microsoft\.Intune[_/](.+)[_/]([^_/]+)$') { $resource = ConvertTo-IbrViewerLabel -Name $Matches[1]; $verb = ConvertTo-IbrViewerLabel -Name $Matches[2] }
        if (-not $resources.Contains($resource)) { $resources[$resource] = [Collections.Generic.List[string]]::new() }
        $resources[$resource].Add($verb)
    }
    foreach ($resource in $resources.Keys) { $Rows.Add([pscustomobject]@{ Property = ('{0} > {1}' -f $Label, $resource); Value = ($resources[$resource] -join ', '); Path = ('{0}.{1}' -f $Path, $resource) }) }
}

function Add-IbrViewerObjectRow {
    <#
    .SYNOPSIS
        Properties of an object. Roles and policy sets have their own, shorter, presentation.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][Collections.Generic.List[object]]$Rows, [AllowNull()]$Object)
    $kind = [string](Get-IbrObjectPropertyOrDefault $Object '@odata.type' '')
    $special = @()
    if ($kind -like '*RoleDefinition') { $special = @('permissions', 'rolePermissions', 'roleAssignments') }
    elseif (@(Get-IbrObjectPropertyOrDefault $Object 'items' @() | Where-Object { $null -ne $_ -and (Get-IbrObjectPropertyOrDefault $_ 'payloadId' '') }).Count) { $special = @('items') }
    if (-not $special.Count) { Add-IbrViewerPropertyRow -Rows $Rows -Label '' -Path '' -Value $Object; return }
    $plain = [ordered]@{}
    foreach ($property in $Object.PSObject.Properties) { if ($property.Name -notin $special) { $plain[$property.Name] = $property.Value } }
    Add-IbrViewerPropertyRow -Rows $Rows -Label '' -Path '' -Value ([pscustomobject]$plain)
    if ('items' -in $special) {
        foreach ($item in @($Object.items | Where-Object { $null -ne $_ })) {
            $name = [string](Get-IbrObjectPropertyOrDefault $item 'displayName' '')
            if (-not $name) { $name = [string](Get-IbrObjectPropertyOrDefault $item 'payloadId' '') }
            $itemType = ([string](Get-IbrObjectPropertyOrDefault $item 'itemType' (Get-IbrObjectPropertyOrDefault $item '@odata.type' ''))) -replace '^#?microsoft\.graph\.', ''
            $intent = [string](Get-IbrObjectPropertyOrDefault $item 'intent' '')
            $Rows.Add([pscustomobject]@{ Property = "Item > $name"; Value = (ConvertTo-IbrViewerLabel -Name $itemType) + $(if ($intent) { ', ' + $intent } else { '' }); Path = "items.$name" })
        }
        return
    }
    # Graph returns the permissions twice (permissions and rolePermissions), and each of them in two forms.
    $permissions = @(Get-IbrObjectPropertyOrDefault $Object 'rolePermissions' @() | Where-Object { $_ })
    if (-not $permissions.Count) { $permissions = @(Get-IbrObjectPropertyOrDefault $Object 'permissions' @() | Where-Object { $_ }) }
    $allowed = @(); $refused = @()
    foreach ($permission in $permissions) {
        $actions = @(Get-IbrObjectPropertyOrDefault $permission 'resourceActions' @() | Where-Object { $_ })
        foreach ($action in $actions) { $allowed += @(Get-IbrObjectPropertyOrDefault $action 'allowedResourceActions' @()); $refused += @(Get-IbrObjectPropertyOrDefault $action 'notAllowedResourceActions' @()) }
        if (-not $actions.Count) { $allowed += @(Get-IbrObjectPropertyOrDefault $permission 'actions' @()) }
    }
    Add-IbrViewerPermissionRow -Rows $Rows -Label 'Permission' -Path 'permission' -Action $allowed
    Add-IbrViewerPermissionRow -Rows $Rows -Label 'Not allowed' -Path 'notAllowed' -Action $refused
    foreach ($assignment in @(Get-IbrObjectPropertyOrDefault $Object 'roleAssignments' @() | Where-Object { $_ })) {
        $name = [string](Get-IbrObjectPropertyOrDefault $assignment 'displayName' '')
        $scope = @(Get-IbrObjectPropertyOrDefault $assignment 'scopeMembers' @() | Where-Object { $_ })
        if (-not $scope.Count) { $scope = @(Get-IbrObjectPropertyOrDefault $assignment 'resourceScopes' @() | Where-Object { $_ }) }
        $values = [ordered]@{
            'Description' = [string](Get-IbrObjectPropertyOrDefault $assignment 'description' '')
            'Members'     = @(Get-IbrObjectPropertyOrDefault $assignment 'members' @() | Where-Object { $_ } | Sort-Object) -join ', '
            'Scope'       = ConvertTo-IbrViewerLabel -Name ([string](Get-IbrObjectPropertyOrDefault $assignment 'scopeType' ''))
            'Scope groups' = @($scope | Sort-Object) -join ', '
            'Scope tags'  = @(Get-IbrObjectPropertyOrDefault $assignment 'roleScopeTagIds' @() | Where-Object { $null -ne $_ } | Sort-Object) -join ', '
        }
        foreach ($label in $values.Keys) { if ($values[$label]) { $Rows.Add([pscustomobject]@{ Property = ('Role assignment > {0} > {1}' -f $name, $label); Value = $values[$label]; Path = ('roleAssignment.{0}.{1}' -f $name, ($label -replace 'Scope tags', 'scopeTags')) }) } }
    }
}

function Get-IbrViewerPathLabel {
    <#
    .SYNOPSIS
        Label of a property path: the name of the setting for a Settings Catalog policy.
    #>
    param([AllowNull()]$Object, [Parameter(Mandatory = $true)][string]$Path)
    $definition = ''
    $node = $Object
    foreach ($part in ($Path -split '\.')) {
        $node = Get-IbrObjectPropertyOrDefault $node ($part -replace '\[\d+\]$', '') $null
        if ($part -match '\[(\d+)\]$') { $list = @($node); $node = $(if ([int]$Matches[1] -lt $list.Count) { $list[[int]$Matches[1]] } else { $null }) }
        if ($null -eq $node) { break }
        $definition = [string](Get-IbrObjectPropertyOrDefault $node 'settingDefinitionId' $definition)
    }
    if ($definition) { return $definition }
    return (@($Path -split '\.' | ForEach-Object { ConvertTo-IbrViewerLabel -Name $_ }) -join ' > ')
}

function Get-IbrViewerPropertyRow {
    <#
    .SYNOPSIS
        Readable properties of an object. Empty values are not listed; a secret that is not in the
        backup is. With the references of the backup, a known id is replaced by its name.
    #>
    param([Parameter(Mandatory = $true)]$Detail, [switch]$ShowContent, [AllowNull()]$References)
    if ($null -eq $Detail.Envelope) { return }
    $rows = [Collections.Generic.List[object]]::new()
    Add-IbrViewerObjectRow -Rows $rows -Object (Get-IbrGuiDisplayObject -Envelope $Detail.Envelope -ShowContent:$ShowContent).Object
    $names = Get-IbrViewerNameMap -Envelope $Detail.Envelope -References $References
    foreach ($row in $rows) { $row.Value = ConvertTo-IbrViewerNamedText -Text $row.Value -Path $row.Path -Name $names }
    foreach ($secret in $Detail.Secrets) {
        $text = if ($secret.State -eq 'Not in the backup') { '(secret value, not in the backup)' } else { '(secret value, hidden)' }
        $found = @($rows | Where-Object { $_.Path -eq $secret.Path -or $_.Path -eq ($secret.Path + '.value') })
        if ($found.Count) { foreach ($row in $found) { $row.Value = $text } }
        else { $rows.Add([pscustomobject]@{ Property = (Get-IbrViewerPathLabel -Object $Detail.Envelope.object -Path $secret.Path); Value = $text; Path = $secret.Path }) }
    }
    return $rows.ToArray()
}

function Get-IbrViewerReferenceName {
    <#
    .SYNOPSIS
        Name saved in the backup for a referenced id.
    #>
    param([AllowNull()]$References, [string]$Kind, [string]$Id)
    $entry = Get-IbrObjectPropertyOrDefault (Get-IbrObjectPropertyOrDefault $References $Kind $null) $Id $null
    if ($null -eq $entry) { return '(name not in the backup)' }
    if (Get-IbrObjectPropertyOrDefault $entry 'resolved' $false) { return [string]$entry.displayName }
    $reason = [string](Get-IbrObjectPropertyOrDefault $entry 'reason' '')
    return $(if ($reason) { "($reason)" } else { '(name not in the backup)' })
}

function Get-IbrViewerAssignmentRow {
    param([Parameter(Mandatory = $true)]$Detail, [AllowNull()]$References)
    # A role holds its assignments: who gets it (members), and on whom (scope).
    $envelope = Get-IbrObjectPropertyOrDefault $Detail 'Envelope' $null
    foreach ($role in @(if ($null -ne $envelope) { Get-IbrObjectPropertyOrDefault $envelope.object 'roleAssignments' @() | Where-Object { $_ } })) {
        foreach ($part in @('Members', 'members'), @('Scope', 'scopeMembers')) {
            foreach ($id in @(Get-IbrObjectPropertyOrDefault $role $part[1] @() | Where-Object { $_ })) { [pscustomobject]@{ Mode = $part[0]; Target = (Get-IbrViewerReferenceName -References $References -Kind 'Group' -Id ([string]$id)); Intent = [string](Get-IbrObjectPropertyOrDefault $role 'displayName' ''); Filter = ''; FilterMode = ''; TargetId = [string]$id } }
        }
        $scopeType = [string](Get-IbrObjectPropertyOrDefault $role 'scopeType' '')
        if ($scopeType -and $scopeType -ne 'resourceScope') { [pscustomobject]@{ Mode = 'Scope'; Target = (ConvertTo-IbrViewerLabel -Name $scopeType); Intent = [string](Get-IbrObjectPropertyOrDefault $role 'displayName' ''); Filter = ''; FilterMode = ''; TargetId = '' } }
    }
    foreach ($assignment in @($Detail.Assignments)) {
        $target = Get-IbrObjectPropertyOrDefault $assignment 'target' $null
        $kind = ([string](Get-IbrObjectPropertyOrDefault $target '@odata.type' '')) -replace '^#microsoft\.graph\.', ''
        $groupId = [string](Get-IbrObjectPropertyOrDefault $target 'groupId' '')
        $filterId = [string](Get-IbrObjectPropertyOrDefault $target 'deviceAndAppManagementAssignmentFilterId' '')
        if ($filterId -eq '00000000-0000-0000-0000-000000000000') { $filterId = '' }
        $intent = ConvertTo-IbrViewerLabel -Name ([string](Get-IbrObjectPropertyOrDefault $assignment 'intent' ''))
        [pscustomobject]@{
            Mode       = $(if ($kind -like 'exclusion*') { 'Excluded' } else { 'Included' })
            Target     = $(switch -Wildcard ($kind) { 'allDevices*' { 'All devices' } 'allLicensedUsers*' { 'All users' } default { if ($groupId) { Get-IbrViewerReferenceName -References $References -Kind 'Group' -Id $groupId } else { ConvertTo-IbrViewerLabel -Name ($kind -replace 'AssignmentTarget$', '') } } })
            Intent     = $intent
            Filter     = $(if ($filterId) { Get-IbrViewerReferenceName -References $References -Kind 'AssignmentFilter' -Id $filterId } else { '' })
            FilterMode = $(if ($filterId) { ConvertTo-IbrViewerLabel -Name ([string](Get-IbrObjectPropertyOrDefault $target 'deviceAndAppManagementAssignmentFilterType' '')) } else { '' })
            TargetId   = $groupId
        }
    }
}

function Get-IbrViewerScopeTagRow {
    param([Parameter(Mandatory = $true)]$Detail, [AllowNull()]$References)
    if ($null -eq $Detail.Envelope) { return }
    foreach ($name in 'roleScopeTagIds', 'roleScopeTags') {
        foreach ($id in @(Get-IbrObjectPropertyOrDefault $Detail.Envelope.object $name @() | Where-Object { $null -ne $_ })) { [pscustomobject]@{ Name = (Get-IbrViewerReferenceName -References $References -Kind 'ScopeTag' -Id ([string]$id)); Id = [string]$id } }
    }
}

function New-IbrViewerReferenceIndex {
    <#
    .SYNOPSIS
        Links between the objects of a backup, both ways. Built once per opened backup.
    #>
    param([Parameter(Mandatory = $true)]$Backup, [Parameter(Mandatory = $true)]$Catalog)
    $kinds = @{}
    foreach ($type in @($Catalog.types)) { $kinds[[string]$type.key] = [string](Get-IbrObjectPropertyOrDefault $type 'referenceKind' $type.key) }
    $objects = @{}; $usedBy = @{}
    foreach ($row in $Backup.Rows) {
        if ($row.Id -and $kinds.ContainsKey($row.TypeKey)) { $objects['{0}|{1}' -f $kinds[$row.TypeKey], $row.Id] = $row.Index }
        $envelope = $Backup.Details[$row.Index].Envelope
        if ($null -eq $envelope) { continue }
        foreach ($reference in @(Get-IbrObjectPropertyOrDefault $envelope.ibr 'references' @() | Where-Object { $_ })) {
            $key = '{0}|{1}' -f $reference.kind, $reference.id
            if (-not $usedBy.ContainsKey($key)) { $usedBy[$key] = [Collections.Generic.List[int]]::new() }
            if (-not $usedBy[$key].Contains($row.Index)) { $usedBy[$key].Add($row.Index) }
        }
    }
    return [pscustomobject]@{ Kinds = $kinds; Objects = $objects; UsedBy = $usedBy }
}

function Get-IbrViewerReferenceRow {
    <#
    .SYNOPSIS
        What an object uses, then the objects that use it. Index is the row to open, -1 when the
        referenced object is not in the backup.
    #>
    param([Parameter(Mandatory = $true)]$Backup, [Parameter(Mandatory = $true)]$Links, [Parameter(Mandatory = $true)][int]$Index)
    $row = $Backup.Rows[$Index]
    $envelope = $Backup.Details[$Index].Envelope
    if ($null -ne $envelope) {
        foreach ($reference in @(Get-IbrObjectPropertyOrDefault $envelope.ibr 'references' @() | Where-Object { $_ })) {
            $key = '{0}|{1}' -f $reference.kind, $reference.id
            [pscustomobject]@{ Direction = 'Uses'; Kind = (ConvertTo-IbrViewerLabel -Name ([string]$reference.kind)); Name = (Get-IbrViewerReferenceName -References $Backup.References -Kind ([string]$reference.kind) -Id ([string]$reference.id)); Id = [string]$reference.id; Where = [string]$reference.path; Index = $(if ($Links.Objects.ContainsKey($key)) { [int]$Links.Objects[$key] } else { -1 }) }
        }
    }
    if (-not $row.Id -or -not $Links.Kinds.ContainsKey($row.TypeKey)) { return }
    $own = '{0}|{1}' -f $Links.Kinds[$row.TypeKey], $row.Id
    if ($Links.UsedBy.ContainsKey($own)) { foreach ($user in $Links.UsedBy[$own]) { [pscustomobject]@{ Direction = 'Used by'; Kind = $Backup.Rows[$user].TypeName; Name = $Backup.Rows[$user].Name; Id = $Backup.Rows[$user].Id; Where = ''; Index = [int]$user } } }
}

function Get-IbrViewerPackageText {
    # 'Saved in the package library when the backup was made (12.5 MB)' or 'Not saved, Missing: ...'.
    param([Parameter(Mandatory = $true)]$Package)
    $status = [string](Get-IbrObjectPropertyOrDefault $Package 'status' '')
    $message = [string](Get-IbrObjectPropertyOrDefault $Package 'message' '')
    if ($status -eq 'NoContent') { return $message }
    if ($status -ne 'Saved') { return ('Not saved, {0}: {1}' -f (ConvertTo-IbrViewerLabel -Name $status), $message) }
    return ('Saved in the package library when the backup was made ({0:N1} MB)' -f ([int64](Get-IbrObjectPropertyOrDefault $Package 'sizeEncrypted' 0) / 1MB))
}

function Get-IbrViewerOverviewRow {
    <#
    .SYNOPSIS
        Problems, limitations, notes and secrets of an object first, then general information.
    #>
    param([Parameter(Mandatory = $true)]$Row, [Parameter(Mandatory = $true)]$Detail, [Parameter(Mandatory = $true)]$Catalog)
    $object = if ($null -ne $Detail.Envelope) { $Detail.Envelope.object } else { $null }
    $type = @($Catalog.types | Where-Object { $_.key -eq $Row.TypeKey }) | Select-Object -First 1
    $platform = @('platforms', 'platform') | ForEach-Object { [string](Get-IbrObjectPropertyOrDefault $object $_ '') } | Where-Object { $_ } | Select-Object -First 1
    $values = [ordered]@{
        'Name'                      = $Row.Name
        'Description'               = $Row.Description
        'Type'                      = $Row.TypeName
        'Graph type'                = ([string](Get-IbrObjectPropertyOrDefault $object '@odata.type' '')) -replace '^#microsoft\.graph\.', ''
        'Platform'                  = [string]$platform
        'Id'                        = $Row.Id
        'Created (UTC)'             = Format-IbrViewerTime -Time ([string](Get-IbrObjectPropertyOrDefault $object 'createdDateTime' ''))
        'Modified (UTC)'            = $Row.Modified
        'Version'                   = [string](Get-IbrObjectPropertyOrDefault $object 'version' '')
        'Assignments'               = [string]$Row.Assignments
        'App package'               = $(if ($null -ne $Detail.Package) { Get-IbrViewerPackageText -Package $Detail.Package } else { '' })
        'Restore support validated' = $(if ($null -ne $type) { [string]$type.supportValidated } else { 'Unknown type' })
        'File'                      = $Detail.File
    }
    foreach ($problem in $Detail.Problems) { [pscustomobject]@{ Property = 'Problem'; Value = $problem } }
    if ($null -ne $Detail.Envelope) {
        foreach ($note in @(Get-IbrObjectPropertyOrDefault $Detail.Envelope.ibr 'limitations' @() | Where-Object { $_ })) { [pscustomobject]@{ Property = 'Known limitation'; Value = [string]$note } }
        foreach ($note in @(Get-IbrObjectPropertyOrDefault $Detail.Envelope.ibr 'warnings' @() | Where-Object { $_ })) { [pscustomobject]@{ Property = 'Note'; Value = [string]$note } }
    }
    foreach ($secret in $Detail.Secrets) { [pscustomobject]@{ Property = 'Secret'; Value = '{0}: {1}' -f $secret.Path, $secret.State } }
    foreach ($name in $values.Keys) { if ($values[$name]) { [pscustomobject]@{ Property = $name; Value = [string]$values[$name] } } }
}

function Get-IbrViewerJsonText {
    <#
    .SYNOPSIS
        Masked JSON of an object and its assignments. Long base64 values are folded and a very long
        text is cut, unless -Full is given.
    #>
    param([Parameter(Mandatory = $true)]$Detail, [switch]$ShowContent, [switch]$Full)
    if ($null -eq $Detail.Envelope) { return [pscustomobject]@{ Text = '(this object cannot be read, see its problem in Overview)'; Shortened = $false } }
    $display = Get-IbrGuiDisplayObject -Envelope $Detail.Envelope -ShowContent:$ShowContent
    $text = ConvertTo-IbrJson -InputObject ([pscustomobject][ordered]@{ object = $display.Object; assignments = @($Detail.Assignments) })
    $shortened = $false
    if (-not $Full) {
        $folded = [regex]::Replace($text, '"([A-Za-z0-9+/]{400,}={0,2})"', { param($match) '"(base64 folded, {0} characters)"' -f $match.Groups[1].Length })
        if ($folded.Length -gt $script:IbrViewerJsonLimit) { $folded = $folded.Substring(0, $script:IbrViewerJsonLimit) + "`n`n(text cut, use Show all)" }
        $shortened = $folded -cne $text
        $text = $folded
    }
    return [pscustomobject]@{ Text = $text; Shortened = $shortened }
}

function Select-IbrViewerRow {
    <#
    .SYNOPSIS
        Rows of a menu entry that match the search and the filters.
    #>
    param([AllowEmptyCollection()][object[]]$Row = @(), [string]$Menu = '', [string]$SubMenu = '', [string]$Text = '', [string]$TypeName = '', [string]$Show = '')
    $search = $Text.Trim()
    $ignoreCase = [StringComparison]::OrdinalIgnoreCase
    foreach ($item in $Row) {
        if ($Menu -and $item.Menu -ne $Menu) { continue }
        if ($SubMenu -and $item.SubMenu -ne $SubMenu) { continue }
        if ($TypeName -and $item.TypeName -ne $TypeName) { continue }
        if ($search -and $item.Name.IndexOf($search, $ignoreCase) -lt 0 -and $item.Id.IndexOf($search, $ignoreCase) -lt 0 -and $item.Description.IndexOf($search, $ignoreCase) -lt 0) { continue }
        # An if chain: "continue" inside a switch would leave the switch, not skip the row.
        if ($Show -eq 'With notes or problems' -and -not $item.State) { continue }
        if ($Show -eq 'With missing secrets' -and -not $item.SecretsMissing) { continue }
        if ($Show -eq 'Assigned' -and -not $item.Assignments) { continue }
        if ($Show -eq 'Not assigned' -and $item.Assignments) { continue }
        $item
    }
}

function Get-IbrViewerBackupRow {
    <#
    .SYNOPSIS
        General information about the opened backup.
    #>
    param([Parameter(Mandatory = $true)]$Backup)
    $values = [ordered]@{
        'Tenant'                 = $Backup.TenantName
        'Tenant id'              = $Backup.TenantId
        'Created (UTC)'          = Format-IbrViewerTime -Time $Backup.CreatedUtc
        'Status'                 = ConvertTo-IbrViewerLabel -Name $Backup.Status
        'Objects'                = [string]$Backup.Rows.Count
        'Encrypted'              = $(if ($Backup.Encrypted) { 'Yes' } else { 'No' })
        'Secret values included' = [string]$Backup.SecretValues
        'App packages'           = $(if ($Backup.Packages.Count) { '{0} saved, {1} not saved' -f @($Backup.Packages | Where-Object status -eq 'Saved').Count, @($Backup.Packages | Where-Object status -notin 'Saved', 'NoContent').Count } else { 'Not included' })
        'Intune service release' = $Backup.IntuneRelease
        'Tool version'           = $Backup.ToolVersion
        'Location'               = $Backup.Path
    }
    foreach ($name in $values.Keys) { if ($values[$name]) { [pscustomobject]@{ Property = $name; Value = [string]$values[$name] } } }
}

function Get-IbrViewerTypeRow {
    <#
    .SYNOPSIS
        Result of the backup for each type, in the order of the menu.
    #>
    param([Parameter(Mandatory = $true)]$Backup)
    $order = @(@($script:IbrViewerMenu.Keys) + $script:IbrViewerOtherMenu)
    $rows = foreach ($result in $Backup.TypeResults) {
        $place = Get-IbrViewerMenuPlace -TypeKey ([string](Get-IbrObjectPropertyOrDefault $result 'key' ''))
        [pscustomobject]@{ Rank = $order.IndexOf($place.Menu); Area = '{0} > {1}' -f $place.Menu, $place.SubMenu; Type = [string](Get-IbrObjectPropertyOrDefault $result 'displayName' ''); Objects = [int](Get-IbrObjectPropertyOrDefault $result 'count' 0); Excluded = [int](Get-IbrObjectPropertyOrDefault $result 'excluded' 0); Failed = [int](Get-IbrObjectPropertyOrDefault $result 'failed' 0); Status = [string](Get-IbrObjectPropertyOrDefault $result 'status' '') }
    }
    return @($rows | Sort-Object Rank, Area, Type)
}

function Get-IbrViewerHealthRow {
    <#
    .SYNOPSIS
        Everything that makes a backup incomplete or doubtful, most serious first.
    #>
    param([Parameter(Mandatory = $true)]$Backup)
    $rows = & {
        foreach ($message in $Backup.Integrity.Errors) { [pscustomobject]@{ Level = 'Error'; Category = 'Integrity'; Item = ''; Detail = [string]$message; Index = -1 } }
        foreach ($row in $Backup.Rows) { if ($row.Problems) { [pscustomobject]@{ Level = 'Error'; Category = 'Object with a problem'; Item = $row.Name; Detail = $row.Problems; Index = $row.Index } } }
        foreach ($result in $Backup.TypeResults) {
            $name = [string](Get-IbrObjectPropertyOrDefault $result 'displayName' '')
            foreach ($message in @(Get-IbrObjectPropertyOrDefault $result 'errors' @() | Where-Object { $_ })) { [pscustomobject]@{ Level = 'Error'; Category = 'Type not fully saved'; Item = $name; Detail = [string]$message; Index = -1 } }
            foreach ($item in @(Get-IbrObjectPropertyOrDefault $result 'failedItems' @() | Where-Object { $_ })) { [pscustomobject]@{ Level = 'Error'; Category = 'Object not saved'; Item = [string](Get-IbrObjectPropertyOrDefault $item 'displayName' (Get-IbrObjectPropertyOrDefault $item 'id' '')); Detail = '{0}: {1}' -f $name, (Get-IbrObjectPropertyOrDefault $item 'error' (Get-IbrObjectPropertyOrDefault $item 'reason' '')); Index = -1 } }
        }
        foreach ($message in @($Backup.Warnings | Where-Object { $_ })) { [pscustomobject]@{ Level = 'Warning'; Category = 'Backup'; Item = ''; Detail = [string]$message; Index = -1 } }
        foreach ($item in @($Backup.Unclassified | Where-Object { $_ })) { [pscustomobject]@{ Level = 'Warning'; Category = 'Object of an unknown type'; Item = [string](Get-IbrObjectPropertyOrDefault $item 'id' ''); Detail = '{0} ({1}). Listed only, never restored.' -f ([string](Get-IbrObjectPropertyOrDefault $item 'reason' '')).TrimEnd('.'), ([string](Get-IbrObjectPropertyOrDefault $item 'odataType' '') -replace '^#microsoft\.graph\.', ''); Index = -1 } }
        foreach ($row in $Backup.Rows) {
            $detail = $Backup.Details[$row.Index]
            foreach ($secret in $detail.Secrets) { if ($secret.State -ne 'Not in the backup') { continue }; [pscustomobject]@{ Level = 'Warning'; Category = 'Secret not in the backup'; Item = $row.Name; Detail = $secret.Path; Index = $row.Index } }
            if ($null -ne $detail.Package -and $detail.Package.status -notin 'Saved', 'NoContent') { [pscustomobject]@{ Level = 'Warning'; Category = 'App package not saved'; Item = $row.Name; Detail = (Get-IbrViewerPackageText -Package $detail.Package); Index = $row.Index } }
            if ($null -eq $detail.Envelope) { continue }
            foreach ($note in @(Get-IbrObjectPropertyOrDefault $detail.Envelope.ibr 'limitations' @())) { if (-not $note) { continue }; [pscustomobject]@{ Level = 'Warning'; Category = 'Known limitation'; Item = $row.Name; Detail = [string]$note; Index = $row.Index } }
            foreach ($note in @(Get-IbrObjectPropertyOrDefault $detail.Envelope.ibr 'warnings' @())) { if (-not $note) { continue }; [pscustomobject]@{ Level = 'Information'; Category = 'Note'; Item = $row.Name; Detail = [string]$note; Index = $row.Index } }
        }
        foreach ($result in $Backup.TypeResults) {
            foreach ($item in @(Get-IbrObjectPropertyOrDefault $result 'excludedItems' @() | Where-Object { $_ })) { [pscustomobject]@{ Level = 'Information'; Category = 'Excluded object'; Item = [string](Get-IbrObjectPropertyOrDefault $item 'displayName' ''); Detail = '{0}: {1}' -f (Get-IbrObjectPropertyOrDefault $result 'displayName' ''), (Get-IbrObjectPropertyOrDefault $item 'reason' ''); Index = -1 } }
        }
    }
    $rank = @{ Error = 0; Warning = 1; Information = 2 }
    return @($rows | Sort-Object -Property { $rank[$_.Level] } -Stable)
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCZSq8sp4PejlAb
# AWSqQnx9KPC5BsI38d78HuKXu0vDJqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIFGG2KBL9xUyoxs/NZWma/xKghr8XeRLVAmFTHmfxoVVMA0GCSqG
# SIb3DQEBAQUABIIBgIIAYH9JDOXcxVRypGZybXX7oURNr/4757E8q6AAmESJzgV9
# Ioqloj8OLOD0rLzGlD0mR/2xL04VKMqaVwJNLq7eOxPMlvZDvewp2fBLGoSXiQXI
# 2Q4H5j4elt6dMN/qvI2U9M0858pZj5hf8yNy9J3R2VvxrTl8DMzu7HGQ3+ZnYsa9
# 2CZBePAcSw4S5HFOM46z9VwQ5porLgdAiVxJ1GzQ/lJnvQW7hsVe91BCeVHMRkRK
# dyFNG67oTnZjdDri5GyvWBl+zQNOpelOt7mEo+sIizNn9OmTA1kJ0zhEf8Q3qV7+
# qwwKd2tf17RSf5jlL7bMsH9Nvjl2wcZP9XnjsBdMoLLNq4V3Je5iFTPUTMmqFz8z
# oujy5d1aPgwtBPbtO/FqbchEeST/S6FIUbwUSMpjI5bRxqCH/Lk8F6ranA7r+Qhd
# Jo6rEv/sHZQ5slTskp/7u6/ubFWu6dTI03GKib88qEsMv7udZqeIEznDHZo5hpuO
# MXV2qabyQuLAiH2eF6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTRaMC8GCSqGSIb3DQEJBDEiBCDXT7X5/WZYKz8j7nsbzHfNvWa1P2iOYOC4mK+X
# aHRAaTANBgkqhkiG9w0BAQEFAASCAgByuRQjgY5DJQufUsu5eCgPdOQx1Srw+wv+
# rNBP2WZG1QIbexP4qmglxQBLmY8Q8fz2ruURfEgyQIQxjE8Z8nuCI12S2uuVRqzX
# I5IEmPEJfngu5GHDgmNY6yeQ4R6sL1ijbEf+Gxg159la8GEVoRPSCm7DUeAWioXS
# 4a88TnqdMB7An3qlmET5wYrSZfcq5AsM0mJ28MP9gdVXkcsx6jvUJp8WXPuXO7/w
# lXXyepe8lSWn81KO6SCriMz0KuueMdYKmKXEhW0uIC+wJNYc1Mz7iRBaICnm1Rx5
# wDJsGRYN+CIrbtsmFp5XNPv2J5cNkH8h4HVjcAtZiYX2uxnXPxlY2mnCzD0P7EZS
# Hb+RvfFAlUGt7DKBpaBEVFgjhXD09MErhwX4+/Iz0ZJvB0BUl2+nNCjiX6toQpnt
# RCnq003M5VWnqqr1payXlMsaOLPQbcKyEolIqndyzKV1IFiDNBBFqE2F/WGnquiW
# bApb0Dfv3UoyV/RXyWbNH+2ZupukSsM35AmxjOMBfif5gZzYJqSS4PkI32a38u4C
# 5f5VKBuA5sHDKc5+PC+g943ZsGsyn5tVqD8lsZdloPX5zqfeI70HtlUkj3KXUVju
# pAkSTIuJW01f+ivMFaqfUExTyF9e6GvAvp2yunAbrHRbodAemOm+DNfXEhRfzTKD
# tGnP7Z0SyQ==
# SIG # End signature block
