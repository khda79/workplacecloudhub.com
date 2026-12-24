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
$script:IbrViewerSkippedProperty = @('id', 'displayName', 'name', 'description', '@odata.type', 'createdDateTime', 'lastModifiedDateTime', 'roleScopeTagIds', 'roleScopeTags', 'version')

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
        backup is.
    #>
    param([Parameter(Mandatory = $true)]$Detail, [switch]$ShowContent)
    if ($null -eq $Detail.Envelope) { return }
    $rows = [Collections.Generic.List[object]]::new()
    Add-IbrViewerPropertyRow -Rows $rows -Label '' -Path '' -Value (Get-IbrGuiDisplayObject -Envelope $Detail.Envelope -ShowContent:$ShowContent).Object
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
