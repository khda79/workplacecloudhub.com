#Requires -Version 7.5
<#
.SYNOPSIS
    Comparison of two backups for the viewer: what was added, removed and changed, with the two
    values side by side and without any secret value.

.DESCRIPTION
    Dot-sourced by the viewer and by its background runspace, after Viewer.Data.ps1 and
    Viewer.Detail.ps1. The comparison engine decides which objects are the same, changed or on one
    side only; this file prepares what the window shows.

    A secret value is never kept. Two hidden values are compared through a keyed fingerprint made
    with a key drawn for each comparison and dropped with it: the window can say that a secret
    changed, and nothing else.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

$script:IbrViewerCompareState = @{ Same = 'Same'; Changed = 'Changed'; OnlyInReference = 'Removed'; OnlyInDifference = 'Added'; NotCompared = 'Not compared' }
# Separates a hidden text from its fingerprint. Never shown.
$script:IbrViewerCompareMark = [string][char]1
# Properties that name an element of a list, in order of preference.
$script:IbrViewerElementName = @('settingDefinitionId', 'omaUri', 'displayName', 'name', 'key', 'appConfigKey', 'locale', 'packageId', 'bundleId')

function Add-IbrViewerFingerprint {
    <#
    .SYNOPSIS
        Masked copy of a value where each hidden text also carries the fingerprint of what it hides.
    #>
    param([AllowNull()]$Masked, [AllowNull()]$Raw, [Parameter(Mandatory = $true)][Security.Cryptography.HMACSHA256]$Hash)
    if ($null -eq $Masked -or $Masked -is [ValueType]) { return $Masked }
    if ($Masked -is [string]) {
        if ($Raw -isnot [string] -and $Raw -isnot [ValueType]) { return $Masked }
        $text = [string]$Raw
        if ($Masked -ceq $text -or $Masked -notmatch '^\((secret value|content) ?,? ?hidden') { return $Masked }
        return $Masked + $script:IbrViewerCompareMark + [Convert]::ToHexString($Hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($text)))
    }
    if ($Masked -is [Collections.IEnumerable]) {
        $source = @($Raw)
        $list = [Collections.Generic.List[object]]::new()
        $index = 0
        foreach ($element in $Masked) { $list.Add((Add-IbrViewerFingerprint -Masked $element -Raw $(if ($index -lt $source.Count) { $source[$index] } else { $null }) -Hash $Hash)); $index++ }
        return , $list.ToArray()
    }
    $result = [ordered]@{}
    foreach ($property in $Masked.PSObject.Properties) { $result[$property.Name] = Add-IbrViewerFingerprint -Masked $property.Value -Raw (Get-IbrObjectPropertyOrDefault $Raw $property.Name $null) -Hash $Hash }
    return [pscustomobject]$result
}

function Get-IbrViewerElementName {
    param([AllowNull()]$Element)
    if ($null -eq $Element -or $Element -is [string] -or $Element -is [ValueType]) { return '' }
    $instance = Get-IbrObjectPropertyOrDefault $Element 'settingInstance' $null
    if ($null -ne $instance) { $Element = $instance }
    foreach ($name in $script:IbrViewerElementName) { $value = Get-IbrObjectPropertyOrDefault $Element $name $null; if ($value -is [string] -and $value) { return $value } }
    return ''
}

function Get-IbrViewerCompareKey {
    <#
    .SYNOPSIS
        Path of a property where each list position is replaced by the name of its element: adding
        one setting to a list does not make all the next ones look changed.
    #>
    param([AllowNull()]$Object, [Parameter(Mandatory = $true)][string]$Path)
    $node = $Object
    $parts = foreach ($part in ($Path -split '\.')) {
        $name = $part -replace '\[\d+\]$', ''
        $node = Get-IbrObjectPropertyOrDefault $node $name $null
        if ($part -match '\[(\d+)\]$') {
            $list = @($node)
            $node = $(if ([int]$Matches[1] -lt $list.Count) { $list[[int]$Matches[1]] } else { $null })
            '{0}[{1}]' -f $name, (Get-IbrViewerElementName -Element $node)
        }
        else { $name }
    }
    return [pscustomobject]@{ Key = $parts -join '.'; List = $node -is [Collections.IList] }
}

function Get-IbrViewerCompareValue {
    <#
    .SYNOPSIS
        Lines of one side: key, label, text shown and text compared. Ids are compared, and shown
        with their names: two groups can have the same name.
    #>
    param([AllowNull()]$Object, [hashtable]$Name = @{})
    if ($null -eq $Object) { return }
    $rows = [Collections.Generic.List[object]]::new()
    # The sheet of an object shows these in its overview; here a new name is a difference like another.
    foreach ($skipped in $script:IbrViewerSkippedProperty) { if ($skipped -ne 'assignments') { Add-IbrViewerPropertyRow -Rows $rows -Label (ConvertTo-IbrViewerLabel -Name $skipped) -Path $skipped -Value (Get-IbrObjectPropertyOrDefault $Object $skipped $null) } }
    Add-IbrViewerObjectRow -Rows $rows -Object $Object
    foreach ($row in $rows) {
        $place = Get-IbrViewerCompareKey -Object $Object -Path $row.Path
        $compared = [string]$row.Value
        # The order of a list of simple values means nothing for Intune, nor for the comparison engine.
        if ($place.List) { $compared = @($compared -split ', ' | Sort-Object -CaseSensitive) -join ', ' }
        [pscustomobject]@{ Key = $place.Key; Property = $row.Property; Value = (ConvertTo-IbrViewerNamedText -Text ([string]$row.Value -replace "$($script:IbrViewerCompareMark)[0-9A-F]{64}", '') -Path $row.Path -Name $Name -KeepId); Compared = $compared }
    }
}

function Compare-IbrViewerObject {
    <#
    .SYNOPSIS
        Properties of two objects side by side: State (Changed, Added, Removed, Same), Property,
        First and Second. Added means present in the second object only.
    #>
    param([AllowNull()]$First, [AllowNull()]$Second, [hashtable]$FirstName = @{}, [hashtable]$SecondName = @{})
    $left = @(Get-IbrViewerCompareValue -Object $First -Name $FirstName)
    $waiting = @{}
    foreach ($row in @(Get-IbrViewerCompareValue -Object $Second -Name $SecondName)) {
        if (-not $waiting.ContainsKey($row.Key)) { $waiting[$row.Key] = [Collections.Generic.List[object]]::new() }
        $waiting[$row.Key].Add($row)
    }
    $rows = [Collections.Generic.List[object]]::new()
    $open = [Collections.Generic.List[object]]::new()
    # Equal values first, then what is left under the same key, in order.
    foreach ($row in $left) {
        $line = [pscustomobject]@{ State = 'Removed'; Property = $row.Property; First = $row.Value; Second = '' }
        $rows.Add($line)
        $match = $null
        if ($waiting.ContainsKey($row.Key)) { foreach ($candidate in $waiting[$row.Key]) { if ($candidate.Compared -ceq $row.Compared) { $match = $candidate; break } } }
        if ($null -eq $match) { $open.Add([pscustomobject]@{ Key = $row.Key; Line = $line }); continue }
        [void]$waiting[$row.Key].Remove($match)
        $line.State = 'Same'; $line.Second = $match.Value
    }
    foreach ($entry in $open) {
        if (-not $waiting.ContainsKey($entry.Key) -or -not $waiting[$entry.Key].Count) { continue }
        $match = $waiting[$entry.Key][0]
        $waiting[$entry.Key].RemoveAt(0)
        $entry.Line.State = 'Changed'; $entry.Line.Second = $match.Value
    }
    foreach ($key in @($waiting.Keys | Sort-Object)) { foreach ($row in $waiting[$key]) { $rows.Add([pscustomobject]@{ State = 'Added'; Property = $row.Property; First = ''; Second = $row.Value }) } }
    return $rows.ToArray()
}

function Compare-IbrViewerAssignment {
    <#
    .SYNOPSIS
        Assignments of the two sides. Between two tenants they are listed, never compared: the ids
        of the groups differ.
    #>
    param([AllowNull()]$First, [AllowNull()]$Second, [AllowNull()]$FirstReferences, [AllowNull()]$SecondReferences, [bool]$SameTenant = $true, [AllowEmptyCollection()][string[]]$Difference = @())
    $sides = foreach ($side in @(@{ Detail = $First; References = $FirstReferences; Name = 'First' }, @{ Detail = $Second; References = $SecondReferences; Name = 'Second' })) {
        $list = @(if ($null -ne $side.Detail) { $side.Detail.Assignments })
        $texts = @(if ($list.Count) { Get-IbrViewerAssignmentRow -Detail $side.Detail -References $side.References })
        for ($index = 0; $index -lt $list.Count; $index++) { [pscustomobject]@{ Side = $side.Name; Key = (Get-IbrAssignmentKey -Assignment $list[$index]); Row = $texts[$index] } }
    }
    $sides = @($sides | Where-Object { $_ })
    foreach ($entry in $sides) {
        $both = $SameTenant -and @($sides | Where-Object { $_.Side -ne $entry.Side -and $_.Key -eq $entry.Key }).Count -gt 0
        if ($both -and $entry.Side -eq 'Second') { continue }
        $prefix = 'assignment changed: {0}: ' -f $entry.Key
        $changed = @($Difference | Where-Object { $_.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase) })
        [pscustomobject]@{
            State      = $(if (-not $SameTenant) { 'Not compared' } elseif ($changed.Count) { 'Changed' } elseif ($both) { 'Same' } elseif ($entry.Side -eq 'First') { 'Removed' } else { 'Added' })
            Side       = $(if ($both) { 'Both' } else { $entry.Side })
            Mode       = $entry.Row.Mode
            Target     = $entry.Row.Target
            Intent     = $entry.Row.Intent
            Filter     = $(if ($entry.Row.Filter) { '{0} ({1})' -f $entry.Row.Filter, $entry.Row.FilterMode } else { '' })
            Detail     = $(if ($changed.Count) { $changed[0].Substring($prefix.Length) } else { '' })
        }
    }
}

function Get-IbrViewerCompareSide {
    param([Parameter(Mandatory = $true)]$Backup)
    $name = if ($Backup.TenantName) { $Backup.TenantName } else { $Backup.TenantId }
    return [pscustomobject]@{ Title = '{0} - {1} UTC' -f $name, (Format-IbrViewerTime -Time $Backup.CreatedUtc); Path = $Backup.Path; Backup = $Backup }
}

function New-IbrViewerComparison {
    <#
    .SYNOPSIS
        Comparison as shown by the viewer, from two sources opened by the engine. The sources are
        not kept, and no secret value goes out.
    #>
    param([Parameter(Mandatory = $true)][psobject]$First, [Parameter(Mandatory = $true)][psobject]$Second, [Parameter(Mandatory = $true)][psobject]$Catalog)
    $engine = Compare-IbrBackupSource -Reference $First -Difference $Second -Catalog $Catalog -ReferenceLabel 'First backup' -DifferenceLabel 'Second backup'
    $sides = @(foreach ($source in $First, $Second) {
            $backup = ConvertTo-IbrViewerBackup -Source $source -Catalog $Catalog
            $indexes = @{}
            foreach ($row in $backup.Rows) { $indexes[$backup.Details[$row.Index].File] = $row.Index }
            [pscustomobject]@{ Source = $source; Backup = $backup; Indexes = $indexes }
        })
    $types = @{}
    foreach ($type in @($Catalog.types)) { $types[[string]$type.key] = $type }
    $key = [byte[]]::new(32)
    [Security.Cryptography.RandomNumberGenerator]::Fill($key)
    $hash = [Security.Cryptography.HMACSHA256]::new($key)
    $rows = [Collections.Generic.List[object]]::new()
    $details = [Collections.Generic.List[object]]::new()
    try {
        foreach ($item in $engine.items) {
            $indexes = @(foreach ($number in 0, 1) { $file = [string]$(if ($number) { $item.differenceFile } else { $item.referenceFile }); if ($file -and $sides[$number].Indexes.ContainsKey($file)) { [int]$sides[$number].Indexes[$file] } else { -1 } })
            $shown = @(foreach ($number in 0, 1) { if ($indexes[$number] -ge 0) { $sides[$number].Backup.Rows[$indexes[$number]] } })
            $names = @($shown | ForEach-Object Name | Select-Object -Unique)
            $hidden = @(); $content = @()
            if ($item.status -eq 'Changed') {
                $maps = @(foreach ($number in 0, 1) { Get-IbrViewerNameMap -Envelope $sides[$number].Source.Items[$indexes[$number]].Envelope -References $sides[$number].Backup.References })
                foreach ($show in $false, $true) {
                    $objects = @(foreach ($number in 0, 1) {
                            $source = $sides[$number].Source.Items[$indexes[$number]]
                            $raw = Copy-IbrJsonValue $source.Envelope.object
                            # A saved secret is kept apart from its object, which only holds a reference to it.
                            foreach ($secret in @(Get-IbrObjectPropertyOrDefault $source 'Secrets' @() | Where-Object { $_ })) {
                                foreach ($setting in @(Get-IbrObjectPropertyOrDefault $raw 'omaSettings' @() | Where-Object { $_ -and $_.omaUri -eq $secret.omaUri })) { $setting.value = [string]$secret.value }
                            }
                            $masked = Add-IbrViewerFingerprint -Masked (Get-IbrGuiDisplayObject -Envelope $source.Envelope -ShowContent:$show).Object -Raw $raw -Hash $hash
                            ConvertTo-IbrCompareView -InputObject $masked -Type $types[[string]$item.typeKey]
                        })
                    $lines = @(Compare-IbrViewerObject -First $objects[0] -Second $objects[1] -FirstName $maps[0] -SecondName $maps[1])
                    $own = @($item.differences | Where-Object { $_ -notlike 'assignment *' })
                    # The engine found a difference that has no line of its own: its path is given rather than nothing.
                    if ($own.Count -and -not @($lines | Where-Object State -NE 'Same').Count) { $lines = @($own | ForEach-Object { [pscustomobject]@{ State = 'Changed'; Property = [string]$_; First = '(not shown)'; Second = '(not shown)' } }) + $lines }
                    if ($show) { $content = $lines } else { $hidden = $lines }
                }
            }
            $place = Get-IbrViewerMenuPlace -TypeKey ([string]$item.typeKey)
            $rows.Add([pscustomobject][ordered]@{
                    Index       = $rows.Count
                    Menu        = $place.Menu
                    SubMenu     = $place.SubMenu
                    TypeKey     = [string]$item.typeKey
                    TypeName    = $(if ($types.ContainsKey([string]$item.typeKey)) { [string]$types[[string]$item.typeKey].displayName } else { [string]$item.typeKey })
                    Name        = $(if ($names.Count) { $names -join ' -> ' } else { [string]$item.displayName })
                    Id          = [string]$(if ($item.referenceId) { $item.referenceId } else { $item.differenceId })
                    Description = ''
                    State       = $script:IbrViewerCompareState[[string]$item.status]
                    Different   = $item.status -ne 'Same'
                    # Counted for a changed object only: an added or removed one differs as a whole.
                    Changes     = $(if ($item.status -ne 'Changed') { $null } else { @($hidden | Where-Object State -NE 'Same').Count + @($item.differences | Where-Object { $_ -like 'assignment *' }).Count })
                    MatchedBy   = $(switch ([string]$item.pairedBy) { 'id' { 'Id' } 'matchKey' { 'Name' } default { '' } })
                })
            $details.Add([pscustomobject]@{ Hidden = $hidden; Content = $content; First = $indexes[0]; Second = $indexes[1]; Differences = @($item.differences) })
        }
    }
    finally { $hash.Dispose(); [Array]::Clear($key, 0, $key.Length) }
    $notes = [Collections.Generic.List[string]]::new()
    foreach ($note in @($engine.notes)) { $notes.Add([string]$note) }
    if ([string]$First.Manifest.createdUtc -gt [string]$Second.Manifest.createdUtc) { $notes.Add('The first backup is newer than the second one: Added and Removed read backwards. Use Swap to put the older one first.') }
    foreach ($number in 0, 1) {
        $backup = $sides[$number].Backup
        $label = @('first', 'second')[$number]
        if (-not $backup.Integrity.Valid) { $notes.Add("The integrity check of the $label backup failed: open it to see its findings.") }
        if ($backup.Status -eq 'Incomplete') { $notes.Add("The $label backup is incomplete: an object that was not saved looks added or removed.") }
    }
    $saved = @(foreach ($side in $sides) { , @($side.Backup.TypeResults | ForEach-Object { [string](Get-IbrObjectPropertyOrDefault $_ 'key' '') }) })
    $partial = @(Compare-Object -ReferenceObject $saved[0] -DifferenceObject $saved[1] | ForEach-Object InputObject | Sort-Object -Unique)
    if ($partial.Count) { $notes.Add(('{0} type(s) were saved in one of the two backups only: {1}. Their objects look added or removed.' -f $partial.Count, (@($partial | ForEach-Object { if ($types.ContainsKey($_)) { [string]$types[$_].displayName } else { $_ } }) -join ', '))) }
    return [pscustomobject]@{
        First      = Get-IbrViewerCompareSide -Backup $sides[0].Backup
        Second     = Get-IbrViewerCompareSide -Backup $sides[1].Backup
        SameTenant = [bool]$engine.sameTenant
        Summary    = $engine.summary
        Notes      = $notes.ToArray()
        Rows       = $rows.ToArray()
        Details    = $details.ToArray()
        Engine     = $engine
    }
}

function Open-IbrViewerComparison {
    <#
    .SYNOPSIS
        Opens two backups and compares them, offline. The passwords are released in every case.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$FirstPath, [Parameter(Mandatory = $true)][string]$SecondPath, [Parameter(Mandatory = $true)][psobject]$Catalog,
        [AllowNull()][Security.SecureString]$FirstPassword, [AllowNull()][Security.SecureString]$SecondPassword
    )
    try {
        Disable-IbrViewerNetwork
        $sources = foreach ($side in @(@{ Path = $FirstPath; Password = $FirstPassword }, @{ Path = $SecondPath; Password = $SecondPassword })) {
            $protection = if ($null -ne $side.Password) { [pscustomobject]@{ Kind = 'Password'; Password = $side.Password; Iterations = 0 } } else { $null }
            Open-IbrBackupSource -Path $side.Path -Catalog $Catalog -Protection $protection
        }
        return (New-IbrViewerComparison -First $sources[0] -Second $sources[1] -Catalog $Catalog)
    }
    finally { foreach ($password in $FirstPassword, $SecondPassword) { if ($null -ne $password) { $password.Dispose() } } }
}

function Get-IbrViewerCompareDetail {
    <#
    .SYNOPSIS
        Lines of the sheet of a compared object: Properties, Assignments and a message when there is
        nothing to compare.
    #>
    param([Parameter(Mandatory = $true)]$Comparison, [Parameter(Mandatory = $true)][int]$Index, [switch]$ShowContent, [switch]$All)
    $row = $Comparison.Rows[$Index]
    $detail = $Comparison.Details[$Index]
    $first = $(if ($detail.First -ge 0) { $Comparison.First.Backup.Details[$detail.First] } else { $null })
    $second = $(if ($detail.Second -ge 0) { $Comparison.Second.Backup.Details[$detail.Second] } else { $null })
    $properties = @(); $message = ''
    switch ($row.State) {
        'Changed' {
            $properties = @(if ($ShowContent) { $detail.Content } else { $detail.Hidden })
            if (-not @($properties | Where-Object State -NE 'Same').Count) { $message = 'Only the assignments differ.' }
        }
        'Same' { $message = 'The two objects are the same.' }
        'Not compared' { $message = @($detail.Differences) -join "`n" }
        default {
            $only = $(if ($row.State -eq 'Added') { $second } else { $first })
            $lines = [Collections.Generic.List[object]]::new()
            if ($null -ne $only -and $null -ne $only.Envelope) {
                foreach ($name in 'displayName', 'name', 'description') { Add-IbrViewerPropertyRow -Rows $lines -Label (ConvertTo-IbrViewerLabel -Name $name) -Path $name -Value (Get-IbrObjectPropertyOrDefault $only.Envelope.object $name $null) }
                foreach ($line in @(Get-IbrViewerPropertyRow -Detail $only -ShowContent:$ShowContent -References $(if ($row.State -eq 'Added') { $Comparison.Second.Backup.References } else { $Comparison.First.Backup.References }))) { $lines.Add($line) }
            }
            foreach ($line in $lines) {
                $properties += [pscustomobject]@{ State = $row.State; Property = $line.Property; First = $(if ($row.State -eq 'Removed') { $line.Value } else { '' }); Second = $(if ($row.State -eq 'Added') { $line.Value } else { '' }) }
            }
        }
    }
    if (-not $All) { $properties = @($properties | Where-Object State -NE 'Same') }
    $assignments = @(if ($row.State -ne 'Not compared') { Compare-IbrViewerAssignment -First $first -Second $second -FirstReferences $Comparison.First.Backup.References -SecondReferences $Comparison.Second.Backup.References -SameTenant $Comparison.SameTenant -Difference $detail.Differences })
    return [pscustomobject]@{ Properties = $properties; Assignments = $assignments; Message = $message }
}

function Select-IbrViewerCompareRow {
    <#
    .SYNOPSIS
        Compared objects of a menu entry that match the search and the filter.
    #>
    param([AllowEmptyCollection()][object[]]$Row = @(), [string]$Menu = '', [string]$SubMenu = '', [string]$Text = '', [string]$Show = 'Differences')
    foreach ($item in @(Select-IbrViewerRow -Row $Row -Menu $Menu -SubMenu $SubMenu -Text $Text)) {
        if ($Show -eq 'All objects' -or ($Show -eq 'Differences' -and $item.Different) -or $item.State -eq $Show) { $item }
    }
}

function Save-IbrViewerCompareReport {
    <#
    .SYNOPSIS
        Writes the report of a comparison (names, states and property paths, never a value) in a new
        folder under the one chosen by the user. A backup folder is refused: it is never changed.
    #>
    param([Parameter(Mandatory = $true)]$Comparison, [Parameter(Mandatory = $true)][string]$Folder)
    $place = [IO.DirectoryInfo]::new($Folder)
    while ($null -ne $place) {
        if ([IO.File]::Exists([IO.Path]::Combine($place.FullName, 'manifest.json')) -or $place.Name.EndsWith('.partial', [StringComparison]::OrdinalIgnoreCase)) { throw 'This folder belongs to a backup, which is never changed. Choose another folder.' }
        $place = $place.Parent
    }
    $target = [IO.Path]::Combine($Folder, 'Intune-comparison-' + [datetime]::Now.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture))
    if ([IO.Directory]::Exists($target)) { throw 'A report was just written there. Try again in a second.' }
    return (Save-IbrCompareReport -Comparison $Comparison.Engine -Folder $target -Confirm:$false)
}
