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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAwYjny+MCu/Mh4
# f995tJIBp00QrkJd0bZ9N69TBUd/DaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIJdNsrYLIe9YydoHoJ6h4ZN15vb7f9bZYh7e0hOpz39VMA0GCSqG
# SIb3DQEBAQUABIIBgG3Cgh5myZIwj0gE7O+tLQI4dgGrgLq3sPxR1A3U5LC1txhx
# QtEqEFFFxMJZKFTW19FSFQQoT9ll/PgeSO410udc28+eZFnkx93bJfnmwWxi8N6s
# S4jwOaawmTV4EawjMoYKa+xDhQeZ6a+Ux8MQKbIZaNfSvoumDuccMwH9fFoLk+2H
# yyChIiMHnopst2BcyKMN6SvgL/Y8StZ8US0C0SdCoeG+mQ4/WgMTLZdClaeMOD+P
# x0YE34zd56DfXINyIUstuorTcneOu/x6d0AXhDnV+sxDc9TJZcXcnXVcnSkcSvEA
# 7dSGFkKEzZ2B3i/kw3orxnIkFr50Z8088l8Kh/4rmrDuiiP3iDv81gUbA4hAL3qV
# /sRgHZlD1/y0AVb2YHRTxRICT1kcbqPyTud4NS9i/CWn4Z9VQ6CtNyFNr8meoCjy
# wNUEpe56BC2SGg9ea8A0FtumECWiaC2lw2Boa5JQ/+mHIwZERmd5K+E+g9B1N0tH
# cgeGeQ14OJSOhUjfF6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTNaMC8GCSqGSIb3DQEJBDEiBCD/qOiSfPHlhBnAYz7A8pYVgWWlDTPRFM4u3bUd
# gTkpSzANBgkqhkiG9w0BAQEFAASCAgA//l7m1bekZd3frpvhXJRDqv4JXCy+Bts5
# lsDGba9Gr9i1yRsltKa+6elU2WixEKBvCGxFcdOL4Pelb+UfEipAoL48XhdT7cQm
# QDXk/7LHPuajCO7a/jNPJh37OHJn1VG/ThtjTNv02tu7dKLoRVDijxA9e2wgTU3M
# uCcbHjFsQbgp9WdHXWXR8aCbD4iwyIGX8s7lGffEi+2uMSa/QZZL3Fu1rjuOMvLE
# +vHT27EbnAYZD/7UPg5BJwwHJTS/iF6POhccOUEBQokABLbhFco7jK06OgIYmcrd
# E5yvOalEvmXF+ZVe+W2gdHHeyX0lTglI1jxMRFzvXn8ila7tjDTffI29uz1Pqu5S
# x2T0K2Kd1x/dG3q7ksS+vlJmlW9e8LWjD62rbCRaP+LMf5ce2YChhePfV9rgSe9s
# njP6x98KNoEISyzaqnPqvNA87LN6RPqA1dx9Gvf1wWh7yCLuVefXJUpIQMF7pRjU
# 7MSqQWQ2dSyGpKxYS5YD4q0SODBEnZBOIkRdisUG6wCqLAnEINs9ok461Zfmz1gO
# voBq8M3EUOj0K0BLXquEpdTH60Ns3dUeB/DkKaSfK82qGR2f1Udj16EDUJ1EydtK
# RlT9R3Tl/CLI+mcvjnXlI2AR3bYUINLrVeht+l1eFUp0LhHM81com3XHbmBBvJ6h
# R/yCDNGgGA==
# SIG # End signature block
