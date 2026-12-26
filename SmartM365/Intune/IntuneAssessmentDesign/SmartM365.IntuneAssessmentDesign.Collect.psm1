#Requires -Version 7.5
<#
.SYNOPSIS
    Collection of Smart Intune Assessment & Design: writes one, reads one and checks it. No network call.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Protection.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Privacy.psm1') -Scope Local

$script:IadTypeStates = 'Read', 'Empty', 'Denied', 'Failed', 'NotSupported', 'NotRequested', 'NotInSource'

function New-IadCollection {
    <#
    .SYNOPSIS
        Writes a collection from objects already read. Secret values and script contents are removed
        first. A folder is written, or an encrypted archive when a protection is given: in that case
        no plaintext file is written.
    #>
    [CmdletBinding()]
    param(
        # tenant, createdAt, fictitious, managedPlatforms, groups, types (key, state, reason, objects).
        [Parameter(Mandatory = $true)][psobject]$Source,
        [Parameter(Mandatory = $true)][string]$Path,
        [AllowNull()][psobject]$Protection
    )
    if ($null -eq $Protection -and -not (Test-IadPlaintextAllowed -Tenant $Source.tenant)) {
        throw (New-IadException -ExitCode 5 -Message 'A production collection is always encrypted, and so is a collection of an unknown environment: give a password or a certificate.')
    }
    if (Test-Path -LiteralPath $Path) { throw (New-IadException -Message "The destination already exists: $Path") }
    $catalog = Get-IadCatalog
    $files = [ordered]@{}
    $items = [Collections.Generic.List[object]]::new()
    $states = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($Source.types)) {
        $type = $catalog.types | Where-Object key -EQ $entry.key
        $count = 0
        foreach ($original in @(Get-IadObjectPropertyOrDefault -Object $entry -Name 'objects' -Default @())) {
            if ($null -eq $type) { throw (New-IadException -Message "The type '$($entry.key)' cannot hold objects in this version.") }
            $object = Copy-IadJsonValue -Value $original
            $contents = [Collections.Generic.List[object]]::new()
            foreach ($name in $type.contentProperties) {
                Convert-IadPath -InputObject $object -Path $name -Action {
                    param($value)
                    if ($value -is [string] -and $value) { $summary = ConvertTo-IadContentSummary -Base64 $value; $contents.Add([ordered]@{ path = $name; size = $summary.size; sha256 = $summary.sha256; indicators = $summary.indicators }) }
                }
            }
            foreach ($name in $type.droppedProperties) { Convert-IadPath -InputObject $object -Path $name -Action { } }
            foreach ($name in $type.maskedProperties) { Convert-IadPath -InputObject $object -Path $name -Action { '[masked]' } }
            Remove-IadSecretValue -InputObject $object
            $id = [string]$object.id
            $displayName = Protect-IadText -Text (Get-IadObjectDisplayName -InputObject $object)
            $file = 'items/{0}/{1}_{2}.json' -f $entry.key, (Get-IadSafeFileName -Name $displayName), (Get-IadTextSha256 -Text $id).Substring(0, 8)
            $text = ConvertTo-IadJson -InputObject ([ordered]@{ iad = [ordered]@{ typeKey = $entry.key; id = $id; contents = $contents }; object = $object })
            $files[$file] = $text
            $items.Add([ordered]@{ typeKey = $entry.key; id = $id; displayName = $displayName; file = $file; sha256 = (Get-IadTextSha256 -Text $text) })
            $count++
        }
        $states.Add([ordered]@{ key = $entry.key; state = $entry.state; count = $count; reason = (Get-IadPropertyText -InputObject $entry -Path 'reason') })
    }
    $files['groups.json'] = ConvertTo-IadJson -InputObject @($Source.groups)
    # Published names of the settings used, given by Graph.
    $files['labels.json'] = ConvertTo-IadJson -InputObject (Get-IadObjectPropertyOrDefault -Object $Source -Name 'labels' -Default ([pscustomobject]@{}))
    $manifest = [ordered]@{
        schemaVersion    = (Get-IadToolInfo).CollectionSchemaVersion
        kind             = 'IadCollection'
        collectionId     = 'C-{0}' -f [guid]::NewGuid().ToString('N').Substring(0, 12)
        createdAt        = $Source.createdAt
        toolVersion      = (Get-IadToolInfo).ToolVersion
        catalogVersion   = $catalog.catalogVersion
        fictitious       = [bool](Get-IadObjectPropertyOrDefault -Object $Source -Name 'fictitious' -Default $false)
        tenant           = $Source.tenant
        managedPlatforms = (Get-IadObjectPropertyOrDefault -Object $Source -Name 'managedPlatforms' -Default $null)
        identity         = (Get-IadObjectPropertyOrDefault -Object $Source -Name 'identity' -Default $null)
        importedFrom     = (Get-IadObjectPropertyOrDefault -Object $Source -Name 'importedFrom' -Default '')
        types            = $states
        groups           = [ordered]@{ file = 'groups.json'; sha256 = (Get-IadTextSha256 -Text $files['groups.json']) }
        labels           = [ordered]@{ file = 'labels.json'; sha256 = (Get-IadTextSha256 -Text $files['labels.json']) }
        items            = $items
    }
    # The manifest is written last: a folder without it is not a collection.
    $files['manifest.json'] = ConvertTo-IadJson -InputObject $manifest
    if ($null -ne $Protection) { return (Protect-IadFileSet -Files $files -Protection $Protection -DestinationPath $Path -Metadata @{ kind = 'IadCollection' }).Path }
    foreach ($name in $files.Keys) {
        $target = Join-Path $Path $name
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($target))
        [IO.File]::WriteAllText($target, $files[$name], [Text.UTF8Encoding]::new($false))
    }
    return $Path
}

function Read-IadCollection {
    <#
    .SYNOPSIS
        Reads a collection (folder or .iadenc) and checks it. A damaged object, a type that was not
        read or a file that is not listed is reported in Problems; the rest stays usable.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    if (-not (Test-Path -LiteralPath $Path)) { throw (New-IadException -ExitCode 4 -Message "Collection not found: $Path") }
    $encrypted = Test-Path -LiteralPath $Path -PathType Leaf
    $full = (Resolve-Path -LiteralPath $Path).ProviderPath
    $content = if ($encrypted) { Open-IadArchiveContent -Path $full -Protection $Protection } else { Get-IadFolderContent -Path $full }
    try {
        if ($null -eq (Get-IadContentFile -Content $content -RelativePath 'manifest.json')) { throw (New-IadException -ExitCode 4 -Message 'This is not a collection of this tool: manifest.json is missing.') }
        try { $manifest = Read-IadContentJson -Content $content -RelativePath 'manifest.json' } catch { throw (New-IadException -ExitCode 4 -Message ('The manifest of the collection is damaged: ' + $_.Exception.Message)) }
        if ((Get-IadPropertyText -InputObject $manifest -Path 'kind') -cne 'IadCollection') { throw (New-IadException -ExitCode 4 -Message 'This is not a collection of this tool.') }
        $schema = 0
        $current = (Get-IadToolInfo).CollectionSchemaVersion
        if (-not [int]::TryParse((Get-IadPropertyText -InputObject $manifest -Path 'schemaVersion'), [ref]$schema) -or $schema -lt 1) { throw (New-IadException -ExitCode 4 -Message 'The format version of the collection is not valid.') }
        if ($schema -gt $current) { throw (New-IadException -ExitCode 4 -Message "The collection uses format $schema, newer than this tool ($current): update the tool.") }
        # An empty tenant has no item and no group: only the names are needed.
        foreach ($name in 'collectionId', 'createdAt', 'tenant', 'types', 'items', 'groups') { if ($null -eq $manifest.PSObject.Properties[$name] -or ($null -eq $manifest.$name -and $name -notin 'items', 'groups')) { throw (New-IadException -ExitCode 4 -Message "The manifest of the collection is damaged: '$name' is missing.") } }

        $problems = [Collections.Generic.List[object]]::new()
        $catalog = Get-IadCatalog
        $types = [ordered]@{}
        foreach ($type in $catalog.types) {
            $entry = @($manifest.types | Where-Object { (Get-IadPropertyText -InputObject $_ -Path 'key') -ceq $type.key })
            $state = if ($entry.Count -eq 1) { Get-IadPropertyText -InputObject $entry[0] -Path 'state' } else { 'Missing' }
            if ($state -cnotin $script:IadTypeStates -and $state -cne 'Missing') { $state = 'Failed' }
            $types[$type.key] = [pscustomobject]@{ Key = $type.key; State = $state; Count = 0; Damaged = 0; Reason = $(if ($entry.Count -eq 1) { Get-IadPropertyText -InputObject $entry[0] -Path 'reason' } else { '' }) }
            if ($state -cin 'Denied', 'Failed', 'Missing') { $problems.Add([pscustomobject]@{ code = 'Type' + $state; typeKey = $type.key; name = ''; detail = $types[$type.key].Reason }) }
        }
        $names = @($manifest.items | ForEach-Object { Get-IadPropertyText -InputObject $_ -Path 'file' }) + 'groups.json' + 'labels.json'
        $hashes = Get-IadContentSha256 -Content $content -RelativePath $names -KeepJson
        $objects = [Collections.Generic.List[object]]::new()
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($item in @($manifest.items)) {
            $key = Get-IadPropertyText -InputObject $item -Path 'typeKey'
            $name = Get-IadPropertyText -InputObject $item -Path 'displayName'
            $file = Get-IadPropertyText -InputObject $item -Path 'file'
            $type = $catalog.types | Where-Object key -CEQ $key
            if ($null -eq $type) { $problems.Add([pscustomobject]@{ code = 'UnknownType'; typeKey = $key; name = $name; detail = '' }); continue }
            $cause = ''
            $envelope = $null
            if (-not $file -or -not $seen.Add($file)) { $cause = 'listed twice, or without a file' }
            elseif (-not $hashes.ContainsKey($file)) { $cause = 'file missing' }
            elseif ($hashes[$file] -ne (Get-IadPropertyText -InputObject $item -Path 'sha256')) { $cause = 'file changed or damaged (SHA-256)' }
            else {
                try { $envelope = Read-IadContentJson -Content $content -RelativePath $file } catch { $cause = 'file not readable' }
                if (-not $cause) { $cause = Test-IadEnvelope -Envelope $envelope -Type $type -Id (Get-IadPropertyText -InputObject $item -Path 'id') }
            }
            if ($cause) {
                $types[$key].Damaged++
                $problems.Add([pscustomobject]@{ code = 'DamagedObject'; typeKey = $key; name = $name; detail = $cause })
                continue
            }
            $types[$key].Count++
            $objects.Add([pscustomobject]@{ TypeKey = $key; Id = [string]$envelope.iad.id; Name = (Protect-IadText -Text (Get-IadObjectDisplayName -InputObject $envelope.object)); Object = $envelope.object; Contents = @(Get-IadObjectPropertyOrDefault -Object $envelope.iad -Name 'contents' -Default @()) })
        }
        foreach ($type in $catalog.types) {
            $state = $types[$type.key]
            $entry = @($manifest.types | Where-Object { (Get-IadPropertyText -InputObject $_ -Path 'key') -ceq $type.key })
            if ($entry.Count -ne 1) { continue }
            $declared = 0
            [void][int]::TryParse((Get-IadPropertyText -InputObject $entry[0] -Path 'count'), [ref]$declared)
            $listed = $state.Count + $state.Damaged
            $emptyRead = $state.State -ceq 'Read' -and $declared -eq 0
            if ($declared -ne $listed -or $emptyRead -or ($listed -gt 0 -and $state.State -cnotin 'Read', 'Denied', 'Failed')) {
                $state.Damaged += [Math]::Max(1, $declared - $listed)
                $problems.Add([pscustomobject]@{ code = 'CountMismatch'; typeKey = $type.key; name = ''; detail = "$declared / $listed" })
            }
        }
        $groups = @{}
        if ($hashes.ContainsKey('groups.json') -and $hashes['groups.json'] -eq (Get-IadPropertyText -InputObject $manifest -Path 'groups.sha256')) {
            foreach ($group in @(Read-IadContentJson -Content $content -RelativePath 'groups.json')) { if ($null -ne $group) { $groups[[string]$group.id] = $group } }
        }
        else { $problems.Add([pscustomobject]@{ code = 'DamagedGroups'; typeKey = ''; name = 'groups.json'; detail = '' }) }
        $labels = @{}
        if ($hashes.ContainsKey('labels.json') -and $hashes['labels.json'] -eq (Get-IadPropertyText -InputObject $manifest -Path 'labels.sha256')) {
            foreach ($property in (Read-IadContentJson -Content $content -RelativePath 'labels.json').PSObject.Properties) { $labels[$property.Name] = $property.Value }
        }
        else { $problems.Add([pscustomobject]@{ code = 'DamagedLabels'; typeKey = ''; name = 'labels.json'; detail = '' }) }
        foreach ($name in $content.Names) { if ($name -notin 'manifest.json', 'groups.json', 'labels.json' -and -not $seen.Contains($name)) { $problems.Add([pscustomobject]@{ code = 'UnlistedFile'; typeKey = ''; name = $name; detail = '' }) } }

        return [pscustomobject]@{
            Manifest = $manifest; Encrypted = $encrypted; Types = $types; Objects = $objects.ToArray(); Groups = $groups; Labels = $labels; Problems = $problems.ToArray()
            Fictitious = ((Get-IadObjectPropertyOrDefault -Object $manifest -Name 'fictitious' -Default $false) -eq $true)
            Incomplete = (@($problems | Where-Object code -NotIn 'UnlistedFile', 'DamagedLabels').Count -gt 0)
        }
    }
    finally { Close-IadCollectionContent -Content $content }
}

function Test-IadEnvelope {
    <#
    .SYNOPSIS
        Checks an object file. Returns the cause of the problem, or an empty text.
    #>
    [OutputType([string])]
    param([AllowNull()]$Envelope, [Parameter(Mandatory = $true)]$Type, [string]$Id)
    $object = Get-IadObjectPropertyOrDefault -Object $Envelope -Name 'object' -Default $null
    if ($null -eq $object -or (Get-IadPropertyText -InputObject $Envelope -Path 'iad.typeKey') -cne $Type.key) { return 'not the expected type' }
    if (-not $Id -or (Get-IadPropertyText -InputObject $Envelope -Path 'iad.id') -cne $Id -or (Get-IadPropertyText -InputObject $object -Path 'id') -cne $Id) { return 'not the expected id' }
    foreach ($name in @($Type.requiredLists)) {
        $property = $object.PSObject.Properties[$name]
        if ($null -eq $property -or $null -eq $property.Value -or $property.Value -isnot [Collections.IList]) { return "list '$name' missing" }
    }
    return ''
}

Export-ModuleMember -Function 'New-IadCollection', 'Read-IadCollection'
