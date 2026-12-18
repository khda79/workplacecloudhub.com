#Requires -Version 7.5
<#
.SYNOPSIS
    Loads and validates the Smart Intune Backup & Recovery type catalog, and evaluates
    the catalog rules (partitions, exclusions, flags) on Graph objects.

.DESCRIPTION
    A broken catalog stops the tool. supportValidated is the only level used at run time
    to allow future writes; it must stay None until a recorded restore test provides
    validationEvidence.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local

$script:IbrSupportRank = @{ None = 0; ExportOnly = 1; Partial = 2; Full = 3 }
$script:IbrSupportTargets = @('Full', 'Partial', 'ExportOnly')
$script:IbrRequiredTypeFields = @(
    'key', 'matrixId', 'displayName', 'domain', 'adapter', 'api', 'endpoints', 'itemRead', 'children', 'assignments',
    'contentFiles', 'flags', 'excludeWhen', 'matchKey', 'generatedProperties', 'secretProperties', 'references',
    'referenceKind', 'readPermissions', 'writePermissions', 'restoreLayer', 'supportTarget', 'supportValidated', 'knownLimitations'
)

function Get-IbrCatalogProperty {
    param($Object, [string]$Name, $Default = $null)
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property) { return $Default }
    return $property.Value
}

function Test-IbrCatalog {
    <#
    .SYNOPSIS
        Returns the list of catalog errors (empty when the catalog is valid).
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        # Adapter names that are registered; when empty, adapter names are not checked.
        [string[]]$KnownAdapters = @()
    )

    $errors = [Collections.Generic.List[string]]::new()
    $version = [string](Get-IbrCatalogProperty $Catalog 'catalogVersion' '')
    if ($version -notmatch '^\d+\.\d+\.\d+$') { $errors.Add("catalogVersion '$version' is not a MAJOR.MINOR.PATCH version.") }
    $types = @(Get-IbrCatalogProperty $Catalog 'types' @())
    if ($types.Count -eq 0) { $errors.Add('The catalog has no types.'); return [string[]]$errors.ToArray() }

    $externalKinds = @(Get-IbrCatalogProperty $Catalog 'externalReferenceKinds' @())
    $keys = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $matrixIds = [Collections.Generic.HashSet[int]]::new()
    $kinds = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($kind in $externalKinds) { [void]$kinds.Add([string]$kind) }
    foreach ($type in $types) {
        $kind = [string](Get-IbrCatalogProperty $type 'referenceKind' '')
        if ($kind) { [void]$kinds.Add($kind) }
    }

    $endpointOwners = @{}
    foreach ($type in $types) {
        $key = [string](Get-IbrCatalogProperty $type 'key' '')
        $label = if ($key) { $key } else { '<no key>' }
        $missing = @($script:IbrRequiredTypeFields | Where-Object { $null -eq $type.PSObject.Properties[$_] })
        if ($missing.Count -gt 0) { $errors.Add(("Type {0}: missing fields {1}." -f $label, ($missing -join ', '))); continue }

        if ($key -notmatch '^[A-Za-z][A-Za-z0-9]+$') { $errors.Add("Type ${label}: key must be alphanumeric.") }
        if (-not $keys.Add($key)) { $errors.Add("Type ${label}: duplicate key.") }
        if (-not $matrixIds.Add([int]$type.matrixId)) { $errors.Add("Type ${label}: duplicate matrixId $($type.matrixId).") }
        if ($KnownAdapters.Count -gt 0 -and [string]$type.adapter -notin $KnownAdapters) { $errors.Add("Type ${label}: unknown adapter '$($type.adapter)'.") }
        if ([string]$type.api -notin @('beta', 'v1.0')) { $errors.Add("Type ${label}: api must be beta or v1.0.") }
        if ([int]$type.restoreLayer -lt 1 -or [int]$type.restoreLayer -gt 9) { $errors.Add("Type ${label}: restoreLayer must be between 1 and 9.") }
        if (@($type.matchKey).Count -eq 0) { $errors.Add("Type ${label}: matchKey is empty.") }
        if (@($type.readPermissions).Count -eq 0) { $errors.Add("Type ${label}: readPermissions is empty.") }

        $target = [string]$type.supportTarget
        $validated = [string]$type.supportValidated
        if ($target -notin $script:IbrSupportTargets) { $errors.Add("Type ${label}: supportTarget '$target' must be Full, Partial or ExportOnly.") }
        if (-not $script:IbrSupportRank.ContainsKey($validated)) { $errors.Add("Type ${label}: supportValidated '$validated' must be None, ExportOnly, Partial or Full.") }
        elseif ($validated -ne 'None') {
            $evidence = [string](Get-IbrCatalogProperty $type 'validationEvidence' '')
            if (-not $evidence) { $errors.Add("Type ${label}: supportValidated $validated requires validationEvidence (recorded restore test).") }
            if ($script:IbrSupportTargets -contains $target -and $script:IbrSupportRank[$validated] -gt $script:IbrSupportRank[$target]) {
                $errors.Add("Type ${label}: supportValidated $validated is above supportTarget $target.")
            }
        }

        $endpoints = @($type.endpoints)
        if ($endpoints.Count -eq 0) { $errors.Add("Type ${label}: no endpoint.") }
        foreach ($endpoint in $endpoints) {
            $path = [string](Get-IbrCatalogProperty $endpoint 'path' '')
            if (-not $path.StartsWith('/') -or $path.Contains('?')) { $errors.Add("Type ${label}: endpoint path '$path' must start with / and contain no query.") ; continue }
            $endpointKey = '{0} {1}' -f $type.api, $path
            if (-not $endpointOwners.ContainsKey($endpointKey)) { $endpointOwners[$endpointKey] = [Collections.Generic.List[object]]::new() }
            $endpointOwners[$endpointKey].Add($type)
        }

        foreach ($reference in @($type.references)) {
            $refKind = [string](Get-IbrCatalogProperty $reference 'kind' '')
            $refPath = [string](Get-IbrCatalogProperty $reference 'path' '')
            if (-not $refPath) { $errors.Add("Type ${label}: reference without path.") }
            if (-not $kinds.Contains($refKind)) { $errors.Add("Type ${label}: reference kind '$refKind' is not provided by any type or external kind.") }
        }
        foreach ($navigation in @(Get-IbrCatalogProperty $type 'navigationReferences' @())) {
            if (-not $kinds.Contains([string]$navigation.kind)) { $errors.Add("Type ${label}: navigation reference kind '$($navigation.kind)' is unknown.") }
        }
        foreach ($content in @($type.contentFiles)) {
            if (-not [string](Get-IbrCatalogProperty $content 'path' '') -or -not [string](Get-IbrCatalogProperty $content 'extension' '')) { $errors.Add("Type ${label}: content file entries need path and extension.") }
        }
        foreach ($child in @($type.children)) {
            if (-not [string](Get-IbrCatalogProperty $child 'name' '') -or -not [string](Get-IbrCatalogProperty $child 'path' '')) { $errors.Add("Type ${label}: children entries need name and path.") }
        }
        foreach ($rule in @($type.excludeWhen)) {
            if (-not [string](Get-IbrCatalogProperty $rule 'reason' '')) { $errors.Add("Type ${label}: excludeWhen rules need a reason.") }
        }
        foreach ($path in @($type.matchKey) + @($type.generatedProperties) + @($type.secretProperties)) {
            try { [void](Split-IbrObjectPath -Path ([string]$path)) } catch { $errors.Add("Type ${label}: invalid path '$path'.") }
        }
    }

    foreach ($endpointKey in $endpointOwners.Keys) {
        $owners = @($endpointOwners[$endpointKey])
        if ($owners.Count -lt 2) { continue }
        foreach ($owner in $owners) {
            if ($null -eq (Get-IbrCatalogProperty $owner 'partition')) { $errors.Add(("Endpoint {0} is shared by {1}: type {2} needs a partition." -f $endpointKey, (($owners | ForEach-Object key) -join ', '), $owner.key)) }
        }
        $literals = @{}
        foreach ($owner in $owners) {
            $partition = Get-IbrCatalogProperty $owner 'partition'
            if ($null -eq $partition) { continue }
            foreach ($value in @(Get-IbrCatalogProperty $partition 'include' @())) {
                if ($literals.ContainsKey($value)) { $errors.Add("Endpoint ${endpointKey}: partition value '$value' is included by $($literals[$value]) and $($owner.key).") }
                else { $literals[$value] = $owner.key }
            }
        }
    }
    return [string[]]$errors.ToArray()
}

function Import-IbrCatalog {
    <#
    .SYNOPSIS
        Reads and validates the catalog; throws when it is invalid.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [string[]]$KnownAdapters = @()
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Catalog not found: $Path" }
    $catalog = Read-IbrJsonFile -Path $Path
    $errors = @(Test-IbrCatalog -Catalog $catalog -KnownAdapters $KnownAdapters)
    if ($errors.Count -gt 0) { throw ("Catalog '{0}' is invalid:`n - {1}" -f $Path, ($errors -join "`n - ")) }
    return $catalog
}

function Select-IbrCatalogType {
    <#
    .SYNOPSIS
        Returns the catalog types selected by key and/or domain (all types when nothing is given).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [string[]]$Key = @(),
        [string[]]$Domain = @()
    )

    $types = @($Catalog.types)
    foreach ($requested in $Key) {
        if (-not ($types | Where-Object { $_.key -eq $requested })) { throw ("Unknown type '{0}'. Known types: {1}" -f $requested, (($types | ForEach-Object key) -join ', ')) }
    }
    foreach ($requested in $Domain) {
        if (-not ($types | Where-Object { $_.domain -eq $requested })) { throw ("Unknown domain '{0}'. Known domains: {1}" -f $requested, ((@($types | ForEach-Object domain) | Select-Object -Unique) -join ', ')) }
    }
    if ($Key.Count -eq 0 -and $Domain.Count -eq 0) { return $types }
    return @($types | Where-Object { $_.key -in $Key -or $_.domain -in $Domain })
}

function Test-IbrRuleValue {
    param($Item, [string]$Path, $Expected)
    foreach ($entry in @(Get-IbrPathValue -InputObject $Item -Path $Path)) {
        if ($null -eq $entry.Value -and $null -eq $Expected) { return $true }
        if ($null -eq $entry.Value -or $null -eq $Expected) { continue }
        if ($Expected -is [bool] -or $entry.Value -is [bool]) {
            if ([string]$entry.Value -eq [string]$Expected) { return $true }
            continue
        }
        if ([string]$entry.Value -ceq [string]$Expected) { return $true }
    }
    return $false
}

function Test-IbrPartitionMatch {
    <#
    .SYNOPSIS
        Returns $true when the item belongs to the type according to its partition (wildcards allowed).
        A missing partition property is evaluated as an empty string.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)]$Item)

    $partition = Get-IbrCatalogProperty $Type 'partition'
    if ($null -eq $partition) { return $true }
    $value = Get-IbrPropertyText -InputObject $Item -Path ([string]$partition.path)
    $include = @(Get-IbrCatalogProperty $partition 'include' @())
    $exclude = @(Get-IbrCatalogProperty $partition 'exclude' @())
    if ($include.Count -gt 0 -and -not @($include | Where-Object { $value -like $_ }).Count) { return $false }
    if (@($exclude | Where-Object { $value -like $_ }).Count) { return $false }
    return $true
}

function Get-IbrExclusionReason {
    <#
    .SYNOPSIS
        Returns the reason of the first matching excludeWhen rule, or an empty string.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)]$Item)

    foreach ($rule in @($Type.excludeWhen)) {
        if (Test-IbrRuleValue -Item $Item -Path ([string]$rule.path) -Expected $rule.equals) { return [string]$rule.reason }
    }
    return ''
}

function Get-IbrItemFlag {
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)]$Item)

    $flags = [Collections.Generic.List[string]]::new()
    foreach ($rule in @($Type.flags)) {
        if (Test-IbrRuleValue -Item $Item -Path ([string]$rule.path) -Expected $rule.equals) { $flags.Add([string]$rule.flag) }
    }
    return [string[]]$flags.ToArray()
}

function Get-IbrEndpointGroup {
    <#
    .SYNOPSIS
        Groups types by endpoint (api + path). Each group lists every catalog type that reads
        the endpoint (used for partitions) and the selected ones (used for export).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][object[]]$SelectedTypes
    )

    $selectedKeys = @($SelectedTypes | ForEach-Object key)
    $groups = [ordered]@{}
    foreach ($type in @($Catalog.types)) {
        foreach ($endpoint in @($type.endpoints)) {
            $groupKey = '{0} {1}' -f $type.api, $endpoint.path
            if (-not $groups.Contains($groupKey)) {
                $groups[$groupKey] = [pscustomobject]@{ Key = $groupKey; Api = [string]$type.api; Path = [string]$endpoint.path; Types = [Collections.Generic.List[object]]::new(); Selected = [Collections.Generic.List[object]]::new() }
            }
            $groups[$groupKey].Types.Add($type)
            if ($type.key -in $selectedKeys) { $groups[$groupKey].Selected.Add($type) }
        }
    }
    return @($groups.Values | Where-Object { $_.Selected.Count -gt 0 })
}

function Get-IbrRequiredReadPermission {
    <#
    .SYNOPSIS
        Returns the delegated read permissions needed to back up the selected types.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][object[]]$Types)

    $permissions = [Collections.Generic.SortedSet[string]]::new([StringComparer]::Ordinal)
    foreach ($type in $Types) { foreach ($permission in @($type.readPermissions)) { [void]$permissions.Add([string]$permission) } }
    # Group names are saved with assignments so groups can be mapped during a cross-tenant restore.
    [void]$permissions.Add('Group.Read.All')
    return [string[]]@($permissions)
}

Export-ModuleMember -Function @(
    'Test-IbrCatalog', 'Import-IbrCatalog', 'Select-IbrCatalogType', 'Test-IbrPartitionMatch',
    'Get-IbrExclusionReason', 'Get-IbrItemFlag', 'Get-IbrEndpointGroup', 'Get-IbrRequiredReadPermission'
)
