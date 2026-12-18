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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAdyH6tvosuJlUY
# 3RFpAP+jTmZR0gcCy+vG4VKuqk7CsaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIKsQBH+mjTVivKCGWnOp6PeRrmkmU32b9154t9OYFshVMA0GCSqG
# SIb3DQEBAQUABIIBgE2ZDfzEIGcP8NLnpQ88WzL15gBalGWFrO63fvujfUYdmDbc
# coPkqp4jgEIJVITpXkKDpwrwsggLR43aoVGn5eW7VHpiHgm3bX+H0CTxlPLGugbK
# iFhnd7rUcYla/GThAoB27BpyG8uIBMb7GKM1CZAjl0+4Utxrn68kPcbKm81Ndx8L
# Qii+efRSV6UmS0+uJ+CyvL5xuVK8yizH2DJILsUZthAT4Pgc5OKk1+ByzjeBUny7
# mRqtX9PC+zCM64KFgO8bBUVRRsRrfg5XXe9w4evWLWIqJ0x4nFkkFtLL/aJYUHLN
# Q79t8Titj/DSrs6xpqeCVh4hPCgcNTEay0aT6bq7Fzmxz56DC1R3Xl93Da8SG8he
# 01haiE6X1FEWnwxpwB0EG2YF2NSzIo6c5CjKvbNMZVlbMfkWx8q00P3+YN+xcHRy
# yIJ/AAgPfdF20/s01q4uRxbmraR9HhjdUvZ+dUtc1+bhet5FPiohpOcMYP40DCmk
# 3SIClxGg2lbYb3cYhaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMTgwOTIx
# MzhaMC8GCSqGSIb3DQEJBDEiBCAwk6GIII8xjp5H/vfmJXNW+QtIyLc1EHcMOwxi
# ADDDqzANBgkqhkiG9w0BAQEFAASCAgAgQ71pGAYraE+hA7GlVQ3kxOUykB+zn8HR
# BUwaxM8zbiLqPcHxUWddti+0vuqUIe9GJyWRhGqV20tc9yQ4/NZyLzipZ9iJzLat
# JlU1sUTrHA8mOvvq9tS/NpFZDgO0gGBBxB4B52QsSqC9Fp0DXYmmGt+qrC27cyHf
# B7P/2eQ9PBssEet9FgPu4hZsY32UYV4RFDaaejv0XqnUe7+RvHjht1ipCqqqu/hI
# ZRtgsyrGnmXa8PnLHkOuJhDnWBkLRMA0L+k1xVSaN93iIwoVN1j62s7zNq8Ve/w7
# iDn/a52JWVO9p0C2C50BDppdM1k3RK7Mw1IECrXEiFBpvc/7QdhBaBTHPE/ykQ9e
# SsJPRiyOJlpcS8I5U+bvdQ9nHahZdJvwBsokyhLFGZ/sywoyBK50v9q8Pe4IRpsH
# sb6XcN0vhcFxpUCRWjDMENd9ZZRnXdEtKBOvmMnLojlcQAtnV1yiEWLqzX/+jE67
# xTZwMjKXYHi/y/D28TZMwPr3XRUeTaUCnrgQ/ICGJNfu4Po5CaBHZnC4+3W3N+5e
# mz5tbKhUYTNN62dvmrBF8VjwX6eYN54B6T80BEDQu22kyWL4hWHepO2NRebN0Wfw
# uJ2M/jb+/6lFkve4EFZruzJafXnJ6g9GThxX8CrX0kOq4KoB28oxr6cH9q2raGiU
# 6Zt5ZpU3qA==
# SIG # End signature block
