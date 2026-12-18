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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDkLFkVOezez2LH
# EouybyhM2Y/W7/AFj0sPcrGJMIZCxKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILJh4SeVsjcQVRS0HYj4nqtXyvUh7A16WR1cBCYlNAOYMA0GCSqG
# SIb3DQEBAQUABIIBgK8X1JfSkZx/JGGkggyWGbY8KlvOajF2OKPpmz8Hrmh4ueik
# 18F81nUQ++NE1ghmWjJHXSFTDhEOj10ZkAQe4uYUJf1tM2x2154siwXVjpTvsAzi
# 6rj217q52cNdNFZhK2+iJ2vsE3Z/hC4Iy2Ox6vVtwENeXeRocJMW03Nn73SEp/GL
# P2Xh2FoTQjshqTg3qjZnzhLt1OVGVzPk2ZLy9jBcVV6/J0tSRKam8xO6cnuH51cV
# CmNXkjFqcof79v9CV/R7uS0X/drygdVeV7Ggvc1RsE7ausVOymKjECD6DdM7t5zJ
# RrVjcJ31f4M2Xfz78H4ZKhO2iQoDsHNlhZiN71vDbi76J0lpovky3W0XhA8hN/it
# mjl8g3Lwn2l/E1Ihb9E7o6Khg39YwrWesI0+7NINkNqovsCigRl5/OMe9YScKlHU
# 6a5F3Gq1zGH9rIpOJGE9UEgdf4p5yf5kDVm4ZUJgteTWYDBl8G1FWkY+sN8qpsK1
# 2kzb/+ze230Kq7lb0aGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMTgwOTIx
# MzZaMC8GCSqGSIb3DQEJBDEiBCD46A4sF+OIpQUoypyx85gJzLOrWstnyPHU+VGv
# PdYWTTANBgkqhkiG9w0BAQEFAASCAgBocQUh8b9X9Y04cMw65m00kQdq65QfCOw2
# YNIVcsZdFvuWb3GbWlmo8SSZYdvA4xckdPXs/9oGYf3J8Cv/e+TgWtqAqWIbUxO1
# wqKCZtteYG56ikFhZewcau5kD0RapbgaTjq4oPE9f6IJsBHtPYQMR2Z6Tu08Igw6
# ZPYj0JHNkLQUE+ndJee9YjeCsfkbp6gMHLgdZT+Af3DrIez46g2j8bhjQcRpW62s
# px3WDcVzvFSYpxNh5U+sdOjNkkACKKWaGqNHTcjkdmr3bIhJ8aaZO4s4qaABpkmr
# iCaPppZpfaCZugADeN5qTf20lVqO002GA8NHUFVzyx+MiQtVDG/XF9SxXfT3rtgC
# EEeMSigqnvLQu/xhq3MVp4UO5YwR1TDjRACldudSwOhkNP9n8Pl1u8NvZef+ia5q
# PZjwYoKP0Bn47GPWvdOduN0Qm/zzJkyJbq6Evs5mOo206maiDENoi1YezpJfHrjC
# 3AHAeXpFRUHC3bbgQvwQW1KJiaO82txo+HOIanUSqzXPG3tubymjlemGI9vLjACO
# 2DDHSRQUcPdQSLFBnof/iasUIY7nQS5W3A+VPJ4O4WZ/yQehENKv/8cxPvNTNukK
# 6x4X2Ny7mU1nTaSjKtpD/1vI6nHH50Hjjv22gsRFXtV+BHXLGt5GRqAF79NF6F4V
# dlIiOUUfew==
# SIG # End signature block
