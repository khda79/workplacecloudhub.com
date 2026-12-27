#Requires -Version 7.5
<#
.SYNOPSIS
    Comparison engine of Smart Intune Backup & Recovery: normalized object comparison,
    post-restore validation status (Verified / Partial / Failed) and assignment comparison.

.DESCRIPTION
    Objects are normalized with ConvertTo-IbrComparable (generated properties, OData links
    and key order removed), then compared property by property. A property missing on one
    side equals a null or empty value on the other side. Arrays are equal when they hold the
    same elements in any order; otherwise elements are compared by position.

    The same engine is used by post-restore validation and by Compare (backup to tenant,
    backup to backup). This module performs no network call.

.VERSION
    0.2.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
$appRoot = $PSScriptRoot
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $appRoot -ChildPath 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Scope Local

function Test-IbrEmptyValue {
    param($Value)
    if ($null -eq $Value) { return $true }
    if ($Value -is [string]) { return $Value.Length -eq 0 }
    if ($Value -is [Collections.IList]) { return $Value.Count -eq 0 }
    return $false
}

function ConvertTo-IbrScalarText {
    param($Value)
    if ($null -eq $Value) { return 'null' }
    if ($Value -is [bool]) { return $Value.ToString().ToLowerInvariant() }
    if ($Value -is [string]) { return 's:' + $Value }
    if ($Value -is [ValueType]) { return 'n:' + ([decimal]$Value).ToString([Globalization.CultureInfo]::InvariantCulture) }
    return 'j:' + (ConvertTo-Json -InputObject $Value -Depth 100 -Compress)
}

function Test-IbrComplexValue {
    param($Value)
    return ($null -ne $Value -and $Value -isnot [string] -and $Value -isnot [ValueType])
}

# Declared Graph types of properties that are not polymorphic (no derived type): Graph may omit
# an @odata.type annotation equal to the declared type (minimal metadata). Only an annotation
# present on one side and equal to this declared type is treated as equivalent to its absence.
$script:IbrODataDeclaredType = @{
    choiceSettingValue               = '#microsoft.graph.deviceManagementConfigurationChoiceSettingValue'
    choiceSettingCollectionValue     = '#microsoft.graph.deviceManagementConfigurationChoiceSettingValue'
    groupSettingValue                = '#microsoft.graph.deviceManagementConfigurationGroupSettingValue'
    groupSettingCollectionValue      = '#microsoft.graph.deviceManagementConfigurationGroupSettingValue'
    settingInstanceTemplateReference = '#microsoft.graph.deviceManagementConfigurationSettingInstanceTemplateReference'
    settingValueTemplateReference    = '#microsoft.graph.deviceManagementConfigurationSettingValueTemplateReference'
}

function Get-IbrODataDeclaredType {
    <#
    .SYNOPSIS
        Declared type of the property at the end of a comparison path (index removed), or an
        empty string when the property is polymorphic or unknown.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowEmptyString()][string]$Path)
    $name = [regex]::Replace($Path, '\[\d+\]$', '')
    $name = $name.Substring($name.LastIndexOf('.') + 1)
    if ($script:IbrODataDeclaredType.ContainsKey($name)) { return [string]$script:IbrODataDeclaredType[$name] }
    return ''
}

function Compare-IbrValue {
    param($Left, $Right, [string]$Path, [Collections.Generic.List[object]]$Differences, [Collections.Generic.List[string]]$Normalized)

    if ((Test-IbrEmptyValue $Left) -and (Test-IbrEmptyValue $Right)) { return }
    $leftList = $Left -is [Collections.IList]
    $rightList = $Right -is [Collections.IList]
    if ($leftList -and $rightList) {
        $leftTexts = @($Left | ForEach-Object { ConvertTo-Json -InputObject $_ -Depth 100 -Compress })
        $rightTexts = @($Right | ForEach-Object { ConvertTo-Json -InputObject $_ -Depth 100 -Compress })
        if ($leftTexts.Count -eq $rightTexts.Count -and (@(Compare-Object -ReferenceObject $leftTexts -DifferenceObject $rightTexts -CaseSensitive).Count -eq 0)) { return }
        $max = [Math]::Max($Left.Count, $Right.Count)
        for ($index = 0; $index -lt $max; $index++) {
            $childPath = '{0}[{1}]' -f $Path, $index
            if ($index -ge $Left.Count) { $Differences.Add([pscustomobject][ordered]@{ path = $childPath; kind = 'Extra' }); continue }
            if ($index -ge $Right.Count) { $Differences.Add([pscustomobject][ordered]@{ path = $childPath; kind = 'Missing' }); continue }
            Compare-IbrValue -Left $Left[$index] -Right $Right[$index] -Path $childPath -Differences $Differences -Normalized $Normalized
        }
        return
    }
    if ((Test-IbrComplexValue $Left) -and -not $leftList -and (Test-IbrComplexValue $Right) -and -not $rightList) {
        $names = [Collections.Generic.SortedSet[string]]::new([StringComparer]::Ordinal)
        foreach ($property in $Left.PSObject.Properties) { [void]$names.Add($property.Name) }
        foreach ($property in $Right.PSObject.Properties) { [void]$names.Add($property.Name) }
        foreach ($name in $names) {
            $childPath = if ($Path) { '{0}.{1}' -f $Path, $name } else { $name }
            $leftValue = if ($Left.PSObject.Properties[$name]) { $Left.$name } else { $null }
            $rightValue = if ($Right.PSObject.Properties[$name]) { $Right.$name } else { $null }
            if ($name -eq '@odata.type' -and ((Test-IbrEmptyValue $leftValue) -xor (Test-IbrEmptyValue $rightValue))) {
                # Optional annotation: equivalent only when it names the declared, non-polymorphic type.
                $declared = Get-IbrODataDeclaredType -Path $Path
                $present = if (Test-IbrEmptyValue $leftValue) { [string]$rightValue } else { [string]$leftValue }
                if ($declared -and $present -ceq $declared) {
                    if ($null -ne $Normalized) { $Normalized.Add($childPath) }
                    continue
                }
            }
            Compare-IbrValue -Left $leftValue -Right $rightValue -Path $childPath -Differences $Differences -Normalized $Normalized
        }
        return
    }
    if ((ConvertTo-IbrScalarText $Left) -ceq (ConvertTo-IbrScalarText $Right)) { return }
    $kind = if (Test-IbrEmptyValue $Right) { 'Missing' } elseif (Test-IbrEmptyValue $Left) { 'Extra' } else { 'Changed' }
    $Differences.Add([pscustomobject][ordered]@{ path = $(if ($Path) { $Path } else { '(root)' }); kind = $kind })
}

function Compare-IbrObject {
    <#
    .SYNOPSIS
        Compares two objects after normalization for a catalog type. Returns the differences:
        path, kind (Missing = in reference only, Extra = in difference only, Changed). Values are
        never returned, so secrets cannot leak through a comparison report.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowNull()]$ReferenceObject,
        [Parameter(Mandatory = $true)][AllowNull()]$DifferenceObject,
        [Parameter(Mandatory = $true)][psobject]$Type,
        [string[]]$IgnorePath = @(),
        # Receives the paths of the optional @odata.type annotations treated as equivalent.
        [Collections.Generic.List[string]]$Normalized
    )

    $left = if ($null -ne $ReferenceObject) { ConvertTo-IbrComparable -InputObject $ReferenceObject -Type $Type } else { $null }
    $right = if ($null -ne $DifferenceObject) { ConvertTo-IbrComparable -InputObject $DifferenceObject -Type $Type } else { $null }
    if (@($IgnorePath).Count -gt 0) {
        if ($null -ne $left) { Remove-IbrObjectProperty -InputObject $left -Path $IgnorePath -Confirm:$false }
        if ($null -ne $right) { Remove-IbrObjectProperty -InputObject $right -Path $IgnorePath -Confirm:$false }
    }
    $differences = [Collections.Generic.List[object]]::new()
    Compare-IbrValue -Left $left -Right $right -Path '' -Differences $differences -Normalized $Normalized
    return $differences.ToArray()
}

function ConvertTo-IbrGenericPath {
    param([string]$Path)
    return ([regex]::Replace($Path, '\[\d+\]', '[]'))
}

function Test-IbrDocumentedPath {
    <#
    .SYNOPSIS
        Returns $true when a difference path is covered by a documented limitation pattern.
        Patterns use the catalog syntax (a.b[].c) or concrete paths; a trailing * matches children.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowEmptyCollection()][string[]]$Pattern = @())

    $generic = ConvertTo-IbrGenericPath $Path
    foreach ($entry in $Pattern) {
        if (-not $entry) { continue }
        $candidate = ConvertTo-IbrGenericPath $entry
        $escaped = [WildcardPattern]::Escape($candidate).Replace('`*', '*')
        if ($generic -like $escaped -or $generic -like ($escaped + '.*') -or $generic -like ($escaped + '[[]*')) { return $true }
        if ($Path -like ([WildcardPattern]::Escape($entry)) -or $Path.StartsWith($entry + '.') -or $Path.StartsWith($entry + '[')) { return $true }
    }
    return $false
}

function Get-IbrValidationStatus {
    <#
    .SYNOPSIS
        Turns a difference list into Verified, Partial (only documented differences) or Failed.
    #>
    [CmdletBinding()]
    param(
        [AllowEmptyCollection()][object[]]$Difference = @(),
        [AllowEmptyCollection()][string[]]$DocumentedPath = @(),
        [bool]$ObjectFound = $true
    )

    if (-not $ObjectFound) {
        return [pscustomobject][ordered]@{ status = 'Failed'; documented = @(); undocumented = @('(object not found in the target)') }
    }
    $documented = [Collections.Generic.List[string]]::new()
    $undocumented = [Collections.Generic.List[string]]::new()
    foreach ($difference in @($Difference)) {
        $label = '{0} ({1})' -f $difference.path, $difference.kind
        if (Test-IbrDocumentedPath -Path ([string]$difference.path) -Pattern $DocumentedPath) { $documented.Add($label) } else { $undocumented.Add($label) }
    }
    $status = if ($undocumented.Count -gt 0) { 'Failed' } elseif ($documented.Count -gt 0) { 'Partial' } else { 'Verified' }
    return [pscustomobject][ordered]@{ status = $status; documented = @($documented); undocumented = @($undocumented) }
}

function Get-IbrAssignmentKey {
    <#
    .SYNOPSIS
        Logical key of an assignment: target type, group, filter and filter mode, intent. The all-zero
        filter id means no filter, as an empty one (remediations: global-run11, cleanup12 reads).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)]$Assignment)

    $filterId = Get-IbrPropertyText $Assignment 'target.deviceAndAppManagementAssignmentFilterId'
    if ($filterId -eq '00000000-0000-0000-0000-000000000000') { $filterId = '' }
    $parts = @(
        (Get-IbrPropertyText $Assignment 'target.@odata.type'),
        (Get-IbrPropertyText $Assignment 'target.groupId'),
        $filterId,
        (Get-IbrPropertyText $Assignment 'target.deviceAndAppManagementAssignmentFilterType'),
        (Get-IbrPropertyText $Assignment 'intent')
    )
    return ($parts -join '|').ToLowerInvariant()
}

# Parts of an assignment that are not its content: its identity (compared by the key) and what Intune writes itself.
$script:IbrAssignmentIdentity = @('id', 'target', 'intent', 'source', 'sourceId', 'createdDateTime', 'lastModifiedDateTime')

function ConvertTo-IbrAssignmentContentValue {
    # An object without any value ({}, or a type name and nulls only) says the same as null.
    param($Value)
    if ($null -eq $Value -or -not (Test-IbrComplexValue $Value) -or $Value -is [Collections.IList]) { return $Value }
    $filled = @($Value.PSObject.Properties | Where-Object { $_.Name -ne '@odata.type' -and -not (Test-IbrEmptyValue (ConvertTo-IbrAssignmentContentValue -Value $_.Value)) })
    if ($filled.Count -eq 0) { return $null }
    return $Value
}

function Compare-IbrAssignmentContent {
    <#
    .SYNOPSIS
        Compares what an assignment carries besides its target, filter and intent: schedule and
        remediation switch (remediations), app settings, and any other property Graph returns, so
        that an unknown one is reported too. Returns 'path (kind)' texts, never a value.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)]$Expected, [Parameter(Mandatory = $true)]$Actual)

    $names = [Collections.Generic.SortedSet[string]]::new([StringComparer]::Ordinal)
    foreach ($property in @($Expected.PSObject.Properties) + @($Actual.PSObject.Properties)) {
        if ($property.Name -notin $script:IbrAssignmentIdentity -and $property.Name -notlike '*@odata.*') { [void]$names.Add($property.Name) }
    }
    $differences = [Collections.Generic.List[object]]::new()
    foreach ($name in $names) {
        $left = if ($Expected.PSObject.Properties[$name]) { ConvertTo-IbrAssignmentContentValue -Value $Expected.$name } else { $null }
        $right = if ($Actual.PSObject.Properties[$name]) { ConvertTo-IbrAssignmentContentValue -Value $Actual.$name } else { $null }
        Compare-IbrValue -Left $left -Right $right -Path $name -Differences $differences
    }
    foreach ($difference in $differences) { '{0} ({1})' -f $difference.path, $difference.kind }
}

function Get-IbrAssignmentChange {
    <#
    .SYNOPSIS
        Assignments present on both sides (same target, filter and intent) with another content:
        key, expected and actual assignments, differences ('path (kind)').
    #>
    [CmdletBinding()]
    param([AllowNull()][AllowEmptyCollection()][object[]]$Expected = @(), [AllowNull()][AllowEmptyCollection()][object[]]$Actual = @())

    $actualByKey = @{}
    foreach ($entry in @($Actual)) { if ($null -ne $entry) { $key = Get-IbrAssignmentKey -Assignment $entry; if (-not $actualByKey.ContainsKey($key)) { $actualByKey[$key] = $entry } } }
    foreach ($entry in @($Expected)) {
        if ($null -eq $entry) { continue }
        $key = Get-IbrAssignmentKey -Assignment $entry
        if (-not $actualByKey.ContainsKey($key)) { continue }
        $differences = @(Compare-IbrAssignmentContent -Expected $entry -Actual $actualByKey[$key])
        if ($differences.Count -gt 0) { [pscustomobject][ordered]@{ key = $key; expected = $entry; actual = $actualByKey[$key]; differences = $differences } }
    }
}

function Compare-IbrAssignmentSet {
    <#
    .SYNOPSIS
        Compares expected and actual assignment lists. Returns the missing and extra keys (target,
        filter, intent) and, in changed, 'key: paths' for the ones present on both sides with
        another content (schedule, app settings...).
    #>
    [CmdletBinding()]
    param([AllowEmptyCollection()][object[]]$Expected = @(), [AllowEmptyCollection()][object[]]$Actual = @())

    $expectedKeys = @($Expected | Where-Object { $null -ne $_ } | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ } | Sort-Object -Unique)
    $actualKeys = @($Actual | Where-Object { $null -ne $_ } | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ } | Sort-Object -Unique)
    return [pscustomobject][ordered]@{
        missing = @($expectedKeys | Where-Object { $_ -notin $actualKeys })
        extra   = @($actualKeys | Where-Object { $_ -notin $expectedKeys })
        changed = @(Get-IbrAssignmentChange -Expected $Expected -Actual $Actual | ForEach-Object { '{0}: {1}' -f $_.key, ($_.differences -join ', ') })
    }
}

Export-ModuleMember -Function @(
    'Compare-IbrObject', 'Test-IbrDocumentedPath', 'Get-IbrValidationStatus',
    'Get-IbrAssignmentKey', 'Compare-IbrAssignmentSet', 'Compare-IbrAssignmentContent', 'Get-IbrAssignmentChange'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBpBWHSNRlX6KyQ
# hZVB92qM81FJVxSh/J/qe+Rn0/dn4KCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILjBf8/n9N1O8hqjsCg3CE75fGemXKPsdxB1Dif/H08nMA0GCSqG
# SIb3DQEBAQUABIIBgEK9H2J9nKn9GVF25QhVhubFuuq17i2wF/5kz0bsNNKzFZXZ
# 0GIVwOX97oTXJtQ7SHbJb2G+/+cquco7K8ih1hYTwYSJqu7Nt7NA0o8J+zWx4RQy
# vav6ju4S31Seq8JnGM+N74dW+NQBnPju5b99f1QumcIUM7Ll2DfnOgexvUVLIKKF
# zcsikZ44erwpF7aKeT1MPEGCBaVQq63ohVpf+fbcRqj98xsyGKbEkpjmKzrvxl0t
# LvZF0Ia5gqQRL3Qy2gztZPlhqEdPm3pQstd31Ly5rvitdW6E+GQgsEwhhph+LOM/
# Mv0XBS2F/6ATD8jr35BrKGNjP+3kdPdshRdlzZwR0j73KFtl8aacmpfUz6lOigMH
# 9pwiDrTircDyUMSgB8HxK1JDP79gAqftFe/0CPYeY66YKKcmD5pN7cnwcSPe7uMV
# ZVZZvJ3kp9y6rmGKwTLv8cvddzQ9lz4Ot8k9FSe/IMx6p88+RxNnRYSgw/WP2g2q
# BMmKyVlmo5x4LcxA+qGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MDhaMC8GCSqGSIb3DQEJBDEiBCCFUPggs+vqgs44udbuzTJeqaYLqsnqPpdv4NvB
# jRwAPDANBgkqhkiG9w0BAQEFAASCAgCdYM7eh6LBNgOnX75Wq17fhPB22umxrlGZ
# SvCzhVFW2e2pG/rrtetuND6mk/bs7LStbTT2Y1JAeIwpXVhtifhFMAMdRR6WPHQ4
# Q4KP9TglJ/AnU+41ElwAMRNFjZJoajkQ98gFtfkFSi654+MmSfkTVAuUHAcZ7z4o
# YhIYcGGoL4glXPxwLBaz/kQAQXx5aBlZ/928/AaFF4vmGCszfV9z3HbK6mHfWnMa
# hEFavPJgCDAEGCy8X2O92dYlZwPsZDg7oAKjRuYddYDHTHxeMVK0ndBhA5bT+lAO
# tAzfCTA90K7iIhEpZGeD2FtYvXjeMD73WjFHN1EInIC8oDEp4Wb/ljSIIBNi+klT
# 9wOUtR3WPz/YJ3vYDZrLxX5H/oRWEkTlQBc7gKcOR7Ib4Ahgx27N1mXm9JCAvn5t
# a0sY0D5sm44STS5YlEHQWECzhFVdd/A2GxBv5zQaoj+hP3/Z8lc28NyY3plSR8W8
# JM8/WKfDNqcIn9+Fyozc3UL040wcQnHyBtj9nEoIkcFM9fo/hteqe4EreAR+KILe
# H7iOEn64uG3BV669cwcjwjvH4zHcxV6mrwQvicWE2ydq3x8hPZvs1A+mLu1jHcK8
# UwvmFD3/3hIovif86/lbq91zqABpn2wBnHhVtz3f+dX5GEjH1hcj0cIZHFyJHMni
# 3x+GaDzWmA==
# SIG # End signature block
