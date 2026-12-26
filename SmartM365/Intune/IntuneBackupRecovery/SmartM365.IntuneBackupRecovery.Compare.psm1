#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - comparison of two backups (or of a backup and the live
    tenant, read through a temporary backup).

.DESCRIPTION
    Objects are paired per catalog type: by source id when both sides come from the same tenant,
    then by the type match key (display name and the properties the catalog lists). Each pair is
    Same or Changed (paths of the differences, never values), and unpaired objects are
    OnlyInReference or OnlyInDifference. Assignments are compared by logical key when both sides
    come from the same tenant; across tenants group ids differ, so they are not compared.
    Reports hold names, paths and counts only: no property values, no secrets.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

$appRoot = $PSScriptRoot
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $appRoot -ChildPath 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Scope Local
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Validate.psm1') -Scope Local
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Mapping.psm1') -Scope Local

function Get-IbrCompareIgnorePath {
    param([psobject]$Type)
    $ignore = @(Get-IbrRestoreIgnorePath -Type $Type) + @('id', 'version', 'createdDateTime', 'lastModifiedDateTime', 'assignments', '__ibrTypeKey')
    foreach ($child in @($Type.children)) { foreach ($generated in @('id', 'createdDateTime', 'lastModifiedDateTime')) { $ignore += ('{0}[].{1}' -f $child.name, $generated) } }
    return $ignore
}

function ConvertTo-IbrCompareView {
    <#
    .SYNOPSIS
        Copy of an object as the comparison sees it: ignored properties removed, unordered lists
        sorted. Used to show two objects side by side, from their masked copies.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$InputObject, [Parameter(Mandatory = $true)][psobject]$Type)
    $view = ConvertTo-IbrComparable -InputObject $InputObject -Type $Type
    Remove-IbrObjectProperty -InputObject $view -Path (Get-IbrCompareIgnorePath -Type $Type) -Confirm:$false
    return $view
}

function Get-IbrCompareMatchValue {
    param([psobject]$Item, [psobject]$Type)
    if ($null -eq $Item.Envelope) { return '' }
    return (Get-IbrMatchValue -InputObject $Item.Envelope.object -MatchKey @($Type.matchKey))
}

function Get-IbrCompareProblem {
    param([psobject]$Item, [string]$Label)
    foreach ($problem in @($Item.Problems)) { 'not compared, {0}: {1}' -f $Label, $problem }
}

function Get-IbrCompareSecretChange {
    <#
    .SYNOPSIS
        Addresses (OMA-URI) of the secret values saved on both sides that differ. Never a value: a
        secret saved on one side only cannot be compared, and is not called changed.
    #>
    param([psobject]$Reference, [psobject]$Difference)
    $values = @{}
    foreach ($secret in @(Get-IbrObjectPropertyOrDefault $Reference 'Secrets' @() | Where-Object { $_ })) { $values['{0}|{1}' -f $secret.kind, $secret.omaUri] = [string]$secret.value }
    foreach ($secret in @(Get-IbrObjectPropertyOrDefault $Difference 'Secrets' @() | Where-Object { $_ })) {
        $key = '{0}|{1}' -f $secret.kind, $secret.omaUri
        if ($values.ContainsKey($key) -and $values[$key] -cne [string]$secret.value) { [string]$secret.omaUri }
    }
}

function Compare-IbrBackupSource {
    <#
    .SYNOPSIS
        Compares two loaded backups (Open-IbrBackupSource or Import-IbrRestoreSource).
        Returns sameTenant, summary (Same, Changed, OnlyInReference, OnlyInDifference, NotCompared)
        and items. An object with a problem (damaged or unreadable file) is NotCompared, with its
        problem: it is never said Same, nor left out.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Reference,
        [Parameter(Mandatory = $true)][psobject]$Difference,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [string[]]$IncludeType = @(),
        [string]$ReferenceLabel = 'Reference',
        [string]$DifferenceLabel = 'Difference'
    )
    $sameTenant = [string]$Reference.Manifest.tenantId -eq [string]$Difference.Manifest.tenantId
    $typeKeys = @(@($Reference.Items.TypeKey) + @($Difference.Items.TypeKey) | Where-Object { $_ } | Sort-Object -Unique)
    if ($IncludeType.Count -gt 0) { $typeKeys = @($typeKeys | Where-Object { $_ -in $IncludeType }) }
    $items = [Collections.Generic.List[object]]::new()
    $alone = 0
    foreach ($typeKey in $typeKeys) {
        $type = @($Catalog.types | Where-Object { $_.key -eq $typeKey }) | Select-Object -First 1
        # Objects without a problem first: a damaged file never takes the place of a good object of the same id.
        $left = [Collections.Generic.List[object]]::new(); foreach ($item in @($Reference.Items | Where-Object { $_.TypeKey -eq $typeKey } | Sort-Object -Stable { $_.Problems.Count -gt 0 })) { $left.Add($item) }
        $right = [Collections.Generic.List[object]]::new(); foreach ($item in @($Difference.Items | Where-Object { $_.TypeKey -eq $typeKey } | Sort-Object -Stable { $_.Problems.Count -gt 0 })) { $right.Add($item) }
        $pairs = [Collections.Generic.List[object]]::new()
        # Indexes, not a search of one list for each object of the other: a type can hold thousands of objects.
        $paired = [Collections.Generic.HashSet[object]]::new([Collections.Generic.ReferenceEqualityComparer]::Instance)
        if ($sameTenant) {
            $byId = [Collections.Generic.Dictionary[string, Collections.Generic.Queue[object]]]::new([StringComparer]::InvariantCultureIgnoreCase)
            foreach ($item in $right) {
                if (-not $item.SourceId) { continue }
                if (-not $byId.ContainsKey([string]$item.SourceId)) { $byId[[string]$item.SourceId] = [Collections.Generic.Queue[object]]::new() }
                $byId[[string]$item.SourceId].Enqueue($item)
            }
            foreach ($item in $left) {
                if (-not $item.SourceId -or -not $byId.ContainsKey([string]$item.SourceId) -or -not $byId[[string]$item.SourceId].Count) { continue }
                $match = $byId[[string]$item.SourceId].Dequeue()
                $pairs.Add(@($item, $match, 'id')); [void]$paired.Add($item); [void]$paired.Add($match)
            }
        }
        if ($null -ne $type) {
            # A name pairs two objects only when it is unique on each side.
            $byName = @(foreach ($side in $left, $right) {
                    $index = [Collections.Generic.Dictionary[string, Collections.Generic.List[object]]]::new([StringComparer]::InvariantCultureIgnoreCase)
                    foreach ($item in $side) {
                        if ($paired.Contains($item)) { continue }
                        $value = [string](Get-IbrCompareMatchValue -Item $item -Type $type)
                        if (-not $value) { continue }
                        if (-not $index.ContainsKey($value)) { $index[$value] = [Collections.Generic.List[object]]::new() }
                        $index[$value].Add($item)
                    }
                    $index
                })
            foreach ($value in $byName[0].Keys) {
                if ($byName[0][$value].Count -ne 1 -or -not $byName[1].ContainsKey($value) -or $byName[1][$value].Count -ne 1) { continue }
                $pairs.Add(@($byName[0][$value][0], $byName[1][$value][0], 'matchKey')); [void]$paired.Add($byName[0][$value][0]); [void]$paired.Add($byName[1][$value][0])
            }
        }
        foreach ($side in $left, $right) { for ($number = $side.Count - 1; $number -ge 0; $number--) { if ($paired.Contains($side[$number])) { $side.RemoveAt($number) } } }
        foreach ($pair in $pairs) {
            $problems = @(Get-IbrCompareProblem -Item $pair[0] -Label $ReferenceLabel) + @(Get-IbrCompareProblem -Item $pair[1] -Label $DifferenceLabel)
            if ($problems.Count -gt 0) {
                $items.Add([pscustomobject][ordered]@{ typeKey = $typeKey; displayName = [string]$pair[0].DisplayName; status = 'NotCompared'; pairedBy = [string]$pair[2]; referenceId = [string]$pair[0].SourceId; differenceId = [string]$pair[1].SourceId; referenceFile = [string]$pair[0].File; differenceFile = [string]$pair[1].File; differences = $problems })
                continue
            }
            $differences = @()
            $assignments = $null
            if ($null -ne $type) {
                $differences = @(Compare-IbrObject -ReferenceObject $pair[0].Envelope.object -DifferenceObject $pair[1].Envelope.object -Type $type -IgnorePath (Get-IbrCompareIgnorePath -Type $type) |
                        Where-Object { $_.path -notmatch '(^|\.)(createdDateTime|lastModifiedDateTime)$' } | ForEach-Object { '{0} ({1})' -f $_.path, $_.kind })
                # Secret values are saved apart from the object: only their address is reported.
                foreach ($address in @(Get-IbrCompareSecretChange -Reference $pair[0] -Difference $pair[1])) { $differences += ('secret value changed: {0}' -f $address) }
                if ($sameTenant -and $null -ne $type.assignments) {
                    $assignments = Compare-IbrAssignmentSet -Expected @($pair[0].Assignments) -Actual @($pair[1].Assignments)
                    foreach ($key in @($assignments.missing)) { $differences += ('assignment only in {0}: {1}' -f $ReferenceLabel, $key) }
                    foreach ($key in @($assignments.extra)) { $differences += ('assignment only in {0}: {1}' -f $DifferenceLabel, $key) }
                    foreach ($change in @($assignments.changed)) { $differences += ('assignment changed: {0}' -f $change) }
                }
            }
            $items.Add([pscustomobject][ordered]@{
                    typeKey = $typeKey; displayName = [string]$pair[0].DisplayName; status = $(if ($differences.Count -gt 0) { 'Changed' } else { 'Same' })
                    pairedBy = [string]$pair[2]; referenceId = [string]$pair[0].SourceId; differenceId = [string]$pair[1].SourceId; referenceFile = [string]$pair[0].File; differenceFile = [string]$pair[1].File; differences = @($differences)
                })
        }
        foreach ($item in @($left | Where-Object { $_.Problems.Count -gt 0 })) {
            $alone++; [void]$left.Remove($item)
            $items.Add([pscustomobject][ordered]@{ typeKey = $typeKey; displayName = [string]$item.DisplayName; status = 'NotCompared'; pairedBy = ''; referenceId = [string]$item.SourceId; differenceId = ''; referenceFile = [string]$item.File; differenceFile = ''; differences = @(Get-IbrCompareProblem -Item $item -Label $ReferenceLabel) })
        }
        foreach ($item in @($right | Where-Object { $_.Problems.Count -gt 0 })) {
            $alone++; [void]$right.Remove($item)
            $items.Add([pscustomobject][ordered]@{ typeKey = $typeKey; displayName = [string]$item.DisplayName; status = 'NotCompared'; pairedBy = ''; referenceId = ''; differenceId = [string]$item.SourceId; referenceFile = ''; differenceFile = [string]$item.File; differences = @(Get-IbrCompareProblem -Item $item -Label $DifferenceLabel) })
        }
        foreach ($item in $left) { $items.Add([pscustomobject][ordered]@{ typeKey = $typeKey; displayName = [string]$item.DisplayName; status = 'OnlyInReference'; pairedBy = ''; referenceId = [string]$item.SourceId; differenceId = ''; referenceFile = [string]$item.File; differenceFile = ''; differences = @() }) }
        foreach ($item in $right) { $items.Add([pscustomobject][ordered]@{ typeKey = $typeKey; displayName = [string]$item.DisplayName; status = 'OnlyInDifference'; pairedBy = ''; referenceId = ''; differenceId = [string]$item.SourceId; referenceFile = ''; differenceFile = [string]$item.File; differences = @() }) }
    }
    $summary = [ordered]@{}
    foreach ($status in @('Same', 'Changed', 'OnlyInReference', 'OnlyInDifference', 'NotCompared')) { $summary[$status] = @($items | Where-Object { $_.status -eq $status }).Count }
    $notes = @()
    if (-not $sameTenant) { $notes += 'The two sides come from different tenants: objects are paired by name and assignments are not compared.' }
    if ($alone -gt 0) { $notes += ('{0} object(s) with a problem could not be compared, nor matched with the other side: the other side can show the same object as present on one side only.' -f $alone) }
    return [pscustomobject][ordered]@{
        compareSchemaVersion = 1
        createdUtc           = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
        reference            = [pscustomobject][ordered]@{ label = $ReferenceLabel; path = [string]$Reference.Path; tenantId = [string]$Reference.Manifest.tenantId; createdUtc = [string]$Reference.Manifest.createdUtc }
        difference           = [pscustomobject][ordered]@{ label = $DifferenceLabel; path = [string]$Difference.Path; tenantId = [string]$Difference.Manifest.tenantId; createdUtc = [string]$Difference.Manifest.createdUtc }
        sameTenant           = $sameTenant
        summary              = [pscustomobject]$summary
        notes                = $notes
        items                = @($items | Sort-Object typeKey, status, displayName)
    }
}

function Save-IbrCompareReport {
    <#
    .SYNOPSIS
        Writes compare.json and compare.html into a folder. Returns the two paths.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory = $true)][psobject]$Comparison, [Parameter(Mandatory = $true)][string]$Folder)
    if (-not $PSCmdlet.ShouldProcess($Folder, 'Write comparison report')) { return $null }
    [void][IO.Directory]::CreateDirectory($Folder)
    $jsonPath = Join-Path $Folder 'compare.json'
    $htmlPath = Join-Path $Folder 'compare.html'
    Save-IbrJsonFile -Path $jsonPath -InputObject $Comparison -Confirm:$false
    $encode = { param($Text) [Net.WebUtility]::HtmlEncode([string]$Text) }
    $rows = foreach ($item in @($Comparison.items | Where-Object { $_.status -ne 'Same' })) {
        '<tr class="{0}"><td>{1}</td><td>{2}</td><td>{3}</td><td>{4}</td></tr>' -f $item.status, (& $encode $item.typeKey), (& $encode $item.displayName), (& $encode $item.status), ((@($item.differences) | ForEach-Object { & $encode $_ }) -join '<br>')
    }
    $summary = $Comparison.summary
    $html = @"
<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>Smart Intune Backup &amp; Recovery - comparison</title>
<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#1b1b1b}table{border-collapse:collapse;width:100%}th,td{border:1px solid #d0d0d0;padding:4px 8px;text-align:left;vertical-align:top;font-size:13px}th{background:#f0f0f0}.Changed td:nth-child(3){color:#9a5b00}.OnlyInReference td:nth-child(3){color:#a4262c}.OnlyInDifference td:nth-child(3){color:#0f6cbd}.NotCompared td:nth-child(3){color:#a4262c}</style></head>
<body><h1>Comparison</h1>
<p>$(& $encode $Comparison.reference.label): $(& $encode $Comparison.reference.path) (tenant $(& $encode $Comparison.reference.tenantId), $(& $encode $Comparison.reference.createdUtc))<br>
$(& $encode $Comparison.difference.label): $(& $encode $Comparison.difference.path) (tenant $(& $encode $Comparison.difference.tenantId), $(& $encode $Comparison.difference.createdUtc))</p>
<p>Same: $($summary.Same) &middot; Changed: $($summary.Changed) &middot; Only in $(& $encode $Comparison.reference.label): $($summary.OnlyInReference) &middot; Only in $(& $encode $Comparison.difference.label): $($summary.OnlyInDifference) &middot; Not compared: $($summary.NotCompared)</p>
$(($Comparison.notes | ForEach-Object { '<p><em>' + (& $encode $_) + '</em></p>' }) -join "`n")
<table><tr><th>Type</th><th>Object</th><th>Status</th><th>Differences (paths only)</th></tr>
$($rows -join "`n")
</table></body></html>
"@
    [IO.File]::WriteAllText($htmlPath, ($html -replace "`r?`n", "`r`n"), [Text.UTF8Encoding]::new($false))
    return [pscustomobject]@{ Json = $jsonPath; Html = $htmlPath }
}

Export-ModuleMember -Function @('Compare-IbrBackupSource', 'ConvertTo-IbrCompareView', 'Save-IbrCompareReport')

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA+0+J3G7YfK9QL
# xZzXjHN0LdAdCyUSWeFsw8s3v2i74qCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIOGnf47GFhuepfabM8iHYvz4BZ86Foi9fOzI0Y69nz3rMA0GCSqG
# SIb3DQEBAQUABIIBgKz5J4uJYWNXLq5q/VhQsBiAJkS/Hvvb1C+wFA5K0Ko6YXlx
# SZO1Jqb4dTL+aOFfwAn29HdeYHqujZn39JR6q3Yk8yOkcQSbjXM99PsCzOS/uZ6l
# KpwKJoVMiE+KfKQ4Kfq0rHVwQzXeLAm5BlqW/iVKvGeW3sdQDQ2nse0Ju4PmfrAe
# Na6oitkXWz0TjUWnQ5uwF5SC/tg/xENWXhmS5EElp8RCNLotn0BPoOER6E3djQPv
# dwANukNmJt0rwrNuwb6IQS4xfZtb/axbVh8edlQjJHE0jR5oxolZlxgMMjdzbLOD
# 7Nms55NZ7Bhf0flB9Nqq4LYGsAXDqufnfQTdfEw5tW8bNRpWZohRXpUr1ZWvYeKb
# Wi5BmH4bb7ddBy1RfYEiOuhGVW+3UJGAUbqsi5osPpVOw1/S6VKia7jbhZD2JpiC
# PPZV2THpojk8a1js5w0pDHollIY0T73XCNYFWiEaNa5QahP3CDTKOeD1Q0kHPEmA
# PYw87b1iGkMxHVQerKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTFaMC8GCSqGSIb3DQEJBDEiBCBH0UQVCxDxYLw+ICkkb78Dr2KD5b/7QoEM7OUE
# MR4uojANBgkqhkiG9w0BAQEFAASCAgCA9e4evApCf9Fcbkim5OFDWXkM14JmE8oQ
# tDm2kdd1mZKu3TdL0+U3MSX/giU+BvEGGlRG4LgI9ZqI4dTLQxUDzsnzx5K2JVHX
# taoWYlwbKPXOTEdBsqrUcQUKhtJniTIjkwNSe388Aqz6GO7Jt0f2Ikv+k2p4EY4g
# y3TOCYsphIaWVJNSPhbXXl+3bpJftWP3Fs16L7WrZECWSEj4qMHuraQSkI+tMFo6
# cMMIdr032uxmtc9fo9cH3VIrByabGke8jMhi3aVoJL1jhdyk4QuxqJTU3ZDvYTMX
# mhbKGyj5NwOiCnDsbo48KSHZfzpxYHigRfGMcWHyyEQEFBPCnmfMQdQZxRTIRvs2
# tV5MHEXB/1ceGXg3R3eBOMCg0912XqOlX/dqgnA/udc2qJeWKQx9WYnjSfW/g6Do
# YoUJ2Wz93kx/voYiM3yLLnzHPbJ1j8T7011nxTsweqh1k/nszRAU2Qr77cUJKmOt
# Z9mB6w3P0vzs5sHdgPCbDyz+nxcVbogoWWligxeOjla16zNZmC77SmW4SqDnZhrS
# rMY9GPmPVIaxEEQgmXDZYjlwp9SLIkxJfoLknwpudMPDa8tbJu+FeuoQmZCOK+Vp
# 0gr91ihJoFIk4XcFIMz1LNdeT2BG9QteuzeBfkQSMd6I3ZHWRGNRjMC+QI88VTZW
# VHqrGF6zOw==
# SIG # End signature block
