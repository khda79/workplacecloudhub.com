#Requires -Version 7.5
<#
.SYNOPSIS
    Collection of Smart Intune Assessment & Design: writes one, reads one and checks it. No network call.

.VERSION
    1.0.0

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
        throw (New-IadException -ExitCode 5 -Message 'A production collection is encrypted, and so is a collection of an unknown environment: give a password (-ArchivePassword), a certificate (-CertificateThumbprint), or accept the risks of files without encryption (-NoEncryption).')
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
        groupsNotRead    = [bool](Get-IadObjectPropertyOrDefault -Object $Source -Name 'groupsNotRead' -Default $false)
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
        if ((Get-IadObjectPropertyOrDefault -Object $manifest -Name 'groupsNotRead' -Default $false) -eq $true) { $problems.Add([pscustomobject]@{ code = 'GroupsNotRead'; typeKey = ''; name = ''; detail = '' }) }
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAGcOF9AJJGfZzD
# Z1ttbYtkPcWZIejGC6TdHiS/NGuVsaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIGi3iamU309fzZQYO1Wx8g8On/FTE8eX16a7gnbNyh6SMA0GCSqG
# SIb3DQEBAQUABIIBgLFxhF5YkF9W3Thb4ArCYzTg8pG6nv5gRIlO2kJ+oilBEYMT
# +yQdYoi5sw/PcYo0PT2tHjyJ3znT8Gm8+xarAoUBUnEtCSNpopK5GsA/9/PEqI4m
# rV1yaCI2uJcdB8ripgi+P7mkNpq8n/IWGFiGr7Hng68xbwkvp6uzUTVlRliS8fs+
# fJCzxN3TL0+94IM87+Y1ihKw8aaJow32g8CZQKLBcS0W/hxIzDzLEL+nOr6NmwtH
# VtMvzOFc7/wyL0SqVQxKLnDMSvTShOWSj/TCnnJTQPbbwGUVUhlt18ZtwaLVA8T9
# RY4SkkJtpeip0pjmr4/LMKzjLgMIIIgoN7d5EDbYjF07xTMqTVpbqj3rc6/fqmAJ
# RTzCah6C6x/+IEzUaYpdnAITi88NOcMw78f85sT9fuxNrhqtp5FtzB/I3gybwLPy
# ChY2mY/TqC7w8kYrn6kH2h4P1ttIMsb1zNm2DqCwE8/QJa9pW7mYEaFfUPFXUrQn
# quj1EVScdva+7Pvig6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxOTI4
# NTlaMC8GCSqGSIb3DQEJBDEiBCDANIJB+tvfyr5ZHv2Yrss2U+uoQzYVPCUgZ8Cm
# oSkOVjANBgkqhkiG9w0BAQEFAASCAgAe3jfFOJts7ycywsC6N8OIpl2J9yVMGBWM
# OxG8l44yrMUiZTSDdqnZiUBClC0Gx3DDtIuf/wAsDIOAhBuX3Nw3MUFxOJBP/IRp
# WY3opuVlkPXXTBsMxsk/8E9Jtd83cFiDnvSm8aVYGj1XWgk3S8EiIcyfWFq90x5Z
# yOfIbi0m1IlWeuAhbo3jDREuG+k9Xdt52GFQRpK9faCUzWimGovVnTrflsOcNcVH
# 9Ub/Ekbq1p/8zBddEwwkYxu/mT+KyIvMRv1upQlr9EAs3l8GGk9e1VSIxxCbohaf
# 40GVA2yK/sLaUtnrimctB1JhTHZFOeM17s6nDcl4eaNv5t53i2DEQuhTx0NV4i/W
# 9q7q3NWByHKXVGrzHAxcFVk371OHGnKf1I2RfxV/cuOGwiYODZ8wwsEABt9aWRTV
# lfJt4L3L6/EU5UsUC0xVfepznFfksEvwmue25LB8WQdW6p7dQsKyejNs9hS01Who
# xoONQ0+qYchfXW+0rUp9VKuC6Stcof8PUHPiKJfCJbDo+qObr4s35dtPiryEj7hy
# GHs61GSxO9tdyFt6xugkW9qzTbBpLr2CBjJ+jHrgqrVrEiWYb2E0NZzJpkNFBiSR
# 9Arz0oglR2L+EZTOQjUWPiO0nL3SJ55S90WDf7ZW8OaLgR57+A/YgC5cQojy0QR4
# yRuL6zh7dg==
# SIG # End signature block
