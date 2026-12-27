#Requires -Version 7.5
<#
.SYNOPSIS
    Optional: converts a backup of Smart Intune Backup & Recovery into a collection of this tool.

.DESCRIPTION
    Works offline, on a folder or an encrypted archive (.ibrenc) of backup format 1 to 3. The backup
    is only read, and its file of secrets is never opened. An archive is opened in memory: no plaintext
    file is written. The tool works without this file.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
foreach ($name in 'Core', 'Catalog', 'Protection', 'Config', 'Collect') { Import-Module (Join-Path $PSScriptRoot "SmartM365.IntuneAssessmentDesign.$name.psm1") -Scope Local }

$script:IadBackupMagic = 'IBRENC01'
$script:IadBackupNewestSchema = 3

function Test-IadBackupPath {
    <#
    .SYNOPSIS
        Is it a backup of the other tool? Only the name and the names of the properties are read.
    #>
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][string]$Path)
    if (Test-Path -LiteralPath $Path -PathType Leaf) { return $Path.EndsWith('.ibrenc', [StringComparison]::OrdinalIgnoreCase) }
    $file = Join-Path $Path 'manifest.json'
    if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { return $false }
    try { return $null -ne (Read-IadJsonFile -Path $file).PSObject.Properties['backupSchemaVersion'] } catch { return $false }
}

function Read-IadBackupHeader {
    # Public header of an encrypted backup: which key opens it.
    param([Parameter(Mandatory = $true)][string]$Path)
    return (Read-IadArchiveHeader -Path $Path -Magic $script:IadBackupMagic)
}

function Get-IadBackupTenant {
    # The backup does not say if its tenant is a production tenant: only a profile of this tool does.
    param([Parameter(Mandatory = $true)]$Manifest)
    $id = Get-IadPropertyText -InputObject $Manifest -Path 'tenantId'
    $known = @(if ($id -and (Test-Path -LiteralPath (Get-IadConfigPath))) { foreach ($entry in (Get-IadConfiguration).tenants.PSObject.Properties) { $candidate = Get-IadTenantProfile -Name $entry.Name; if ($candidate.TenantId -eq $id) { $candidate } } })
    $strict = @($known | Where-Object { $_.Environment -ne 'Test' -or $_.RequireEncryption })
    $environment = if ($known.Count -eq 0) { 'Unknown' } elseif (@($known | Where-Object Environment -NE 'Test').Count -gt 0) { 'Production' } else { 'Test' }
    $name = Get-IadPropertyText -InputObject $Manifest -Path 'tenantDisplayName'
    if (-not $name) { $name = if ($known.Count -gt 0) { $known[0].Name } else { 'Unknown' } }
    return [pscustomobject]@{ Tenant = [pscustomobject]@{ id = $id; displayName = $name; environment = $environment }; Strict = ($known.Count -eq 0 -or $strict.Count -gt 0) }
}

function Read-IadBackupObject {
    # One object of the backup, in the shape of a collection. Throws a short cause, without any value.
    param([Parameter(Mandatory = $true)]$Content, [Parameter(Mandatory = $true)][string]$File, [Parameter(Mandatory = $true)]$Type, [Parameter(Mandatory = $true)][Collections.Generic.HashSet[string]]$Trusted)
    if (-not $Trusted.Contains($File)) { throw 'file missing or changed' }
    $envelope = Read-IadContentJson -Content $Content -RelativePath $File
    $object = Get-IadObjectPropertyOrDefault -Object $envelope -Name 'object' -Default $null
    $id = Get-IadPropertyText -InputObject $envelope -Path 'ibr.sourceId'
    if ($null -eq $object -or -not $id -or (Get-IadPropertyText -InputObject $envelope -Path 'ibr.typeKey') -cne $Type.key) { throw 'not the expected object' }
    if (-not (Get-IadPropertyText -InputObject $object -Path 'id')) { $object | Add-Member -NotePropertyName id -NotePropertyValue $id -Force }
    if ((Get-IadPropertyText -InputObject $object -Path 'id') -cne $id) { throw 'not the expected id' }
    $assignments = Get-IadPropertyText -InputObject $envelope -Path 'ibr.assignmentsFile'
    if ($assignments) {
        $path = $File.Substring(0, $File.LastIndexOf('/') + 1) + $assignments
        if (-not $Trusted.Contains($path)) { throw 'assignments missing or changed' }
        $list = Read-IadContentJson -Content $Content -RelativePath $path
        if ((Get-IadPropertyText -InputObject $list -Path 'sourceId') -cne $id -or $null -eq $list.PSObject.Properties['assignments']) { throw 'not the expected assignments' }
        $object | Add-Member -NotePropertyName assignments -NotePropertyValue @($list.assignments | Where-Object { $null -ne $_ }) -Force
    }
    elseif ('assignments' -in $Type.requiredLists) { throw 'assignments missing' }
    if (-not (Get-IadPropertyText -InputObject $object -Path '@odata.type')) {
        $kind = Get-IadPropertyText -InputObject $envelope -Path 'ibr.odataType'
        if (-not $kind) { $kind = [string]($Type.endpoints | Where-Object path -EQ (Get-IadPropertyText -InputObject $envelope -Path 'ibr.endpoint') | ForEach-Object { Get-IadObjectPropertyOrDefault -Object $_ -Name 'odataType' -Default '' } | Select-Object -First 1) }
        if ($kind) { $object | Add-Member -NotePropertyName '@odata.type' -NotePropertyValue $kind -Force }
    }
    return $object
}

function ConvertTo-IadBackupType {
    # State and objects of one type of the backup.
    param([Parameter(Mandatory = $true)]$Type, [AllowNull()]$Result, [Parameter(Mandatory = $true)]$Content, [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$File, [Parameter(Mandatory = $true)]$Trusted)
    if ($null -eq $Result) { return [pscustomobject]@{ key = $Type.key; state = 'NotInSource'; reason = 'not in the backup'; objects = @() } }
    $objects = [Collections.Generic.List[object]]::new()
    $damaged = 0
    foreach ($name in $File) {
        try { $objects.Add((Read-IadBackupObject -Content $Content -File $name -Type $Type -Trusted $Trusted)) }
        catch { $damaged++; Write-IadLog -Level WARN ('{0}: one object of the backup is not used: {1}' -f $Type.key, $_.Exception.Message) }
    }
    $status = Get-IadPropertyText -InputObject $Result -Path 'status'
    $declared = 0
    $counted = [int]::TryParse((Get-IadPropertyText -InputObject $Result -Path 'count'), [ref]$declared) -and $declared -eq $objects.Count + $damaged
    $reasons = @(
        if ($status -cne 'Exported') { 'the backup did not read this type completely' }
        if ($damaged -gt 0) { "$damaged object(s) of the backup are damaged" }
        elseif (-not $counted) { 'the number of objects is not the one of the backup' })
    $state = if ($reasons.Count -gt 0) { 'Failed' } elseif ($objects.Count -gt 0) { 'Read' } else { 'Empty' }
    return [pscustomobject]@{ key = $Type.key; state = $state; reason = ($reasons -join '; '); objects = $objects.ToArray() }
}

function Read-IadBackupSource {
    <#
    .SYNOPSIS
        Reads a backup. Returns the source of New-IadCollection, and Strict: the result must be encrypted.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    if (-not (Test-Path -LiteralPath $Path)) { throw (New-IadException -ExitCode 4 -Message "Backup not found: $Path") }
    $full = (Resolve-Path -LiteralPath $Path).ProviderPath
    if ($full.TrimEnd('\').EndsWith('.partial', [StringComparison]::OrdinalIgnoreCase)) { throw (New-IadException -ExitCode 4 -Message 'This backup was interrupted: use a complete one.') }
    $content = if (Test-Path -LiteralPath $full -PathType Leaf) { Open-IadArchiveContent -Path $full -Protection $Protection -Magic $script:IadBackupMagic } else { Get-IadFolderContent -Path $full }
    try {
        if ($null -eq (Get-IadContentFile -Content $content -RelativePath 'manifest.json')) { throw (New-IadException -ExitCode 4 -Message 'This is not a backup: manifest.json is missing.') }
        try { $manifest = Read-IadContentJson -Content $content -RelativePath 'manifest.json' } catch { throw (New-IadException -ExitCode 4 -Message 'The manifest of the backup is damaged.') }
        $schema = 0
        if (-not [int]::TryParse((Get-IadPropertyText -InputObject $manifest -Path 'backupSchemaVersion'), [ref]$schema) -or $schema -lt 1) { throw (New-IadException -ExitCode 4 -Message 'This is not a backup of Smart Intune Backup & Recovery.') }
        if ($schema -gt $script:IadBackupNewestSchema) { throw (New-IadException -ExitCode 4 -Message "The backup uses format $schema, unknown to this tool (up to $($script:IadBackupNewestSchema)): update the tool.") }
        foreach ($name in 'createdUtc', 'types', 'files') { if ($null -eq (Get-IadObjectPropertyOrDefault -Object $manifest -Name $name -Default $null)) { throw (New-IadException -ExitCode 4 -Message "The manifest of the backup is damaged: '$name' is missing.") } }

        $catalog = Get-IadCatalog
        # Only the files that are needed are opened: never the file of secrets, nor the copies of the contents.
        $wanted = [ordered]@{}
        foreach ($file in @($manifest.files)) { $name = (Get-IadPropertyText -InputObject $file -Path 'path').Replace('\', '/'); if ($name -eq 'references.json' -or ($name -cmatch '^(\w+)/[^/]+\.json$' -and $Matches[1] -cin $catalog.types.key)) { $wanted[$name] = Get-IadPropertyText -InputObject $file -Path 'sha256' } }
        $hashes = Get-IadContentSha256 -Content $content -RelativePath ([string[]]@($wanted.Keys)) -KeepJson
        $trusted = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($name in $wanted.Keys) { if ($hashes.ContainsKey($name) -and $hashes[$name] -and $hashes[$name] -eq $wanted[$name]) { [void]$trusted.Add($name) } }
        $types = foreach ($type in $catalog.types) {
            $result = @($manifest.types | Where-Object { (Get-IadPropertyText -InputObject $_ -Path 'key') -ceq $type.key }) | Select-Object -First 1
            ConvertTo-IadBackupType -Type $type -Result $result -Content $content -Trusted $trusted -File ([string[]]@($wanted.Keys | Where-Object { $_.StartsWith($type.key + '/', [StringComparison]::Ordinal) -and $_ -notlike '*.assignments.json' }))
        }
        $others = @(Get-IadObjectPropertyOrDefault -Object $manifest -Name 'unclassified' -Default @()).Count
        if ($others -gt 0) { Write-IadLog -Level WARN "$others object(s) of the backup have no type: they are not used." }
        $groups = @(if ($trusted.Contains('references.json')) {
                $list = Get-IadObjectPropertyOrDefault -Object (Read-IadContentJson -Content $content -RelativePath 'references.json') -Name 'Group' -Default $null
                if ($null -ne $list) { foreach ($entry in $list.PSObject.Properties) { if ((Get-IadPropertyText -InputObject $entry.Value -Path 'resolved') -eq 'True') { [ordered]@{ id = $entry.Name; displayName = (Get-IadPropertyText -InputObject $entry.Value -Path 'displayName'); membershipRule = (Get-IadPropertyText -InputObject $entry.Value -Path 'membershipRule') } } } }
            }
            else { Write-IadLog -Level WARN 'The names of the groups are not usable in this backup.' })
        $version = Get-IadPropertyText -InputObject $manifest -Path 'toolVersion'
        $owner = Get-IadBackupTenant -Manifest $manifest
        return [pscustomobject]@{
            Strict = $owner.Strict
            Source = [pscustomobject]@{
                createdAt = (Get-IadPropertyText -InputObject $manifest -Path 'createdUtc'); fictitious = $false; tenant = $owner.Tenant; groups = $groups; types = @($types)
                importedFrom = ('Smart Intune Backup & Recovery ' + $(if ($version -match '^\d+(\.\d+){1,3}$') { $version })).Trim()
            }
        }
    }
    finally { Close-IadCollectionContent -Content $content }
}

function Import-IadBackup {
    <#
    .SYNOPSIS
        Converts a backup and writes the collection. An encrypted backup gives an
        encrypted collection, unless a person accepted the risks of files without encryption.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection, [Parameter(Mandatory = $true)][string]$DataRoot, [AllowNull()][psobject]$PlaintextAcceptance)
    $read = Read-IadBackupSource -Path $Path -Protection $Protection
    if ($null -ne $PlaintextAcceptance) { $Protection = $null; Set-IadPlaintextAcceptance -Tenant $read.Source.tenant -Acceptance $PlaintextAcceptance }
    elseif ($null -eq $Protection -and $read.Strict) { throw (New-IadException -ExitCode 5 -Message 'The collection of this backup must be encrypted, because no Test profile of this tool names its tenant: give a password (-ArchivePassword), a certificate (-CertificateThumbprint), or accept the risks of files without encryption (-NoEncryption).') }
    $target = Join-Path $DataRoot ('Collections\{0}-backup-{1:yyyyMMdd-HHmmss}{2}' -f (Get-IadSafeFileName -Name $read.Source.tenant.displayName), (Get-Date), $(if ($null -ne $Protection) { '.iadenc' } else { '' }))
    [void][IO.Directory]::CreateDirectory((Split-Path $target -Parent))
    [void](New-IadCollection -Source $read.Source -Path $target -Protection $Protection)
    foreach ($type in $read.Source.types) { if ($type.state -eq 'Failed') { Write-IadLog -Level WARN ('{0}: {1}' -f $type.key, $type.reason) } }
    Write-IadLog ('Collection written: {0}. {1} types of this tool are not in the backup.' -f $target, @($read.Source.types | Where-Object state -EQ 'NotInSource').Count)
    return [pscustomobject]@{ Path = $target; NotRead = @($read.Source.types | Where-Object state -EQ 'Failed').Count }
}

Export-ModuleMember -Function 'Test-IadBackupPath', 'Read-IadBackupHeader', 'Read-IadBackupSource', 'Import-IadBackup'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBHeAfpZJHaUYnU
# jJrqdHfh+aXb0PUKffyDe4B2HOgNU6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIOL3DT4j18Ckt2D56KSXugA+/oDqRiXk41jUuzBn9nvAMA0GCSqG
# SIb3DQEBAQUABIIBgCJ16+ciS3f6epu2SNkqW3uYCaiZHZkOFNUMMwolmPu/nd3t
# nCrfjnsoZKjmt6iqrnFbfcNyUKXWeZXMyYrUvat3SYGdBjvumtCn4Pt9NUWxrdC3
# 7+Mq2bXEc6u1RFq/kNgUEeYj8W/TGjJR3vSkvIwTFGnlCmbHNTCtxFHi9NFcwQNF
# 67jwTKgci+ozSf5PNLHVYaceLzXXn7g3m3hXUqH327vMYvxjKyRg6iyuJvXeEby7
# /GPuaAlVrhif5hhTSCD3bgw5WUDCf8+QS+mIyPN/VceaAzJxH7Q/rOIMvkOlF7GF
# hu4+5ezz+hIuGMNgBtnN7Rf0E3XtXx6zuDDB87UR7adkq3UBwAsrWK3tqr14lidF
# h73Dg8u6S1jpitQianijbGH6obzozcZ4PodoQ44sxqIA9woDp/y0E9Mg8ZImvdn8
# sPFPUV3+DDaS/xbDGbEgdtIm6PCcKj4F8zUyW134z4Q8BRAULMJstL4iKIWJc7py
# XHMLo28J1HS5fO0tNKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTE5
# MzVaMC8GCSqGSIb3DQEJBDEiBCCgT5OP3ta27DQbT8IvDtQqOXlmak8TiW0YhzSU
# ZSq/ZTANBgkqhkiG9w0BAQEFAASCAgBxX85xrnKf+fqHr78VqlPeAbI+qpWGo9Ga
# LSg3sYRRRVBp9zrsq1sp24FnPw+Xa8klSaQ3juh/zG6uq6GpCTTRfRSLHpjbayN3
# z5KjOEuQLZMhtX6c8Zxml5iKOIdmv9fGZR2yXyAuoqqoldZhbyQLvbrRz8CmWXlw
# idJDbn3PLlskTjGl0UcTl4EoGLGYYaqzRTwR3UfmEPOCAei84oaSxJTna+adrvJT
# +Wo3E1YAk4eabF9BiHpaLRp4OZAkkYHdxW7kSGgGSvlA0TPn5g9YGMS4qjhULKyV
# pmMCGMZDBRxFnmC1eOJnBUpyrpaabxSWI7VrJ7U16ZVws0F3sCTjkjdQy2xyjUgs
# PDZclcRNxAtfi1vGWCHWvzHYVLPV8oD4u3CY5meoJ/yC+ejl2qQXzDJbYQJkCHIu
# yX965wNUql5rw85LagoX6hg0URyb8yecn06AqVI0EFbioFriYHGHGgbV3mrmn71y
# nmnLaDIbw39WjhE8eG/SQDsTy70Bwu5fwBKEP+dk2p4bbnBIROiqqpxI41bNgc0m
# Bz8D6Pa78+U7vyzJT9R8H91qm3RYFrtzFzTVGrJquf1Jqxqu9z3Tokx4EklaS/6k
# 7tpJbARC41n07lOX9kkGW+bzV3/S9BB/jIfA7L0n/TslYCjLDYKK/O5A0GY2TcSW
# kRGnQjTMqQ==
# SIG # End signature block
