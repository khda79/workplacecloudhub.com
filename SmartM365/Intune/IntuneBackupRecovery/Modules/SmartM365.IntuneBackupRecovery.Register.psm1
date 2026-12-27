#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - portable restore register.

.DESCRIPTION
    The restore journals of a computer say which objects the restores created in a tenant. The
    register carries that knowledge to another computer or another Windows account, so that a next
    restore does not create the same objects again:
      - Export-IbrRestoreRegister writes one file (.ibrreg) for one target tenant, from the restore
        runs of this computer and from the registers already imported;
      - Import-IbrRestoreRegister checks the file and keeps it with the runs of the same tenant. The
        reference map and the backup then read it like the journals (Read-IbrJournalCreateEvidence).

    The file is an archive of the Protection module, always with a password (AES-256-GCM): it cannot be
    read nor changed without it. A certificate is refused: its public key is enough to write a false one.
    It holds types, ids, names, dates and outcomes; no setting value, no assignment and no secret.
    A register never resumes nor rolls back a run: that needs the run folder.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
foreach ($module in @('Core', 'Catalog', 'Seal', 'Mapping', 'Protection')) { Import-Module (Join-Path -Path $PSScriptRoot -ChildPath ('SmartM365.IntuneBackupRecovery.{0}.psm1' -f $module)) -Scope Local }

$script:IbrRegisterKind = 'IBR-RESTORE-REGISTER'
$script:IbrRegisterSchema = 1
$script:IbrRegisterFile = 'register.json'
$script:IbrRegisterExtension = '.ibrreg'
$script:IbrRegisterMaxSize = 64MB

function Assert-IbrRegisterTenant {
    param([Parameter(Mandatory = $true)][string]$TenantId)
    if ($TenantId -notmatch '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$') { throw ("A register is for one tenant id (GUID); '{0}' is not one." -f $TenantId) }
}

function Get-IbrRegisterText {
    # Text of a field of the file, refused when it has not the expected form.
    param([AllowNull()]$Object, [Parameter(Mandatory = $true)][string]$Name, [string]$Pattern = '', [int]$MaxLength = 2000)
    $property = if ($null -ne $Object) { $Object.PSObject.Properties[$Name] } else { $null }
    $value = if ($null -ne $property) { [string]$property.Value } else { '' }
    if ($value.Length -gt $MaxLength -or ($Pattern -and $value -cnotmatch $Pattern) -or $value -match '[\x00-\x1F]') { throw ("The register is refused: the field '{0}' has an unexpected value." -f $Name) }
    return $value
}

function ConvertTo-IbrRegisterRecord {
    <#
    .SYNOPSIS
        Runs of a register, rebuilt field by field: every type, address, id, date and state is checked, and
        anything else is dropped.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Run, [Parameter(Mandatory = $true)][psobject]$Catalog)
    $date = '^(\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(\.\d+)?Z)?$'
    $guid = '^([0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12})?$'
    $types = @{}
    foreach ($type in $Catalog.types) { $types[[string]$type.key] = $type }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $Run) {
        $runId = Get-IbrRegisterText $entry 'runId' '^[A-Za-z0-9_-]{1,100}$'
        if (-not $seen.Add($runId)) { throw ('The register is refused: the run {0} is in it twice.' -f $runId) }
        $items = foreach ($item in @($entry.items | Where-Object { $null -ne $_ })) {
            $key = Get-IbrRegisterText $item 'key' '^[A-Za-z0-9]+\|[A-Za-z0-9_.\-]+$'
            $typeKey = $key.Split('|', 2)[0]
            if (-not $types.ContainsKey($typeKey)) { throw ("The register is refused: this version does not know the type '{0}'." -f $typeKey) }
            $state = Get-IbrRegisterText $item 'state' '^(Created|Unknown|Untrusted)$'
            $endpoint = Get-IbrRegisterText $item 'endpoint'
            # The address and the id are used in a request: only an address of the catalog.
            if ($endpoint) { Assert-IbrTypeEndpoint -Type $types[$typeKey] -Endpoint $endpoint }
            [pscustomobject][ordered]@{
                key = $key; state = $state; message = Get-IbrRegisterText $item 'message' -MaxLength 20000
                seq = [int](Get-IbrRegisterText $item 'seq' '^\d{1,9}$')
                targetId = Get-IbrRegisterText $item 'targetId' $(if ($state -eq 'Created') { '^[A-Za-z0-9_.\-]+$' } else { '^$' })
                displayName = Get-IbrRegisterText $item 'displayName'
                rollback = Get-IbrRegisterText $item 'rollback' $(if ($state -eq 'Created') { '^(None|Deleted|Failed|Unknown)$' } else { '^$' })
                createdUtc = Get-IbrRegisterText $item 'createdUtc' $date
                copySuffix = Get-IbrRegisterText $item 'copySuffix'
                endpoint = $endpoint
            }
        }
        [pscustomobject][ordered]@{
            runId = $runId; sourceTenantId = Get-IbrRegisterText $entry 'sourceTenantId' $guid; copy = (Get-IbrRegisterText $entry 'copy' '^(True|False)$') -eq 'True'
            stateUtc = Get-IbrRegisterText $entry 'stateUtc' $date; items = @($items)
        }
    }
}

function Export-IbrRestoreRegister {
    <#
    .SYNOPSIS
        Writes the register of one target tenant into a new file protected by a password. A run that is
        damaged or that changed after the tool wrote it is exported as not trusted: the other computer then
        never creates its objects again before a check. Returns Path, Runs, Objects and Problems.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][string]$RunRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][psobject]$Protection
    )
    Assert-IbrRegisterTenant -TenantId $TenantId
    if ($Protection.Kind -ne 'Password') { throw 'A register is always protected by a password.' }
    if (-not $Path.EndsWith($script:IbrRegisterExtension, [StringComparison]::OrdinalIgnoreCase)) { $Path += $script:IbrRegisterExtension }
    if (Test-Path -LiteralPath $Path) { throw ('The file {0} already exists: choose another name.' -f $Path) }
    $records = [Collections.Generic.List[object]]::new()
    [void](Read-IbrJournalCreateEvidence -RunRoot $RunRoot -TargetTenantId $TenantId -IncludeCopy -RecordSink $records)
    $kept = @($records | Where-Object { @($_.items).Count -gt 0 })
    if ($kept.Count -eq 0) { throw ('No restore of this computer created an object in tenant {0}: there is nothing to export.' -f $TenantId) }
    if (-not $PSCmdlet.ShouldProcess($Path, 'Write the restore register')) { return $null }
    $register = [pscustomobject][ordered]@{
        kind = $script:IbrRegisterKind; schema = $script:IbrRegisterSchema; registerId = [guid]::NewGuid().ToString(); toolVersion = (Get-IbrToolInfo).ToolVersion
        createdUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture); targetTenantId = $TenantId; runs = $kept
    }
    $work = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IBR-Register-' + [guid]::NewGuid().ToString('N'))
    try {
        Save-IbrJsonFile -Path (Join-Path $work $script:IbrRegisterFile) -InputObject $register -Confirm:$false
        [void](Protect-IbrBackupFolder -Path $work -Protection $Protection -DestinationPath $Path -Metadata @{ kind = $script:IbrRegisterKind } -Confirm:$false)
    }
    finally { Remove-IbrPlainFolder -Path $work }
    $items = @($kept | ForEach-Object { $_.items })
    return [pscustomobject]@{ Path = $Path; Runs = $kept.Count; Objects = @($items | Where-Object state -eq 'Created').Count; Problems = @($items | Where-Object state -ne 'Created').Count }
}

function Import-IbrRestoreRegister {
    <#
    .SYNOPSIS
        Checks a register and keeps it with the restore runs of its tenant, sealed for this Windows account.
        Refused: wrong password, changed or damaged file, another tenant, a type or an address that is not in
        the catalog. Writes nothing to the tenant. Returns Path, Runs, Objects and Problems.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$RunRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][psobject]$Protection
    )
    Assert-IbrRegisterTenant -TenantId $TenantId
    $header = Read-IbrArchiveHeader -Path $Path
    if ([string]$header.protection.kind -ne 'Password' -or [string](Get-IbrRegisterText $header.metadata 'kind') -ne $script:IbrRegisterKind) { throw 'This file is not a restore register protected by a password.' }
    $content = Open-IbrArchiveContent -Path $Path -Protection $Protection
    if ($null -eq $content) { throw 'The register is too large.' }
    try {
        if (-not $content.Files.ContainsKey($script:IbrRegisterFile) -or $content.Sizes[$script:IbrRegisterFile] -gt $script:IbrRegisterMaxSize) { throw 'This file holds no usable restore register.' }
        $reader = [IO.StreamReader]::new($content.Files[$script:IbrRegisterFile].Open(), [Text.Encoding]::UTF8)
        try { $document = ConvertFrom-IbrJson -Json $reader.ReadToEnd() } finally { $reader.Dispose() }
    }
    finally { Close-IbrBackupContent -Content $content }
    [void](Get-IbrRegisterText $document 'kind' ('^{0}$' -f $script:IbrRegisterKind))
    if ([int](Get-IbrRegisterText $document 'schema' '^\d{1,4}$') -gt $script:IbrRegisterSchema) { throw 'The register was made by a later version: update the application on this computer.' }
    $registerTenant = Get-IbrRegisterText $document 'targetTenantId'
    if ($registerTenant -ne $TenantId) { throw ('The register is for tenant {0}, not for tenant {1}. Nothing was imported.' -f $registerTenant, $TenantId) }
    $registerId = Get-IbrRegisterText $document 'registerId' '^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$'
    $runs = @(ConvertTo-IbrRegisterRecord -Run @($document.runs | Where-Object { $null -ne $_ }) -Catalog $Catalog)
    $clean = ConvertTo-IbrJson -Compress -InputObject ([pscustomobject][ordered]@{ registerId = $registerId; createdUtc = Get-IbrRegisterText $document 'createdUtc' '^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ$'; targetTenantId = $TenantId; runs = $runs })
    $seal = Protect-IbrSealedText -Name ('register|{0}|{1}' -f $TenantId.ToLowerInvariant(), $registerId) -Text $clean
    $target = Join-Path (Get-IbrImportedRegisterFolder -RunRoot $RunRoot -TargetTenantId $TenantId) ('{0}.{1}.json' -f $registerId, $seal.KeyId)
    if (-not $PSCmdlet.ShouldProcess($target, 'Import the restore register')) { return $null }
    Save-IbrJsonFile -Path $target -Confirm:$false -InputObject ([pscustomobject][ordered]@{
            registerId = $registerId; importedUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture); keyId = $seal.KeyId; seal = $seal.Seal; register = $clean
        })
    $items = @($runs | ForEach-Object { $_.items })
    return [pscustomobject]@{ Path = $target; Runs = $runs.Count; Objects = @($items | Where-Object state -eq 'Created').Count; Problems = @($items | Where-Object state -ne 'Created').Count }
}

Export-ModuleMember -Function @('Export-IbrRestoreRegister', 'Import-IbrRestoreRegister')

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBnIqKmOJkQdK2X
# DtjSZYLSFGm8tCm7wTA0u28wwmXbsaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIH7EZwFLxq5THqjbjCK1A3mA48LIh9cG98KdBFYNZHqIMA0GCSqG
# SIb3DQEBAQUABIIBgB2RxWIk3uz3GNxnnXSo9nNNU+lAxr4D0f7H0zr8Ix4gse5V
# LmGR87wil/UmGlPpQZoGpy5r9RiKzsShHOb7JLhBY6x91wNPtvpUT9LQQJ9HjviG
# Xfr2z0fie9fm5PmAGE5ka0GjZ+80/+N5p89LAQ2Li2m0JI+FrggR8H9Ha7OU3U8Y
# uHSZC9dGBNlqZ2kyj/8+93sJFOpqEr5SDEaaoakkTiB3D9CXpUNPfNvXSd4MG1FZ
# Xmuz2TNaPHdAL1Pgu1Yf3jPyzp8tjWAmly/Q3AQe3hmC05pLZUL+VrkMh5df+SvO
# LtKJ4sp/fMjg3HUEu9MMGPlqKn9Mv4PdwCIX7EkPWb3bo7h3GaOLX7xm4XZgr4aO
# rB6PPSMAr3YDshPYxzE5fCccf9CJ2FU8hAJW4RQ3HNfuaSSljEWtYJsUk1UrOt6a
# jXiiIdPctU7/ea6r7ml7vM85nfpMEj1HJoc+ItdoYe4bpcOk6CHW0xnz7jh182mN
# IX7xCVBVQMJhxlBCxqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTJaMC8GCSqGSIb3DQEJBDEiBCA7LrlM7tZ/tNtk1EUi4idU8p9Ju20QIm9Kxl2M
# rnppGTANBgkqhkiG9w0BAQEFAASCAgCLKnCy1eV+BWh4vBfiINbYEH0XfyKxyDuO
# 8twT+JstL4xp1oh0pAE1Z+JE+6eX0Qx4feQCQtnfIMaZdHctHvEO3oeV+4yCG4Pj
# ftSeVub4z6Hlixs1DLaY9DNgcglkUjYtBwwYe/M1tK1UWGTENtuIJ2qcwwFHDClQ
# 64LecDaC7fdQZd+Ch7rcuIq7o9WLTJzZSLahh72qrHm/WJN+upKEEmm8z9V3ZK8z
# weTvLwWpaebd+fAEb1f7v9NKDgE4tydo5ncJ8jwf44dfmpVgSPE7kOkNzpcvhGHn
# RIE4/7GBQ6JJBtAmQfKCXiGtCLHmBGb1xaQPvp+LlB31girdF4hVudOlvxl46etm
# 3xVkg845uJw/R97DR/h114sde7QRmLx+IgRJ+53jy/ip9l1DvWpO9ZRV+8K8X6zw
# CUV+wkGbF+0BfWvOFAV+IrXO1B4fi9nUhNJjrYC4G9HrpRVaj2cVWG2O93RrFB8L
# wqb8KuGnC7nxtnw9u+zvXHET3wFozfEkimPrVJtt4nyIVFUIbBcwivl7nve4hhaF
# IBt0/tcQJvqtcY2bXGTtM4Q4cEM1iIySskfmEHwtgiUMsckB8UXTIUzGoNj2Jozj
# NpfwLADXxkgk0/XPdIk0nr2iFBCXn5MUAe3e9nPxGr6MFBasKek3hDtqx3KqnDOr
# djoA3oZnKA==
# SIG # End signature block
