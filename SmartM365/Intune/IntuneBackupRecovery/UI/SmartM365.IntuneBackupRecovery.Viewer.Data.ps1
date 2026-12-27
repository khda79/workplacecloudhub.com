#Requires -Version 7.5
<#
.SYNOPSIS
    Opens a backup for the viewer: offline, read only, and without its secret values.

.DESCRIPTION
    Dot-sourced by the viewer and by its background runspace, after Gui.Masking.ps1 and
    Viewer.Menu.ps1. The engine opens and checks the backup; this file then keeps only what the
    viewer shows. Three rules:
    - no request: the Graph transport is replaced by one that refuses everything;
    - no write in a backup: files are only read. An encrypted archive is read in memory by the engine;
      only a very large one is extracted to a temporary folder, overwritten and removed before the
      backup is shown;
    - no secret value: recognized secrets are replaced before the backup is handed to the window.
      Scripts and custom values stay in memory, hidden until "Show content" is asked for.

.VERSION
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

$script:IbrViewerModuleFiles = @(
    'Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Seal.psm1',
    'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Protection.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1',
    'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1',
    'Modules\SmartM365.IntuneBackupRecovery.Compare.psm1'
)
$script:IbrViewerTempName = '^SmartM365-IBR-(Open|Verify|Backup)-[0-9a-f]{32}$'

function Disable-IbrViewerNetwork {
    <#
    .SYNOPSIS
        Refuses every Graph request of this process, reads included.
    #>
    Set-IbrGraphTransport -Transport { throw 'The backup viewer works offline: the Graph request was refused, nothing was sent.' }
    Set-IbrGraphSessionMode -Mode ReadOnly -Reason 'backup viewer' -Confirm:$false
}

function Initialize-IbrViewerEngine {
    <#
    .SYNOPSIS
        Loads the engine, blocks the network, then returns the catalog.
    #>
    param([Parameter(Mandatory = $true)][string]$AppRoot)
    foreach ($file in $script:IbrViewerModuleFiles) { Import-Module (Join-Path $AppRoot $file) -Force -Global }
    Disable-IbrViewerNetwork
    return (Import-IbrCatalog -Path (Join-Path $AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName))
}

function Get-IbrViewerProtectionKind {
    <#
    .SYNOPSIS
        What is needed to open a backup: None (folder), Password or Certificate.
    #>
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-IbrArchivePath -Path $Path)) { return 'None' }
    return [string](Read-IbrArchiveHeader -Path $Path).protection.kind
}

function Format-IbrViewerTime {
    <#
    .SYNOPSIS
        Graph or manifest time as yyyy-MM-dd HH:mm (UTC); any other text is returned as it is.
    #>
    param([AllowEmptyString()][string]$Time)
    if ($Time -match '^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2})') { return '{0} {1}' -f $Matches[1], $Matches[2] }
    return $Time
}

function Get-IbrViewerSecretState {
    <#
    .SYNOPSIS
        Secret fields of an object, by path and state. Never a value.
    #>
    param([Parameter(Mandatory = $true)]$Information, [AllowEmptyCollection()][string[]]$MaskedPath = @())
    $states = [ordered]@{}
    foreach ($entry in @(Get-IbrObjectPropertyOrDefault $Information 'secretsNotExported' @())) { if ($entry) { $states[([string]$entry -replace ' \(.*$', '')] = 'Not in the backup' } }
    foreach ($entry in @(Get-IbrObjectPropertyOrDefault $Information 'secretsIncluded' @())) { if ($entry) { $states[([string]$entry -replace ' \(.*$', '')] = 'Present, hidden' } }
    # A value replaced by the masking and listed nowhere: the backup has it. A listed path can point to its holder.
    foreach ($path in $MaskedPath) { if (-not $states.Contains($path) -and -not $states.Contains(($path -replace '\.value$', ''))) { $states[$path] = 'Present, hidden' } }
    foreach ($path in $states.Keys) { [pscustomobject]@{ Path = [string]$path; State = [string]$states[$path] } }
}

function ConvertTo-IbrViewerBackup {
    <#
    .SYNOPSIS
        Backup as shown by the viewer, from the source opened by the engine: rows for the lists and
        details without secret values. The source itself is not kept.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Source, [Parameter(Mandatory = $true)][psobject]$Catalog)
    $types = @{}
    $places = @{}
    foreach ($type in @($Catalog.types)) { $types[[string]$type.key] = $type }
    $empty = [pscustomobject]@{}
    $rows = [Collections.Generic.List[object]]::new()
    $details = [Collections.Generic.List[object]]::new()
    # State of the app packages when the backup was made; nothing for a backup made without them. The library is not read.
    $packages = @($Source.Integrity.Packages | Where-Object { $null -ne $_ })
    $packageOf = @{}
    foreach ($entry in $packages) { $packageOf[[string](Get-IbrObjectPropertyOrDefault $entry 'appId' '')] = $entry }
    foreach ($item in @($Source.Items)) {
        $problems = [Collections.Generic.List[string]]::new()
        foreach ($problem in @($item.Problems)) { $problems.Add([string]$problem) }
        $information = $null; $object = $null; $assignments = @(); $secrets = @()
        if ($null -ne $item.Envelope) {
            # Closed by default: an object that cannot be masked is listed, its content is dropped.
            try {
                if ((Get-IbrObjectPropertyOrDefault $item.Envelope 'object' $null) -isnot [Management.Automation.PSCustomObject] -or $null -eq (Get-IbrObjectPropertyOrDefault $item.Envelope 'ibr' $null)) { throw 'unexpected file content' }
                $display = Get-IbrGuiDisplayObject -Envelope $item.Envelope -ShowContent
                $maskedAssignments = @(if ($null -ne $item.Assignments -and @($item.Assignments).Count) { (Get-IbrGuiDisplayObject -Envelope ([pscustomobject]@{ ibr = $empty; object = [pscustomobject]@{ list = @($item.Assignments) } }) -ShowContent).Object.list })
                $secrets = @(Get-IbrViewerSecretState -Information $item.Envelope.ibr -MaskedPath $display.SecretPaths)
                $information = $item.Envelope.ibr; $object = $display.Object; $assignments = $maskedAssignments
            }
            catch { $information = $null; $object = $null; $assignments = @(); $secrets = @(); $problems.Add('The object cannot be shown: ' + $_.Exception.Message) }
        }
        $typeKey = [string]$item.TypeKey
        if (-not $places.ContainsKey($typeKey)) { $places[$typeKey] = Get-IbrViewerMenuPlace -TypeKey $typeKey }
        $place = $places[$typeKey]
        $type = $types[[string]$item.TypeKey]
        $limitations = @(if ($null -ne $information) { foreach ($note in @(Get-IbrObjectPropertyOrDefault $information 'limitations' @())) { if ($note) { $note } } })
        $warnings = @(if ($null -ne $information) { foreach ($note in @(Get-IbrObjectPropertyOrDefault $information 'warnings' @())) { if ($note) { $note } } })
        $missing = 0
        foreach ($secret in $secrets) { if ($secret.State -eq 'Not in the backup') { $missing++ } }
        $index = $rows.Count
        $rows.Add([pscustomobject][ordered]@{
                Index       = $index
                Menu        = $place.Menu
                SubMenu     = $place.SubMenu
                TypeKey     = [string]$item.TypeKey
                TypeName    = $(if ($null -ne $type) { [string]$type.displayName } else { [string]$item.TypeKey })
                Name        = [string]$item.DisplayName
                Id          = [string]$item.SourceId
                Description = $(if ($null -ne $object) { [string](Get-IbrObjectPropertyOrDefault $object 'description' '') } else { '' })
                Modified    = $(if ($null -ne $object) { Format-IbrViewerTime -Time ([string](Get-IbrObjectPropertyOrDefault $object 'lastModifiedDateTime' '')) } else { '' })
                Assignments = $assignments.Count + @(if ($null -ne $object) { Get-IbrObjectPropertyOrDefault $object 'roleAssignments' @() | Where-Object { $_ } }).Count
                Limited     = $limitations.Count -gt 0
                Notes       = $limitations.Count + $warnings.Count
                State       = $(if ($problems.Count) { 'Problem' } elseif ($limitations.Count) { 'Limited' } elseif ($missing) { 'Secret missing' } elseif ($warnings.Count) { 'Note' } else { '' })
                SecretsMissing = $missing
                SecretsHidden  = $secrets.Count - $missing
                Readable    = $null -ne $object
                Problems    = $problems -join ' | '
            })
        $details.Add([pscustomobject]@{
                File        = [string]$item.File
                Envelope    = $(if ($null -ne $object) { [pscustomobject]@{ ibr = $information; object = $object } } else { $null })
                Assignments = $assignments
                Secrets     = $secrets
                Problems    = $problems.ToArray()
                Package     = $(if ($typeKey -eq 'AppWithContent') { $packageOf[[string]$item.SourceId] })
            })
    }
    $manifest = $Source.Manifest
    return [pscustomobject]@{
        Path          = [string]$Source.Path
        Encrypted     = [bool]$Source.Encrypted
        TenantId      = [string](Get-IbrObjectPropertyOrDefault $manifest 'tenantId' '')
        TenantName    = [string](Get-IbrObjectPropertyOrDefault $manifest 'tenantDisplayName' '')
        CreatedUtc    = [string](Get-IbrObjectPropertyOrDefault $manifest 'createdUtc' '')
        Status        = [string](Get-IbrObjectPropertyOrDefault $manifest 'status' '')
        ToolVersion   = [string](Get-IbrObjectPropertyOrDefault $manifest 'toolVersion' '')
        IntuneRelease = $(if ([string](Get-IbrObjectPropertyOrDefault $manifest 'intuneServiceReleaseStatus' '') -eq 'Available') { [string]$manifest.intuneServiceRelease } else { 'Unknown' })
        SecretValues  = [int](Get-IbrObjectPropertyOrDefault $manifest 'secretValues' 0)
        Warnings      = @(Get-IbrObjectPropertyOrDefault $manifest 'warnings' @())
        TypeResults   = @(Get-IbrObjectPropertyOrDefault $manifest 'types' @())
        Unclassified  = @(Get-IbrObjectPropertyOrDefault $manifest 'unclassified' @())
        Integrity     = [pscustomobject]@{ Valid = [bool]$Source.Integrity.Valid; Errors = @($Source.Integrity.Errors); Warnings = @($Source.Integrity.Warnings); Note = [string]$Source.Integrity.Note }
        References    = $Source.References
        Packages      = $packages
        Rows          = $rows.ToArray()
        Details       = $details.ToArray()
    }
}

function Open-IbrViewerBackup {
    <#
    .SYNOPSIS
        Opens a backup folder or an encrypted archive. The password is released in every case,
        also when the archive cannot be opened.
    #>
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][psobject]$Catalog, [AllowNull()][Security.SecureString]$Password)
    try {
        Disable-IbrViewerNetwork
        $protection = if ($null -ne $Password) { [pscustomobject]@{ Kind = 'Password'; Password = $Password; Iterations = 0 } } else { $null }
        return (ConvertTo-IbrViewerBackup -Source (Open-IbrBackupSource -Path $Path -Catalog $Catalog -Protection $protection) -Catalog $Catalog)
    }
    finally { if ($null -ne $Password) { $Password.Dispose() } }
}

function Get-IbrViewerLeftoverFolder {
    <#
    .SYNOPSIS
        Clear folders left in the temporary folder by a process that was killed while it opened or
        wrote an archive. Removable tells that the folder is old enough (24 hours) not to be in use.
    #>
    param([string]$TempPath = [IO.Path]::GetTempPath(), [int]$MinimumHours = 24)
    foreach ($folder in @(Get-ChildItem -LiteralPath $TempPath -Directory -Filter 'SmartM365-IBR-*' -ErrorAction SilentlyContinue)) {
        if ($folder.Name -cnotmatch $script:IbrViewerTempName) { continue }
        $time = if ($folder.CreationTimeUtc -gt $folder.LastWriteTimeUtc) { $folder.CreationTimeUtc } else { $folder.LastWriteTimeUtc }
        [pscustomobject]@{ Path = $folder.FullName; TimeUtc = $time; Removable = $time -lt [datetime]::UtcNow.AddHours(-$MinimumHours) }
    }
}

function Remove-IbrViewerLeftoverFolder {
    <#
    .SYNOPSIS
        Overwrites and removes one leftover folder, after the confirmation given in the window. Checks
        again its name, place and age, and refuses a folder that holds a link.
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param([Parameter(Mandatory = $true)][string]$Path, [string]$TempPath = [IO.Path]::GetTempPath(), [int]$MinimumHours = 24)
    $found = @(Get-IbrViewerLeftoverFolder -TempPath $TempPath -MinimumHours $MinimumHours | Where-Object { $_.Path -eq $Path -and $_.Removable })
    if ($found.Count -ne 1) { throw "This folder is not a leftover of the tool, or it is too recent: $Path" }
    $entries = @(Get-Item -LiteralPath $Path -Force) + @(Get-ChildItem -LiteralPath $Path -Recurse -Force)
    if (@($entries | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }).Count) { throw "This folder holds a link and was not removed: $Path" }
    if ($PSCmdlet.ShouldProcess($Path, 'Overwrite and remove the decrypted files')) { Remove-IbrPlainFolder -Path $Path }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBzO2U/gwsqlJ2f
# eO+j9Gxcz0VxELIKo4LGUnfP1oT19KCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDlqNOBX6+oI4i10tiWIsX8t0zKrDGgS910DogzGCpH0MA0GCSqG
# SIb3DQEBAQUABIIBgAXWkuXzRHYPoXVhJMjqVfCm6p5nSXxAHXKLuKxDYg5o7S/P
# yk/XS08k01RR03qw8JJnBS2vJPjnupCMIGK9acfPlL0mziAqt/XsfKYK3Sz5pyYl
# vlgxVXkWAapw/MxrdKB9ff9yep5A6KkwNQdIgk0+EzQN/eph1Qq7MYo1SdXGT6Dc
# FCWaW89rGDajKWpnH+ovYGHh1gUHyM4+mj/JgZgscXXXqxsvjpKxTzzpytsICC4C
# /5s43XxlGEirZ+APKrRv1qd27n+bbvgV2xTVDlOGj7n0XlzfnuLV+j6VrwrwRAyk
# kgQ1/kpotDNux+Txs4kaK9ljl8p/fUzcMZc9evOFTc75CrRxkpwqwidi1+HkuIqB
# 33OZZl1faPM7XEyQ9bYAVjad5mpdzKJ6RLca3f/O7rAuxwocxyhVxagCiqaWQvA/
# 0jMqFdTnd8k8ZH6JoVVGyuDtgpDAQF/C8UZuqVBLlxJv4vVhlnFEi3kLXs/A9zN+
# bOggb2NoBmYYNX9+IqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTU1
# MzFaMC8GCSqGSIb3DQEJBDEiBCCNjzVimW+BQS9xdu3C3EGjTfyHnyO9pT9SIKlc
# BR5BjjANBgkqhkiG9w0BAQEFAASCAgBojIAx0TWg2hRv18VTAWrjed6mrolorq+I
# FPgWLOb6XD6isr+w9QH6H3eW03aYoPMxac5n9Eh4lo0EmtMuocKnmc4J6r3kQMgn
# 2sTjIrisoOXDfaiXaYgnOWDi8RORyrt+8tzVoMLFGxq25FFAfl5L+uLTI3B2TnpH
# FxCKU+Z6DlKTGUdxSd839oEb+Q8BwC82snitQLyZOI6Bvi2W2yUfAe54TFzsBDI5
# XCHrTZZb7b63SOAtl5I05YFBTciUr88E6xdnfPKseZ2JLh5kU4jjcsQ0I4e4AmTn
# cmcBR+Dbfe8W57pQ0f+7pIeBM9/z35iKBfsUrQ3qeZG5LxZs3SNIw+bw+yKNJMCe
# ui1/a0ykfMdJ0di0tw6uiFzpFvm8NgusN5xWdW+N+WdC0/9Nt6wXhKiizjfzY5+W
# p/v/ARLwZYndbo3ZDiz9PFsRRPhhXn7nCzbKEinwkfuSSMoKbd24drhHW58FBuf7
# xDhLqilDLdqW0Hx4Una3ocfvz/KJ6Y4P89UyBDBjckAuHy2ytlXwIrPMhXFMkBh2
# Z62Q45Z6353rEq4s3n2ykap5Vy2vfsiDTBVi8weNcrLDGku51XKLwuSlQAfxdXkD
# mV0ybrCxAl4A9N2WWZJ78uOUg7EdukGzrsMie3al8BIKYtdr8sG4HXqpcRCjUa09
# BKycnYybww==
# SIG # End signature block
