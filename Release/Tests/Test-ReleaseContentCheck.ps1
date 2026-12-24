#Requires -Version 5.1
<# .VERSION 1.1.0 #>
# Offline tests of the release content check. Every secret is synthetic and assembled at run time.
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$release = Split-Path $PSScriptRoot -Parent
$check = Join-Path $release 'Test-WorkplaceCloudHubReleaseContent.ps1'
$publisher = Join-Path $release 'Publish-WorkplaceCloudHubRelease.ps1'
Add-Type -AssemblyName System.IO.Compression
$script:checks = 0
$temp = Join-Path ([IO.Path]::GetTempPath()) ('WCH-ReleaseContentTest-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($temp)
$termsFile = Join-Path $temp 'terms.txt'
[IO.File]::WriteAllText($termsFile, "# private list`r`nZorglub Industries`r`nSoci$([char]0xE9)t$([char]0xE9) Zorg`r`n", [Text.UTF8Encoding]::new($false))

function Assert-That($Value, [string]$Message) { if (-not $Value) { throw $Message }; $script:checks++ }
function ConvertTo-Bytes($Value) { if ($Value -is [byte[]]) { return , $Value }; return , [Text.Encoding]::UTF8.GetBytes([string]$Value) }
function New-Zip([Collections.IDictionary]$Entries) {
    $memory = [IO.MemoryStream]::new()
    $zip = [IO.Compression.ZipArchive]::new($memory, [IO.Compression.ZipArchiveMode]::Create, $true)
    foreach ($name in $Entries.Keys) {
        $stream = $zip.CreateEntry($name).Open()
        $bytes = ConvertTo-Bytes $Entries[$name]
        $stream.Write($bytes, 0, $bytes.Length)
        $stream.Dispose()
    }
    $zip.Dispose()
    return , $memory.ToArray()
}
function New-Asset([string]$Name, $Content) {
    $folder = Join-Path $temp ([guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($folder)
    $file = Join-Path $folder $Name
    [IO.File]::WriteAllBytes($file, (ConvertTo-Bytes $Content))
    return $file
}
function Assert-Clean([string]$Label, [string]$Name, $Content) {
    $result = & $check -Path (New-Asset $Name $Content) -PrivateTermsPath $termsFile
    Assert-That $result.Clean "$Label was refused"
    return $result
}
function Assert-Refused([string]$Label, [string]$Name, $Content, [string]$Expected) {
    $message = ''
    try { [void](& $check -Path (New-Asset $Name $Content) -PrivateTermsPath $termsFile) } catch { $message = $_.Exception.Message }
    Assert-That $message "$Label was accepted"
    Assert-That ($message.Contains($Expected)) "${Label}: unexpected reason: $message"
    Assert-That (-not $message.Contains($script:token)) "$Label printed the secret value"
}

try {
    $script:token = 'gh' + 'p_' + ('aB3' * 12)
    $secret = "line one`r`n`$t = '$script:token'`r`n"
    $app = @{ 'app/tool.ps1' = 'Write-Output 1'; 'app/Computers.txt' = "# one name per line`r`n`r`n" }

    [void](Assert-Clean 'Normal package' 'tool.zip' (New-Zip $app))
    $result = Assert-Clean 'Package with an image' 'tool.zip' (New-Zip @{ 'a/screen.png' = 'x' })
    Assert-That ($result.ReviewManually.Count -eq 1) 'The image is not listed for manual review'
    [void](Assert-Clean 'Reviewed line' 'notes.md' "token $script:token secret-scan:allow")

    Assert-Refused 'Secret in notes' 'notes.md' $secret 'notes.md:2  [GitHub token]'
    Assert-Refused 'Secret in a package' 'tool.zip' (New-Zip @{ 'app/a.ps1' = $secret }) 'tool.zip!app/a.ps1:2  [GitHub token]'
    $many = "same line`n" * 50 + $secret
    Assert-Refused 'Line number after repeated lines' 'notes.md' $many 'notes.md:52  [GitHub token]'
    $workbook = New-Zip @{ 'xl/sharedStrings.xml' = "<t>$script:token</t>" }
    Assert-Refused 'Secret in a nested workbook' 'tool.zip' (New-Zip @{ 'docs/list.xlsx' = $workbook }) 'list.xlsx!xl/sharedStrings.xml'
    Assert-Refused 'Renamed nested archive' 'tool.zip' (New-Zip @{ 'data.bin' = $workbook }) '[GitHub token]'
    Assert-Refused 'ZIP appended to another file' 'setup.exe' ([byte[]]([byte[]](77, 90, 1, 2, 3, 4) + $workbook)) 'cannot be inspected'
    Assert-Refused 'UTF-16 secret' 'tool.zip' (New-Zip @{ 'a.txt' = [Text.Encoding]::Unicode.GetBytes($secret) }) '[GitHub token]'
    $memory = [IO.MemoryStream]::new()
    $gzip = [IO.Compression.GZipStream]::new($memory, [IO.Compression.CompressionMode]::Compress)
    $bytes = ConvertTo-Bytes $secret
    $gzip.Write($bytes, 0, $bytes.Length)
    $gzip.Dispose()
    Assert-Refused 'Secret in gzip' 'data.gz' $memory.ToArray() '[GitHub token]'
    Assert-Refused 'Key store' 'tool.zip' (New-Zip @{ 'cert/sign.pfx' = 'x' }) '[key store file]'

    Assert-Refused 'Marker on a very long line' 'tool.zip' (New-Zip @{ 'a.xml' = "<t>secret-scan:allow</t>" + '<b/>' * 300 + "<t>$script:token</t>" }) '[GitHub token]'
    Assert-Refused 'Marker before a lone CR' 'notes.md' "secret-scan:allow`rtoken $script:token" 'notes.md:2  [GitHub token]'
    $tar = New-Object byte[] 1024
    [Array]::Copy([Text.Encoding]::ASCII.GetBytes('ustar'), 0, $tar, 257, 5)
    Assert-Refused 'Renamed TAR' 'data.bin' $tar 'TAR format'
    $memory = [IO.MemoryStream]::new()
    $gzip = [IO.Compression.GZipStream]::new($memory, [IO.Compression.CompressionMode]::Compress)
    $gzip.Write($tar, 0, $tar.Length)
    $gzip.Dispose()
    Assert-Refused 'TAR in gzip' 'data.gz' $memory.ToArray() 'TAR format'
    # A hidden local entry: 40 bytes added before the directory, whose offset is corrected.
    $plain = New-Zip @{ 'a.txt' = 'x' }
    $endRecord = $plain.Length - 22
    $offset = [BitConverter]::ToUInt32($plain, $endRecord + 16)
    $hidden = [byte[]]($plain[0..($offset - 1)] + (New-Object byte[] 40) + $plain[$offset..($plain.Length - 1)])
    [Array]::Copy([BitConverter]::GetBytes([uint32]($offset + 40)), 0, $hidden, $endRecord + 40 + 16, 4)
    Assert-Refused 'Unreferenced ZIP bytes' 'tool.zip' $hidden 'no entry refers to'

    # .intunewin: 32 bytes HMAC, 16 bytes IV, then the AES encrypted ZIP.
    function New-IntuneWin([byte[]]$Inner, [bool]$WithDetection = $true) {
        $aes = [Security.Cryptography.Aes]::Create()
        $encryptor = $aes.CreateEncryptor()
        $cipher = $encryptor.TransformFinalBlock($Inner, 0, $Inner.Length)
        $entries = @{ 'IntuneWinPackage/Contents/IntunePackage.intunewin' = [byte[]]((New-Object byte[] 32) + $aes.IV + $cipher) }
        if ($WithDetection) {
            $entries['IntuneWinPackage/Metadata/Detection.xml'] = "<A><EncryptionKey>$([Convert]::ToBase64String($aes.Key))</EncryptionKey><InitializationVector>$([Convert]::ToBase64String($aes.IV))</InitializationVector></A>"
        }
        return , (New-Zip $entries)
    }
    [void](Assert-Clean 'Clean Intune package' 'tool.intunewin' (New-IntuneWin (New-Zip $app)))
    Assert-Refused 'Secret in an Intune package' 'tool.intunewin' (New-IntuneWin (New-Zip @{ 'a.ps1' = $secret })) '[GitHub token]'
    Assert-Refused 'Intune package without key' 'tool.intunewin' (New-IntuneWin (New-Zip $app) $false) 'cannot be inspected'

    Assert-Refused 'Private term' 'tool.zip' (New-Zip @{ 'README.md' = 'for ZORGLUB industries' }) 'private term, line 2'
    Assert-Refused 'Accented private term' 'notes.md' "chez soci$([char]0xE9)t$([char]0xE9) zorg" 'private term, line 3'
    Assert-Refused 'Accented UTF-16 private term' 'notes.md' ([Text.Encoding]::Unicode.GetBytes("Soci$([char]0xE9)t$([char]0xE9) Zorg")) 'private term, line 3'
    Assert-Refused 'Private term in an entry name' 'tool.zip' (New-Zip @{ 'Zorglub Industries/a.txt' = 'x' }) 'private term, line 2'
    foreach ($name in 'Config/prod.local.json', 'Config/prod.teams.local.json.txt', 'run.log', 'memory.local.md', '.private/a.txt', 'DevicesIntune.csv') {
        Assert-Refused "Local file $name" 'tool.zip' (New-Zip @{ $name = 'x' }) '[local-only file]'
    }
    Assert-Refused 'Filled device list' 'tool.zip' (New-Zip @{ 'Computers.txt' = "# names`r`nPC-0001" }) '[device list with content]'

    # What cannot be opened is refused.
    Assert-Refused 'Damaged ZIP' 'tool.zip' 'not a zip' 'cannot be inspected'
    Assert-Refused '7z archive' 'tool.zip' (New-Zip @{ 'a.dat' = [byte[]](0x37, 0x7A, 0xBC, 0xAF, 0x27, 0x1C, 0, 4) }) 'cannot be opened'
    $encrypted = New-Zip @{ 'a.txt' = 'x' }
    for ($i = 0; $i -lt $encrypted.Length - 4; $i++) {
        if ([BitConverter]::ToUInt32($encrypted, $i) -eq 0x02014b50) { $encrypted[$i + 8] = $encrypted[$i + 8] -bor 1 }
    }
    Assert-Refused 'Password-protected ZIP' 'tool.zip' $encrypted 'encrypted ZIP entry'
    $deep = New-Zip $app
    foreach ($level in 1..10) { $deep = New-Zip @{ 'p.zip' = $deep } }
    Assert-Refused 'Excessive nesting' 'tool.zip' $deep 'nesting limit'

    $rejected = $false
    try { [void](& $check -Path (New-Asset 'n.md' 'x') -PrivateTermsPath (Join-Path $temp 'missing.txt')) } catch { $rejected = $true }
    Assert-That $rejected 'A missing private list was ignored'
    $rejected = $false
    try { [void](& $check -Path (New-Asset 'n.md' 'x') -Text 'Tool for Zorglub Industries' -PrivateTermsPath $termsFile) } catch { $rejected = $true }
    Assert-That $rejected 'A private term in the title was accepted'

    # The publisher must refuse before any GitHub call.
    $calls = @{ Gh = 0 }
    function gh { $calls.Gh++; $global:LASTEXITCODE = 0 }
    $notes = New-Asset 'notes.md' 'More tools: https://workplacecloudhub.com/tools/'
    $common = @{ Repository = 'example/tool'; Tag = 'v1.0.0'; TargetCommit = 'a' * 40; NotesPath = $notes; Publish = $true }
    $rejected = $false
    try { [void](& $publisher @common -AssetPath (New-Asset 'tool.zip' (New-Zip @{ 'a.ps1' = $secret }))) } catch { $rejected = $_.Exception.Message -like '*GitHub token*' }
    Assert-That ($rejected -and $calls.Gh -eq 0) 'The publisher did not stop before GitHub'
    $result = & $publisher @common -AssetPath (New-Asset 'tool.zip' (New-Zip $app))
    Assert-That ($result.PublicationAttempted -and $calls.Gh -eq 1 -and $result.ItemsInspected -eq 4) 'The publisher refused a clean release'

    $withImage = New-Asset 'tool.zip' (New-Zip @{ 'screen.png' = 'x' })
    $rejected = $false
    try { [void](& $publisher @common -AssetPath $withImage) } catch { $rejected = $_.Exception.Message -like '*screen.png*' }
    Assert-That ($rejected -and $calls.Gh -eq 1) 'An image was published without review'
    [void](& $publisher @common -AssetPath $withImage -ManualReviewDone)
    Assert-That ($calls.Gh -eq 2) 'A reviewed image was refused'

    [pscustomobject]@{ Pass = $true; Checks = $script:checks; PowerShell = $PSVersionTable.PSVersion.ToString(); Publications = 0 } | ConvertTo-Json
} finally {
    Remove-Item -LiteralPath $temp -Recurse -Force
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCBW5qyhJlTl1+J
# lv1Arf/2PST26bNs49oe08bG3AWGeqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIIo2e6wVX6m7yAfWqlFOV+/9JzBgi/K6A92r4txf6RaEMA0GCSqG
# SIb3DQEBAQUABIIBgHklMAFCT5xCbZVG7DY+gni5u/gjy565JF+xJ76ZKE9gxedE
# 0zJkh9lFuTc/O9DfpnCmjsykt5528YtcLbun/X1vrwbve1DlMpehfkWswFdxx1is
# 2ShjkhKxjn13+y2K73yiyF7jMWddyEbkeCgcjHPY8jiVj5DUu3Yz1KLHqXo1Mfwj
# oDk7asUBOyZkSygc3ura+DziEpccuJ8rnTt9Ejq+0PMv0+I9giUQ4PACItlC8LpG
# 7JHlsuuOZKJY9UX0TrSX8UkBA6OcJedOTy/khzpc53TeqhzC97Qxd0PkXJTQA1HT
# MTFZIw9q5KlqoQmNwJbpV9UbeBRgOXm3t/2Yaih+/c19Yn3Our6cR7GKDvfFQEIq
# u9q5VGdWfaMnuPr5/+642Odl5QGV93t0r/+Q21rZ3ULz3V4GGAcNf450j8X9zvW5
# AWNZxNmyjy/P4JP4zolP+tGJvO38wE1MSiezuoTBujcXLMEtpLG9TFYSwwrm/Rxk
# HZJg/+Il5gJcSg2hqaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwOTAw
# MDBaMC8GCSqGSIb3DQEJBDEiBCA5QkezVY+qH/j2dPUOOkS7III9yxwXvxE+zA7+
# 6LaDAzANBgkqhkiG9w0BAQEFAASCAgBtpdK7nCNLe8KutIVMaIH2APspVFJG9AKd
# 1If+EWDoxVlm1/hFnk2ey/EvY9RQEdtta8caeu/Se0K5JP4YxhUUa1y6tbnZo5BK
# casIGxksNEg6DGCfkTT4sSi/EpaA+kfehYlyDiGM0s6v6dpyeOGujro4LlcaY3qF
# qqrXPYVrbUDQ7cayHA5sTZmv+oZJwnh7ZeJnZMCFoOKlkd+6fUstfxW6OIkvlnYt
# WfZeUiESn8VthQfT5qCF0KWzZvgbccnU06edoxW2YynkAZdU+S1F2roLYEi/uZ9F
# M2T+hiozUmp7FDSKapKC4yQVbggCd48VL6a5ytfjmwEt19Q3lUYVhmokvA9tz3Tb
# DH3TLdag5HFCSNmlZ/48eCsY9cYLmWml5OrdauaGAyXYgM+C0uEC21CzgpZaeklA
# 4kGsgLjV/9TNy15BKM/yS9hl5dyjvEakrJ62rUQbRPq8uYHeBEgwGV+mZHrKV07i
# sos5mL6gVof1iAzYAzJISkCfHLwdPI7xYLHRXPV9D0LnXAUMVXRwFbkiLtOudFEg
# ZWM5gvlslG0I1BTK7YyQdFKxHitm+hj98rRd6ICsxEIbmPUW57l+wstR6Fa0KYsI
# 1kELe9FO7CB8wkbGgBgDXotnlvj1xg7MDb1sLoBC8vOtY7wki1OawUrRfPB/2uNd
# JIP7QolMJg==
# SIG # End signature block
