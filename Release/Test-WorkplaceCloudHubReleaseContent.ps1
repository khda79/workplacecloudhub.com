#Requires -Version 5.1
<#
.VERSION 1.1.0
.SYNOPSIS
Refuses release files that contain secrets, private terms or local-only files.
.DESCRIPTION
Opens every file, including nested ZIP based formats (zip, nupkg, xlsx, docx, pptx, msix), gzip and
.intunewin packages, and checks the content with the secret rules of .githooks/pre-push (single source)
and the private list <git-common-dir>/forbidden-terms.txt. Nothing is extracted next to the inputs and
secret values are never shown. Content that cannot be opened is refused. Nothing is sent anywhere.
A reviewed false positive can carry the marker secret-scan:allow on the same line (under 1000 characters).
.EXAMPLE
.\Release\Test-WorkplaceCloudHubReleaseContent.ps1 -Path C:\Build\Tool-1.0.zip,C:\Build\notes.md
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string[]]$Path,
    # Other published text, such as the release title and tag.
    [string[]]$Text = @(),
    [string]$PrivateTermsPath
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
$repoRoot = Split-Path $PSScriptRoot -Parent
$maxEntries = 100000
$maxBytes = [long]536870912
$maxDepth = 8
$latin1 = [Text.Encoding]::GetEncoding(28591)
$utf8 = [Text.UTF8Encoding]::new($false)

# The secret rules stay in the pre-push hook, so both controls always apply the same ones.
$hook = [IO.File]::ReadAllText((Join-Path $repoRoot '.githooks\pre-push')).Replace("`r`n", "`n")
$rules = [regex]::Matches($hook, "(?s)awk -F '\\t' '\n(function where\(\).*?)\n' `"\`$secret_text`"")
if ($rules.Count -ne 1) { throw 'Release content check: secret rules not found in .githooks/pre-push.' }

$git = @(Get-Command git -CommandType Application -ErrorAction SilentlyContinue)[0]
if (-not $git) { throw 'Release content check: git was not found.' }
$awk = $null
$folder = Split-Path $git.Source -Parent
while ($folder -and -not $awk) {
    $candidate = Join-Path $folder 'usr\bin\awk.exe'
    if (Test-Path -LiteralPath $candidate) { $awk = $candidate }
    $folder = Split-Path $folder -Parent
}
if (-not $awk) {
    $command = @(Get-Command awk -CommandType Application -ErrorAction SilentlyContinue)[0]
    if (-not $command) { throw 'Release content check: awk was not found (it is part of Git for Windows).' }
    $awk = $command.Source
}

if (-not $PrivateTermsPath) {
    $gitDir = & $git.Source -C $repoRoot rev-parse --git-common-dir
    if ($LASTEXITCODE -ne 0) { throw 'Release content check: git directory not found.' }
    if (-not [IO.Path]::IsPathRooted($gitDir)) { $gitDir = Join-Path $repoRoot $gitDir }
    $PrivateTermsPath = Join-Path $gitDir 'forbidden-terms.txt'
}
if (-not (Test-Path -LiteralPath $PrivateTermsPath -PathType Leaf)) {
    throw "Release content check: private terms list not found: $PrivateTermsPath"
}
$terms = @(
    $number = 0
    foreach ($line in [IO.File]::ReadAllLines($PrivateTermsPath)) {
        $number++
        if ($line.Trim() -and -not $line.TrimStart().StartsWith('#')) { [pscustomobject]@{ Line = $number; Value = $line } }
    }
)
if (-not $terms.Count) { throw "Release content check: private terms list is empty: $PrivateTermsPath" }

$state = @{ Entries = 0; Bytes = [long]0; Asset = '' }
$findings = [Collections.Generic.List[string]]::new()
$review = [Collections.Generic.List[string]]::new()

function Add-Finding([string]$Name, [string]$Rule) { $findings.Add("$($state.Asset)  $Name  [$Rule]") }

function Read-Capped([IO.Stream]$Stream) {
    $memory = [IO.MemoryStream]::new()
    $buffer = New-Object byte[] 81920
    while (($read = $Stream.Read($buffer, 0, $buffer.Length)) -gt 0) {
        $state.Bytes += $read
        if ($state.Bytes -gt $maxBytes) { throw 'inspection size limit exceeded' }
        $memory.Write($buffer, 0, $read)
    }
    return , $memory.ToArray()
}

# Position of a consistent ZIP end record, or -1. Also finds a ZIP appended to another file.
function Find-ZipEnd([byte[]]$Data) {
    for ($i = $Data.Length - 22; $i -ge 0 -and $i -ge $Data.Length - 65557; $i--) {
        if ($Data[$i] -eq 80 -and $Data[$i + 1] -eq 75 -and $Data[$i + 2] -eq 5 -and $Data[$i + 3] -eq 6 -and
            $i + 22 + [BitConverter]::ToUInt16($Data, $i + 20) -eq $Data.Length) { return $i }
    }
    return -1
}

function Test-Term([string]$Content, [string]$Name) {
    foreach ($term in $terms) {
        if ($Content.IndexOf($term.Value, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
            Add-Finding $Name "private term, line $($term.Line) of the private list"
        }
    }
}

function Test-Name([string]$Name) {
    $normalized = $Name.Replace('\', '/')
    $leaf = $normalized.Substring($normalized.LastIndexOfAny([char[]]'/!') + 1)
    if ($normalized -match '(?i)(^|[/!])\.(git|private|claude)/' -or
        $leaf -match '(?i)^(memory(\..*)?\.md|LOCAL_MEMORY\.md|RULES\.md|CLAUDE\.md|forbidden-terms\.txt|DevicesIntune\.csv)$' -or
        $leaf -match '(?i)\.local\.(json|psd1|ya?ml|config|txt)(\.txt)?$' -or $leaf -match '(?i)\.log$') {
        Add-Finding $Name 'local-only file'
    }
    if ($leaf -match '(?i)\.(png|jpe?g|gif|bmp|webp|tiff?|pdf|exe|dll)$') { $review.Add("$($state.Asset)  $Name") }
}

function Write-Content([byte[]]$Data, [string]$Name) {
    # NUL bytes are removed so UTF-16 text is read like the hook does.
    $content = $latin1.GetString($Data).Replace([string][char]0, '')
    Test-Term $content $Name
    if ($content -match '[\x80-\xff]') {
        $decoded = $utf8.GetString($Data)
        foreach ($term in $terms) {
            if ($term.Value -match '[^\x00-\x7f]' -and $decoded.IndexOf($term.Value, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
                Add-Finding $Name "private term, line $($term.Line) of the private list"
            }
        }
    }
    if ($Name -match '(?i)(^|[/\\!])Computers\.txt$' -and $content -match '(?m)^(\xef\xbb\xbf|\xff\xfe)?[ \t]*[^#\s\xef\xff]') {
        Add-Finding $Name 'device list with content'
    }
    $safeName = $Name -replace '[\r\n\t]', '?'
    $header = "commit`t$($state.Asset)`ndiff --git a/x b/$safeName`nnew file mode 100644`n@@ -0,0 +1 @@`n+"
    $bytes = $utf8.GetBytes($header)
    $script:scanStream.Write($bytes, 0, $bytes.Length)
    # A lone CR also ends a line, so a marker never covers more than its own line.
    $content = $content.Replace("`r`n", "`n").Replace("`r", "`n")
    $bytes = $latin1.GetBytes($content.Replace("`n", "`n+") + "`n")
    $script:scanStream.Write($bytes, 0, $bytes.Length)
}

function Expand-IntuneWin([byte[]]$Data, [string]$Detection) {
    $key = [regex]::Match($Detection, '<EncryptionKey>([^<]+)<').Groups[1].Value
    $vector = [regex]::Match($Detection, '<InitializationVector>([^<]+)<').Groups[1].Value
    if (-not $key -or -not $vector) { throw 'encryption information is missing' }
    $aes = [Security.Cryptography.Aes]::Create()
    try {
        $aes.Key = [Convert]::FromBase64String($key)
        $aes.IV = [Convert]::FromBase64String($vector)
        $decryptor = $aes.CreateDecryptor()
        # 32 bytes HMAC and 16 bytes IV come before the encrypted ZIP.
        try { return , $decryptor.TransformFinalBlock($Data, 48, $Data.Length - 48) } finally { $decryptor.Dispose() }
    } finally { $aes.Dispose() }
}

function Read-Zip([byte[]]$Data, [int]$End, [string]$Name, [int]$Depth) {
    # The central directory holds the names, comments and encryption flags of all entries.
    $size = [BitConverter]::ToUInt32($Data, $End + 12)
    $start = $End - $size
    $count = [BitConverter]::ToUInt16($Data, $End + 10)
    if ($start -lt 0 -or $count -eq 65535 -or $size -eq [uint32]::MaxValue) { throw 'unsupported ZIP structure' }
    if ([BitConverter]::ToUInt32($Data, $End + 16) -ne $start) { throw 'data before or inside the ZIP structure' }
    $position = $start
    $ranges = [Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $count; $i++) {
        if ($position + 46 -gt $End -or [BitConverter]::ToUInt32($Data, $position) -ne 0x02014b50) { throw 'invalid ZIP directory' }
        if ([BitConverter]::ToUInt16($Data, $position + 8) -band 1) { throw 'encrypted ZIP entry' }
        $local = [long][BitConverter]::ToUInt32($Data, $position + 42)
        if ($local + 30 -gt $start -or [BitConverter]::ToUInt32($Data, $local) -ne 0x04034b50) { throw 'invalid ZIP entry' }
        $dataEnd = $local + 30 + [BitConverter]::ToUInt16($Data, $local + 26) + [BitConverter]::ToUInt16($Data, $local + 28) + [BitConverter]::ToUInt32($Data, $position + 20)
        $ranges.Add([pscustomobject]@{ Start = $local; End = $dataEnd })
        $position += 46 + [BitConverter]::ToUInt16($Data, $position + 28) + [BitConverter]::ToUInt16($Data, $position + 30) + [BitConverter]::ToUInt16($Data, $position + 32)
    }
    # Bytes that no entry refers to would escape the inspection. A data descriptor takes at most 24 bytes.
    $expected = [long]0
    $slack = 0
    foreach ($range in @($ranges | Sort-Object Start) + [pscustomobject]@{ Start = [long]$start; End = [long]$start }) {
        $gap = $range.Start - $expected
        if ($gap -lt 0 -or $gap -gt $slack) { throw 'ZIP content that no entry refers to' }
        $expected = $range.End
        $slack = 24
    }
    $directory = New-Object byte[] ($Data.Length - $start)
    [Array]::Copy($Data, $start, $directory, 0, $directory.Length)
    Write-Content $directory "$Name!(archive directory)"

    $zip = [IO.Compression.ZipArchive]::new([IO.MemoryStream]::new($Data, $false), [IO.Compression.ZipArchiveMode]::Read)
    try {
        if ($zip.Entries.Count -ne $count) { throw 'inconsistent ZIP directory' }
        $detection = $null
        $detectionEntry = @($zip.Entries | Where-Object { $_.FullName -match '(?i)^IntuneWinPackage[/\\]Metadata[/\\]Detection\.xml$' })[0]
        if ($detectionEntry) {
            $stream = $detectionEntry.Open()
            try { $detection = $utf8.GetString((Read-Capped $stream)) } finally { $stream.Dispose() }
        }
        foreach ($entry in $zip.Entries) {
            $entryName = "$Name!$($entry.FullName)"
            $state.Entries++
            if ($state.Entries -gt $maxEntries) { throw 'inspection entry limit exceeded' }
            Test-Name $entryName
            $stream = $entry.Open()
            try { $bytes = Read-Capped $stream } finally { $stream.Dispose() }
            if ($detection -and $entry.FullName -match '(?i)^IntuneWinPackage[/\\]Contents[/\\][^/\\]+$') {
                $bytes = Expand-IntuneWin $bytes $detection
                $state.Bytes += $bytes.Length
                if ((Find-ZipEnd $bytes) -lt 0) { throw 'the Intune package was not decrypted' }
            } elseif ($entry.FullName -match '(?i)\.intunewin$' -and (Find-ZipEnd $bytes) -lt 0) {
                throw 'encrypted Intune package without its detection file'
            }
            Read-Item $bytes $entryName ($Depth + 1)
        }
    } finally { $zip.Dispose() }
}

function Read-Item([byte[]]$Data, [string]$Name, [int]$Depth) {
    if ($Depth -gt $maxDepth) { throw 'archive nesting limit exceeded' }
    $head = [BitConverter]::ToString($Data, 0, [Math]::Min(8, $Data.Length))
    if ($head -match '^(37-7A-BC-AF|52-61-72-21-1A|4D-53-43-46|D0-CF-11-E0|FD-37-7A-58|42-5A-68-3[1-9]|28-B5-2F-FD)') {
        throw "format that cannot be opened: $Name"
    }
    if ($Name -match '(?i)\.(tar|tgz)$' -or ($Data.Length -ge 262 -and [Text.Encoding]::ASCII.GetString($Data, 257, 5) -eq 'ustar')) {
        throw "TAR format is not supported, use ZIP: $Name"
    }
    if ($head -match '^1F-8B-08') {
        $gzip = [IO.Compression.GZipStream]::new([IO.MemoryStream]::new($Data, $false), [IO.Compression.CompressionMode]::Decompress)
        try { $inner = Read-Capped $gzip } finally { $gzip.Dispose() }
        Write-Content $Data $Name
        Read-Item $inner "$Name!(gzip)" ($Depth + 1)
        return
    }
    $end = Find-ZipEnd $Data
    $isZip = $head -match '^50-4B-(03-04|05-06|07-08)'
    if ($end -lt 0 -and ($isZip -or $Name -match '(?i)\.(zip|nupkg|intunewin|xlsx|xlsm|docx|pptx|msix|appx)$')) { throw "damaged archive: $Name" }
    if (-not $isZip) { Write-Content $Data $Name }
    if ($end -ge 0) { Read-Zip $Data $end $Name $Depth }
}

$work = Join-Path ([IO.Path]::GetTempPath()) ('WCH-ReleaseContent-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($work)
$previousLocale = $env:LC_ALL
try {
    $scanFile = Join-Path $work 'content.txt'
    $ruleFile = Join-Path $work 'rules.awk'
    # The rules judge one line at a time, so an identical line already found clean is not judged again.
    # The marker is ignored on very long lines: one-line XML or JSON would otherwise be skipped as a whole.
    $program = 'body && ($0 in clean) { line++; next }' + "`n" +
        'body && length($0) >= 1000 { gsub(/[sS][eE][cC][rR][eE][tT]-[sS][cC][aA][nN]:[aA][lL][lL][oO][wW]/, "") }' + "`n" +
        $rules[0].Groups[1].Value + "`n" +
        'body && !found && length($0) < 1000 { clean[$0] = 1 }' + "`n"
    [IO.File]::WriteAllText($ruleFile, $program, $utf8)
    $script:scanStream = [IO.File]::Create($scanFile)
    try {
        foreach ($inputPath in $Path) {
            $file = Get-Item -LiteralPath $inputPath -Force
            if ($file.PSIsContainer) { throw "Release content check: a file is required: $inputPath" }
            $state.Asset = $file.Name
            try {
                Test-Name $file.Name
                Test-Term $file.Name $file.Name
                if ($file.Length -gt $maxBytes) { throw 'inspection size limit exceeded' }
                $state.Entries++
                Read-Item ([IO.File]::ReadAllBytes($file.FullName)) $file.Name 0
            } catch {
                # Not inspected means not publishable.
                Add-Finding $file.Name "cannot be inspected: $($_.Exception.Message)"
            }
        }
        $state.Asset = 'release'
        foreach ($value in $Text) { if ($value) { Write-Content $utf8.GetBytes($value) '(title or tag)' } }
    } finally { $script:scanStream.Dispose() }

    $env:LC_ALL = 'C'
    $hits = @(& $awk -F '\t' -f $ruleFile.Replace('\', '/') $scanFile.Replace('\', '/'))
    $awkExit = $LASTEXITCODE
    if ($awkExit -gt 1 -or $awkExit -lt 0 -or ($awkExit -eq 1) -ne ($hits.Count -gt 0)) { throw 'Release content check: the secret scan failed.' }
    foreach ($hit in $hits) { $findings.Add($hit.Trim()) }
} finally {
    $env:LC_ALL = $previousLocale
    Remove-Item -LiteralPath $work -Recurse -Force
}

$unique = @($findings | Sort-Object -Unique)
if ($unique.Count) {
    $shown = @($unique | Select-Object -First 30)
    if ($unique.Count -gt 30) { $shown += "... and $($unique.Count - 30) more" }
    throw ("Release content refused, $($unique.Count) finding(s), secret values are not shown:`n  " + ($shown -join "`n  ") +
        "`nRevoke or rotate a real secret first. Reviewed false positive: add secret-scan:allow on that line and rebuild the file.")
}
[pscustomobject]@{
    Clean = $true
    Files = $Path.Count
    ItemsInspected = $state.Entries
    # Text inside images, PDF files and programs cannot be read reliably.
    ReviewManually = @($review | Sort-Object -Unique)
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCNnsIBmd/7CrN0
# ydTh6vC6mtq5PrN0PzBZisTKFs0sy6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINd2UXqcxjoAUJbeGi3nErvbNZiL9gGpjnY4RqRY7buQMA0GCSqG
# SIb3DQEBAQUABIIBgBJfk9lJObbthkZpq2cZCZ2xEn1+8slwrK5PdkqH4G5OTHAn
# +SRY9LsNw7HHGhaiGmbZlT/oOejdgijo8zUMTfGiUtYAismruj966CloYQA/iCqa
# fBzpE8j6n/KjHKjBIdPfeIcnaXZzoWyYhbnfT7zdfHOU6/7RPbq7lh6XjjjL7kX6
# OYckI0eyU5iDN6ofXkGMUxf7+FgcZTfHwL9cqR128FqRixAnqINlJmqWAEZdmpZI
# 4eFsvlxogZokKCIzGIt7y5vTKAIcVLOxb/Q2W8WacpBZfTaWOYy8Je60zAjU8WzX
# 3ltndfV03elF8dZGcBqhIvaTvquGTUKEJxhU63HQ6YiAOq6VJY+FslTxIZ7ZNsxm
# EoSWc8WVsrWOP++QszW2upQKQk45B/YawjPHAo6tOpVLAkrmJfKlqovEw/g7560q
# xa0PjvuBc1Ae6IYlMeyXnrXQtiUKsuezg7kjLnCgSi+iokkhncogpPq8XvUWqwqk
# BXfcBS8YfMjlCzirKaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwOTAw
# MDBaMC8GCSqGSIb3DQEJBDEiBCBCgGWzV5Toc4jn6L5dwqMCfssjwZRnzcqsc9VP
# 9geE7DANBgkqhkiG9w0BAQEFAASCAgCtWXb1rl+Grimz24xWU1jaXC4Oz09WNYcF
# H65PpkXry7PczVcfoBjBPEwaBO74rAcKGPJfR/CXLn7wdAss5pRrW5/+Le7ERPZE
# 2mEnYigyiayLjCGhxnxbJ75w5k3EMm5dKn0q6D9O1V4u0r2+zhCMSkEMLS7if5JP
# SF8+wtuNLOf6NCNlFptsAghLjsm+SPfymKqaNhn1vY3EIVqObIjHd9dUaGOiqc4f
# NrCfhR21XTKx5vfFWi6VGTQJO88Lyg4E5bp3mpEiDMpW2Pl9Ev10O3A1axmjyOSv
# SAGUhQwKhG1WCqpp+2uDQyJm0Cn/F8l/fuKBWyh9x161AFiLVrh8Gv0L+N83YDF2
# Hyt6HLxHqgQFe98ArH+8loUVbK54eFpcO/HYinWYEhBL6MBWyWYD0U+TLJmJvPr4
# YLnNucHyCGsSzyY+68CEOD4xABhLlCzFlq/UHyIGXQXqSjvH8M8jKRtbcj4iarMi
# PGGUisixquVY2Z/jBL91+3LEr0aFF8ob5eRK+iNDFbfHNpx3Xahv5kTHnaPwSJUW
# xh3hkgOnAPEyfGtVu1xaMEKzPO8K7GQRPBoCdAu4AEv+1qcJeMHzjDYVnIDJw9IG
# 4EZ6jWWOtPjKdHq/p1ecjIFYmHrL+rMc9hqWtzoKudmk3W084jS7tq4yb5OTh2A5
# MnIxm1U4Zw==
# SIG # End signature block
