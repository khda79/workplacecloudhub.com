#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the way the files of a backup are read: one thread or several, folder, archive
    in memory or archive extracted to a temporary folder. The result must always be the same, no
    plaintext file is written for an archive opened in memory, and nothing is read from an archive
    that is not authentic.

.VERSION
    1.1.0
#>

BeforeAll {
    # These tests extract archives to disk: in a temporary folder of their own, not the shared one.
    $script:SavedTemp = @($env:TMP, $env:TEMP)
    $env:TMP = $env:TEMP = (New-Item -ItemType Directory -Path (Join-Path $TestDrive 'own-temp')).FullName
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($file in 'UI\SmartM365.IntuneBackupRecovery.Viewer.Data.ps1', 'Tests\SmartM365-IntuneBackupRecovery-TestHelpers.ps1') { . (Join-Path $script:AppRoot $file) }
    $script:Catalog = Initialize-IbrViewerEngine -AppRoot $script:AppRoot
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    $script:Core = Get-Module SmartM365.IntuneBackupRecovery.Core
    $script:ProtectionModule = Get-Module SmartM365.IntuneBackupRecovery.Protection
    $script:ParallelFrom = & $script:Core { $script:IbrContentParallelFrom }
    $script:MemoryLimit = & $script:ProtectionModule { $script:IbrArchiveMemoryLimit }

    function New-TestProtection([string]$Text = 'Correct-Horse-Battery-42') { # secret-scan:allow
        $password = [Security.SecureString]::new(); foreach ($character in $Text.ToCharArray()) { $password.AppendChar($character) }
        return (New-IbrPasswordProtection -Password $password -Iterations 100000)
    }
    function Set-TestParallelFrom([int]$Value) { & $script:Core { param($v) $script:IbrContentParallelFrom = $v } $Value }
    function Set-TestMemoryLimit([long]$Value) { & $script:ProtectionModule { param($v) $script:IbrArchiveMemoryLimit = $v } $Value }
    # Everything an opened backup holds, without the place where it was read.
    function Get-TestContent($Source, [string]$Root) {
        $text = ConvertTo-Json -Depth 100 -Compress -InputObject @(
            @($Source.Items | ForEach-Object { [pscustomobject]@{ k = $_.Key; t = $_.TypeKey; i = $_.SourceId; n = $_.DisplayName; f = $_.File; e = $_.Envelope; a = $_.Assignments; s = $_.Secrets; p = @($_.Problems) } }),
            $Source.Manifest, $Source.References, $Source.Integrity.Valid, @($Source.Integrity.Errors), @($Source.Integrity.Warnings), @($Source.Integrity.BadFiles), @($Source.Integrity.ListedFiles | Sort-Object))
        # The full path is a part of the message of an invalid JSON file.
        return $text.Replace((ConvertTo-Json -InputObject ($Root + '\')).Trim('"'), '', [StringComparison]::OrdinalIgnoreCase).Replace('\\', '/')
    }
    function Get-TestLeftover { @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Directory -Filter 'SmartM365-IBR-*').Name | Where-Object { $_ -match '-(Open|Verify)-' } }
    # An authentic archive made from any zip, also one the tool never writes.
    function New-TestZipArchive([string]$Path, [hashtable[]]$Entry) {
        $memory = [IO.MemoryStream]::new()
        $zip = [IO.Compression.ZipArchive]::new($memory, [IO.Compression.ZipArchiveMode]::Create, $true)
        foreach ($one in $Entry) { $writer = [IO.StreamWriter]::new($zip.CreateEntry($one.Name).Open()); $writer.Write([string]$one.Text); $writer.Dispose() }
        $zip.Dispose()
        & $script:ProtectionModule {
            param($Path, $Plain, $Protection)
            $key = New-IbrArchiveKey -Protection $Protection
            $prefix = [byte[]]::new(8)
            $header = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -Depth 9 -Compress -InputObject ([ordered]@{ format = 1; cipher = 'AES-256-GCM'; chunkSize = 1048576; noncePrefix = [Convert]::ToBase64String($prefix); protection = $key.Header; metadata = @{} })))
            $aes = [Security.Cryptography.AesGcm]::new([ArraySegment[byte]]::new($key.Material, 0, 32).ToArray(), 16)
            $cipher = [byte[]]::new($Plain.Length); $tag = [byte[]]::new(16)
            $aes.Encrypt((Get-IbrChunkNonce -Prefix $prefix -Counter 0), $Plain, $cipher, $tag, (Get-IbrChunkData -HeaderHash ([Security.Cryptography.SHA256]::HashData($header)) -Counter 0 -Final $true))
            $aes.Dispose()
            [IO.File]::WriteAllBytes($Path, [byte[]]($script:IbrArchiveMagic + [BitConverter]::GetBytes([uint32]$header.Length) + $header + [BitConverter]::GetBytes([uint32]$Plain.Length) + $cipher + $tag))
        } $Path $memory.ToArray() (New-TestProtection)
    }

    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    Initialize-IbrFakeWritableGraph
    $script:Good = (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog) -BackupRoot (Join-Path $TestDrive 'good') -TenantId '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64').Path

    # The same backup with one case of each kind of damage.
    $script:Bad = Join-Path $TestDrive 'bad'
    Copy-Item -LiteralPath $script:Good -Destination $script:Bad -Recurse
    $manifestPath = Join-Path $script:Bad 'manifest.json'
    $manifest = Read-IbrJsonFile -Path $manifestPath
    $script:Files = @($manifest.files.path | Where-Object { $_ -match '^[A-Za-z]+/[^/]+\.json$' -and $_ -notlike '*.assignments.json' })
    function Set-TestListedFile([string]$Relative, [byte[]]$Bytes) {
        $path = Join-Path $script:Bad $Relative
        [IO.File]::WriteAllBytes($path, $Bytes)
        @($manifest.files | Where-Object path -eq $Relative)[0].sha256 = (Get-IbrFileSha256 -Path $path)
    }
    [IO.File]::AppendAllText((Join-Path $script:Bad $script:Files[0]), ' ')
    Remove-Item -LiteralPath (Join-Path $script:Bad $script:Files[1])
    $utf8 = [Text.UTF8Encoding]::new($false)
    Set-TestListedFile $script:Files[2] $utf8.GetBytes('{ not json')
    Set-TestListedFile $script:Files[3] $utf8.GetBytes('null')
    Set-TestListedFile $script:Files[4] $utf8.GetBytes('[{"ibr":{}},[1]]')
    Set-TestListedFile $script:Files[5] ([byte[]](0xEF, 0xBB, 0xBF) + [IO.File]::ReadAllBytes((Join-Path $script:Bad $script:Files[5])))
    Set-TestListedFile $script:Files[6] ([byte[]]::new(0))
    [IO.File]::WriteAllText((Join-Path $script:Bad 'AppCategory\added.json'), '{}')
    @($manifest.files | Where-Object path -eq $script:Files[7])[0].path = $script:Files[7].Replace('/', '\')
    $manifest.files = @($manifest.files) + @([pscustomobject]@{ path = '..\outside.json'; sha256 = 'AA'; size = 1 }, [pscustomobject]@{ path = ''; sha256 = 'AA'; size = 1 })
    Save-IbrJsonFile -Path $manifestPath -InputObject $manifest -Confirm:$false

    foreach ($name in 'Good', 'Bad') { [void](Protect-IbrBackupFolder -Path (Get-Variable $name -Scope Script -ValueOnly) -Protection (New-TestProtection) -DestinationPath (Join-Path $TestDrive "$name.ibrenc") -Confirm:$false) }
}

AfterAll { $env:TMP, $env:TEMP = $script:SavedTemp; Clear-IbrFakeGraph; Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false }

Describe 'One result for every way to read the <Name> backup' -ForEach @(@{ Name = 'good' }, @{ Name = 'bad' }) {
    AfterEach { Set-TestParallelFrom $script:ParallelFrom; Set-TestMemoryLimit $script:MemoryLimit }

    It 'gives the same objects, problems and findings from a folder or an archive, with one thread or several' {
        $folder = if ($Name -eq 'good') { $script:Good } else { $script:Bad }
        $archive = Join-Path $TestDrive "$Name.ibrenc"
        Set-TestParallelFrom 100000
        $expected = Get-TestContent (Open-IbrBackupSource -Path $folder -Catalog $script:Catalog) $folder
        $expected.Length | Should -BeGreaterThan 10000
        Set-TestParallelFrom 1
        Get-TestContent (Open-IbrBackupSource -Path $folder -Catalog $script:Catalog) $folder | Should -BeExactly $expected
        foreach ($from in 1, 100000) {
            Set-TestParallelFrom $from
            $source = Open-IbrBackupSource -Path $archive -Catalog $script:Catalog -Protection (New-TestProtection)
            $source.Path | Should -Be $archive
            $source.Encrypted | Should -BeTrue
            Get-TestContent $source ($archive -replace '\.ibrenc$', '') | Should -BeExactly $expected
        }
    }

    It 'gives the same integrity check' {
        $folder = if ($Name -eq 'good') { $script:Good } else { $script:Bad }
        $expected = Test-IbrBackupIntegrity -Path $folder
        $expected.Valid | Should -Be ($Name -eq 'good')
        $before = @(Get-TestLeftover)
        foreach ($limit in $script:MemoryLimit, 0) {
            Set-TestMemoryLimit $limit
            $check = Test-IbrBackupPathIntegrity -Path (Join-Path $TestDrive "$Name.ibrenc") -Protection (New-TestProtection)
            foreach ($property in 'Valid', 'Errors', 'Warnings', 'BadFiles', 'ListedFiles', 'Note') { (@($check.$property) -join "`n") | Should -BeExactly (@($expected.$property) -join "`n") }
        }
        @(Get-TestLeftover | Where-Object { $_ -notin $before }).Count | Should -Be 0
    }
}

Describe 'What the damaged backup must show' {
    AfterEach { Set-TestParallelFrom $script:ParallelFrom; Set-TestMemoryLimit $script:MemoryLimit }

    It 'finds each damage, with several threads' {
        Set-TestParallelFrom 1
        $source = Open-IbrBackupSource -Path $script:Bad -Catalog $script:Catalog
        $errors = $source.Integrity.Errors
        $errors | Should -Contain "Hash mismatch: $($script:Files[0])"
        $errors | Should -Contain "Missing file: $($script:Files[1])"
        $errors | Should -Contain 'Listed file is outside the backup folder: ..\outside.json'
        $errors | Should -Contain 'File not listed in the manifest, it is refused: AppCategory/added.json'
        foreach ($file in $script:Files[0, 2, 3, 4, 6]) { @($source.Items | Where-Object File -eq $file)[0].Problems.Count | Should -BeGreaterThan 0 -Because $file }
        @($source.Items | Where-Object File -eq $script:Files[5])[0].Problems.Count | Should -Be 0 -Because 'a byte order mark is accepted'
    }

    It 'blocks only the object whose file cannot be read' {
        foreach ($from in 1, 100000) {
            Set-TestParallelFrom $from
            $lock = [IO.File]::Open((Join-Path $script:Good $script:Files[0]), 'Open', 'Read', 'None')
            try { $source = Open-IbrBackupSource -Path $script:Good -Catalog $script:Catalog } finally { $lock.Dispose() }
            $source.Integrity.Errors | Should -Be @("File cannot be read: $($script:Files[0])")
            @($source.Items | Where-Object { $_.Problems.Count -gt 0 }).File | Should -Be @($script:Files[0])
        }
    }
}

Describe 'An archive opened in memory' {
    AfterEach { Set-TestParallelFrom $script:ParallelFrom; Set-TestMemoryLimit $script:MemoryLimit }

    It 'is never extracted to the disk' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Restore Expand-IbrEncryptedBackup { throw 'extracted' }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Backup Expand-IbrEncryptedBackup { throw 'extracted' }
        $archive = Join-Path $TestDrive 'good.ibrenc'
        (Open-IbrBackupSource -Path $archive -Catalog $script:Catalog -Protection (New-TestProtection)).Items.Count | Should -BeGreaterThan 20
        (Test-IbrBackupPathIntegrity -Path $archive -Protection (New-TestProtection)).Valid | Should -BeTrue
    }

    It 'is extracted, then removed, when it is larger than the limit, with the same result' {
        $archive = Join-Path $TestDrive 'good.ibrenc'
        $before = @(Get-TestLeftover)
        $expected = Get-TestContent (Open-IbrBackupSource -Path $archive -Catalog $script:Catalog -Protection (New-TestProtection)) ''
        Set-TestMemoryLimit 0
        Open-IbrArchiveContent -Path $archive -Protection (New-TestProtection) | Should -BeNullOrEmpty
        Get-TestContent (Open-IbrBackupSource -Path $archive -Catalog $script:Catalog -Protection (New-TestProtection)) '' | Should -BeExactly $expected
        @(Get-TestLeftover | Where-Object { $_ -notin $before }).Count | Should -Be 0
    }

    It 'overwrites its decrypted content when it is closed' {
        $content = Open-IbrArchiveContent -Path (Join-Path $TestDrive 'good.ibrenc') -Protection (New-TestProtection)
        $content.Names | Should -Contain 'manifest.json'
        [Linq.Enumerable]::Any($content.Buffer, [Func[byte, bool]] { param($b) $b -ne 0 }) | Should -BeTrue
        Close-IbrBackupContent -Content $content
        [Convert]::ToHexString($content.Buffer).Trim('0') | Should -BeExactly ''
        $content.Files.Count | Should -Be 0
    }

    It 'is refused before its zip is read when <Case>' -ForEach @(@{ Case = 'the password is wrong' }, @{ Case = 'its last byte changed' }, @{ Case = 'its first chunk changed' }, @{ Case = 'it is truncated' }) {
        $path = Join-Path $TestDrive 'refused.ibrenc'
        $bytes = [IO.File]::ReadAllBytes((Join-Path $TestDrive 'good.ibrenc'))
        $protection = New-TestProtection
        switch ($Case) {
            'the password is wrong' { $protection = New-TestProtection 'Wrong-Password-Here-1' } # secret-scan:allow
            'its last byte changed' { $bytes[-1] = $bytes[-1] -bxor 1 }
            'its first chunk changed' { $offset = 12 + [BitConverter]::ToUInt32($bytes, 8) + 50; $bytes[$offset] = $bytes[$offset] -bxor 1 }
            'it is truncated' { $bytes = $bytes[0..($bytes.Count - 100)] }
        }
        [IO.File]::WriteAllBytes($path, $bytes)
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Protection Close-IbrBackupContent { $script:Closed = $Content }
        { Open-IbrBackupSource -Path $path -Catalog $script:Catalog -Protection $protection } | Should -Throw
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Protection Close-IbrBackupContent -Times 1 -Exactly -ParameterFilter { $null -eq $Content.Archive -and $Content.Files.Count -eq 0 }
    }

    It 'is refused when it holds <Case>' -ForEach @(
        @{ Case = 'a path outside its folder'; Entry = @(@{ Name = 'manifest.json'; Text = '{}' }, @{ Name = '../outside.json'; Text = 'x' }) }
        @{ Case = 'the same file twice'; Entry = @(@{ Name = 'manifest.json'; Text = '{}' }, @{ Name = 'MANIFEST.json'; Text = '{}' }) }
    ) {
        $path = Join-Path $TestDrive 'crafted.ibrenc'
        New-TestZipArchive -Path $path -Entry $Entry
        foreach ($limit in $script:MemoryLimit, 0) {
            Set-TestMemoryLimit $limit
            { Open-IbrBackupSource -Path $path -Catalog $script:Catalog -Protection (New-TestProtection) } | Should -Throw
        }
        Test-Path -LiteralPath (Join-Path $TestDrive 'outside.json') | Should -BeFalse
    }
}

Describe 'Get-IbrPropertyText' {
    It 'gives the first value of Get-IbrPathValue for <Path>' -ForEach @('a', 'a.b', 'a.b.c', 'list[].x', 'list[]', 'none', 'none.b', 'text.Length', 'number.x', '@odata.type', 'a.@odata.type', 'nothing', 'nothing.x', 'list', 'flag', 'empty' | ForEach-Object { @{ Path = $_ } }) {
        foreach ($json in '{"a":{"b":{"c":"deep"},"@odata.type":"#t"},"list":[{"x":null},{"x":2}],"text":"abc","number":5,"@odata.type":"#root","nothing":null,"flag":false,"empty":""}', '{}', 'null', '"text"', '[1,2]') {
            $value = ConvertFrom-Json -InputObject $json -NoEnumerate
            $found = @(Get-IbrPathValue -InputObject $value -Path $Path)
            $expected = if ($found.Count -eq 0 -or $null -eq $found[0].Value) { '' } else { [string]$found[0].Value }
            Get-IbrPropertyText -InputObject $value -Path $Path | Should -BeExactly $expected
        }
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDrkJEll9+0MMZR
# qrO12j1zBtTrR3VX6jj7LOmKrSXJCaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIAvOPbqx7AJDIxPTclbukusldG6tgSGvKaGgjRYV65kyMA0GCSqG
# SIb3DQEBAQUABIIBgE1O+7KaNYy5lCRGu1CJJ6SR+2viFm8AWS9r0Bh2WxnfdpWy
# pwuF5IdH2aMnfmFaAtF8mdmSUBCEOMw+noV1U4UTQezd6liF3pKTJOYE/ijpPNaJ
# HCtPKAJVQFZJzLTIuMw8UUcwnF48mqgcMx7XSHJjJaX+pk7lvHUcYeIi2ZxOvA+J
# vIogHhwUGjQZANYHFcnnLUD4SC2mw5vi1Ntxv3wIRfmqYNmtw3bxz6qHx3DliXwJ
# S/Fk9fPeYhgRUVHhfDGcWWcbboXtpQKgJqnfv4bylNUJcxeOmJ79wk0b1QKuYrol
# u+wWDKmIc3A+NyhQTlv/AjY/DH805aE7a6wmEoxcU04YMvxoCyhy0EL0MmCWELVT
# Uo/4F2Z3zxpueEoIuXwkbdxVCaM1t3RfXWLiINl+PxcJ8/1ldHb5ldJM4PjjUUAf
# rZOTzDEz2VzutUK1xi7+aOBLFYbY855FhnGLEikTVzwvOBJTqustHNi897QA22FC
# /HOPvrjG8Oz3TkPeHKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjUxMTEx
# MDlaMC8GCSqGSIb3DQEJBDEiBCCXFRezo95cckiosySo0JZ5E4qHAptGKHRMx9uq
# yhAjWzANBgkqhkiG9w0BAQEFAASCAgBlXJSvD+ZKZ38DiOuMjt1brWUSu49Xl4hm
# YAEWrTidkUe1m45GyXYkxBTjH5+vaqRecy5i7WwmrNNAsSLw867V4cMZUbVWQgTK
# /8t5EaMvuxVnPU/UeqduJ0EQ0Xokp4lmGu4HE+QFXiZ0WUjFftHyEnKNA6wB85m3
# X6yoFKFD1sE5b9F4S75h8NSG784SSavnLwPQrkbuSYYcCIuz92HRpajEV1c4J329
# 7GfQxR2mSYOHjEgcVIUb2Q/FvF0unV20TXE4Wv6zDj/mxEAq+IaDZnMYDM4EGFeE
# lecVk3fba3P2heo3A35cdTD4+8dqpD2JlS2AApLDsDZZ69KYlp45nt54b0BjEtRH
# dIkW1hObdY1KlytDr5kwkqcZvQn6ATgXGJHnkTLZl/rRgQNfFpR+5njFZK7UQ5K0
# fMBkETUlcC9/A4X7IOSwaKjeFd4xjXyJf/kjRnazhajgyrFfRbbPtFN4WBTG5Grj
# lrmXFVptnFnsat3fVxDXbZXWmye2D8E5V3krLw5XgPACPZi2lwUbEaUpkWOEY1Y1
# AnrAMvC6sBTJvVRHO/YMKT8IwyvMOfEyEaDR23hyZMU0Xm30Msdm5GHJo8MQh+RV
# KmTQCNYNZZAG7tCDmdwq0E/U5S/YfMQIOKIPMlu6XgOZS3xXGttC8bYDkdJjEvwg
# dE+WQy21QA==
# SIG # End signature block
