#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the way the files of a backup are read: one thread or several, folder, archive
    in memory or archive extracted to a temporary folder. The result must always be the same, no
    plaintext file is written for an archive opened in memory, and nothing is read from an archive
    that is not authentic.

.VERSION
    1.0.0
#>

BeforeAll {
    # These tests extract archives to disk: in a temporary folder of their own, not the shared one.
    $script:SavedTemp = @($env:TMP, $env:TEMP)
    $env:TMP = $env:TEMP = (New-Item -ItemType Directory -Path (Join-Path $TestDrive 'own-temp')).FullName
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($file in 'SmartM365.IntuneBackupRecovery.Viewer.Data.ps1', 'Tests\SmartM365-IntuneBackupRecovery-TestHelpers.ps1') { . (Join-Path $script:AppRoot $file) }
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
