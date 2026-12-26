#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the package library: .intunewin files, proof that a file is the package published in
    Intune, encrypted library, state of the packages in a backup. The packages are fictitious and made
    here with the format of the Microsoft Win32 Content Prep Tool; no network request.

.VERSION
    1.0.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('SmartM365.IntuneBackupRecovery.Core.psm1', 'SmartM365.IntuneBackupRecovery.Catalog.psm1', 'SmartM365.IntuneBackupRecovery.Graph.psm1', 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'SmartM365.IntuneBackupRecovery.Protection.psm1', 'SmartM365.IntuneBackupRecovery.Packages.psm1', 'SmartM365.IntuneBackupRecovery.Backup.psm1', 'SmartM365.IntuneBackupRecovery.Mapping.psm1', 'SmartM365.IntuneBackupRecovery.Validate.psm1', 'SmartM365.IntuneBackupRecovery.Seal.psm1', 'SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    $script:LogLines = [Collections.Generic.List[string]]::new()
    Set-IbrLogSink -Sink { param($Line) $script:LogLines.Add([string]$Line) } -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:Tenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:Win32Id = 'a0000002-c8d9-4e0f-b1a2-b3c4d5e6f702'
    $script:AppTypes = @(Select-IbrCatalogType -Catalog $script:Catalog -Key AppWithContent)
    $script:Address = 'https://contosostorage.blob.core.windows.net/content/file.bin?sig=FakeSasSignature-NotReal'  # secret-scan:allow

    function New-TestProtection([string]$Text = 'Correct-Horse-Battery-42') {  # secret-scan:allow
        $secure = [Security.SecureString]::new(); foreach ($character in $Text.ToCharArray()) { $secure.AppendChar($character) }
        New-IbrPasswordProtection -Password $secure -Iterations 100000
    }

    function New-TestIntuneWin {
        # A package as the Content Prep Tool writes it: content = HMAC | IV | AES-256-CBC data.
        param([string]$Path, [int]$Size = 50000, [string]$Change = '', [string]$SetupFile = 'setup.exe')
        $random = [Security.Cryptography.RandomNumberGenerator]
        $plain = $random::GetBytes($Size)
        $aes = [Security.Cryptography.Aes]::Create()
        $macKey = $random::GetBytes(32)
        $cipher = $aes.EncryptCbc($plain, $aes.IV, [Security.Cryptography.PaddingMode]::PKCS7)
        $mac = [Security.Cryptography.HMACSHA256]::HashData($macKey, [byte[]]($aes.IV + $cipher))
        $digest = [Security.Cryptography.SHA256]::HashData($plain)
        $key = $aes.Key
        if ($Change -eq 'Digest') { $digest = $random::GetBytes(32) }
        if ($Change -eq 'Key') { $key = $random::GetBytes(32) }
        if ($Change -eq 'Size') { $Size++ }
        if ($Change -eq 'Data') { $cipher[1000] = $cipher[1000] -bxor 1 }
        $contentMac = if ($Change -eq 'Prefix') { $random::GetBytes(32) } else { $mac }
        $content = [byte[]]($contentMac + $aes.IV + $cipher)
        $base64 = { param($Bytes) [Convert]::ToBase64String($Bytes) }
        $doctype = if ($Change -eq 'Dtd') { '<!DOCTYPE ApplicationInfo [<!ENTITY x "y">]>' } else { '' }
        $xml = $doctype + '<ApplicationInfo xmlns:xsd="http://www.w3.org/2001/XMLSchema" ToolVersion="1.8.6.0"><Name>Contoso tool</Name><UnencryptedContentSize>' + $Size + '</UnencryptedContentSize><FileName>IntunePackage.intunewin</FileName><SetupFile>' + $SetupFile + '</SetupFile><EncryptionInfo><EncryptionKey>' + (& $base64 $key) + '</EncryptionKey><MacKey>' + (& $base64 $macKey) + '</MacKey><InitializationVector>' + (& $base64 $aes.IV) + '</InitializationVector><Mac>' + (& $base64 $mac) + '</Mac><ProfileIdentifier>ProfileVersion1</ProfileIdentifier><FileDigest>' + (& $base64 $digest) + '</FileDigest><FileDigestAlgorithm>SHA256</FileDigestAlgorithm></EncryptionInfo></ApplicationInfo>'
        [void][IO.Directory]::CreateDirectory((Split-Path $Path -Parent))
        $zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($entry in @(@('IntuneWinPackage/Contents/IntunePackage.intunewin', $content), @('IntuneWinPackage/Metadata/Detection.xml', [Text.Encoding]::UTF8.GetBytes($xml)))) {
                $stream = $zip.CreateEntry($entry[0], [IO.Compression.CompressionLevel]::NoCompression).Open()
                try { $stream.Write([byte[]]$entry[1], 0, $entry[1].Length) } finally { $stream.Dispose() }
            }
        }
        finally { $zip.Dispose() }
        return [pscustomobject]@{ Path = $Path; Content = $content; PackageId = [Convert]::ToHexString($mac).ToLowerInvariant(); Key = (& $base64 $key) }
    }

    function Set-TestPublished {
        # The fake tenant publishes this content for the Win32 app; extra apps can be added.
        param([byte[]]$Content, [object[]]$File = $null, [object[]]$ExtraApp = @(), [string]$Address = $script:Address)
        $files = if ($null -ne $File) { $File } else { @([ordered]@{ id = 'cf000001-0000-4000-8000-000000000001'; name = 'IntunePackage.intunewin'; isCommitted = $true; isDependency = $false; sizeEncrypted = $Content.Length; azureStorageUri = $null }) }
        $route = "/deviceAppManagement/mobileApps/$($script:Win32Id)/microsoft.graph.win32LobApp/contentVersions/1/files"
        Initialize-IbrFakeGraph -Mutate {
            param($t)
            $t.routes["GET beta $route"] = @{ value = @($files) }
            foreach ($one in $files) { $full = [ordered]@{}; foreach ($name in $one.Keys) { $full[$name] = $one[$name] }; $full['azureStorageUri'] = $Address; $t.routes["GET beta $route/$($one.id)"] = $full }
            $list = $t.routes['GET beta /deviceAppManagement/mobileApps']
            $list.value = @($list.value) + @($ExtraApp)
            foreach ($app in $ExtraApp) { $t.routes["GET beta /deviceAppManagement/mobileApps/$($app.id)/relationships"] = @{ value = @() } }
        }
        $script:Published = $Content
        $script:ContentReads = [Collections.Generic.List[string]]::new()
        Set-IbrContentTransport -Transport { param($Uri, $Count) $script:ContentReads.Add($Uri); , [byte[]]$script:Published[0..($Count - 1)] } -Confirm:$false
    }

    function Invoke-TestBackup {
        param([string]$Name, [string]$Source = '', $Protection = (New-TestProtection), [string]$Store = (Join-Path $TestDrive "$Name-store"))
        Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AppTypes -BackupRoot (Join-Path $TestDrive "$Name-backups") -TenantId $script:Tenant -Protection $Protection -PackageStore $Store -PackageSource $Source
    }
}

AfterAll { Clear-IbrFakeGraph; Set-IbrContentTransport -Transport $null -Confirm:$false }

Describe 'Reading .intunewin files' {
    It 'gives the identity of a package and never its key' {
        $package = New-TestIntuneWin -Path (Join-Path $TestDrive 'read\tool.intunewin')
        $info = Read-IbrIntuneWinInfo -Path $package.Path
        $info.PackageId | Should -Be $package.PackageId
        $info.SetupFile | Should -Be 'setup.exe'
        $info.Size | Should -Be 50000
        $info.SizeEncrypted | Should -Be $package.Content.Length
        ($info | ConvertTo-Json) | Should -Not -BeLike ('*' + $package.Key + '*')
    }

    It 'refuses a file that is not a usable package (<Case>) and goes on with the others' -ForEach @(
        @{ Case = 'not a zip'; Text = '*not a zip file*' }
        @{ Case = 'Dtd'; Text = '*Detection.xml of the package cannot be read*' }
        @{ Case = 'Prefix'; Text = '*does not match its Detection.xml*' }
        @{ Case = 'no Detection.xml'; Text = '*no Detection.xml*' }
    ) {
        $folder = Join-Path $TestDrive ('bad-' + ($Case -replace '\W', ''))
        $bad = Join-Path $folder 'bad.intunewin'
        switch ($Case) {
            'not a zip' { [void][IO.Directory]::CreateDirectory($folder); [IO.File]::WriteAllText($bad, 'plain text') }
            'no Detection.xml' { [void][IO.Directory]::CreateDirectory($folder); $zip = [IO.Compression.ZipFile]::Open($bad, 'Create'); [void]$zip.CreateEntry('other.txt'); $zip.Dispose() }
            default { [void](New-TestIntuneWin -Path $bad -Change $Case) }
        }
        { Read-IbrIntuneWinInfo -Path $bad } | Should -Throw $Text
        $good = New-TestIntuneWin -Path (Join-Path $folder 'sub\good.intunewin')
        $index = Get-IbrPackageSourceIndex -Folder $folder
        $index.Count | Should -Be 1
        $index.Packages.ContainsKey($good.PackageId) | Should -BeTrue
        $index.Problems.Count | Should -Be 1
        # The file is released: it can be removed.
        { Remove-Item -LiteralPath $bad -ErrorAction Stop } | Should -Not -Throw
    }

    It 'reports a package folder that cannot be reached' {
        (Get-IbrPackageSourceIndex -Folder (Join-Path $TestDrive 'nowhere')).Problems | Should -BeLike '*cannot be reached*'
    }
}

Describe 'Address of the published content' {
    It 'refuses <Uri> and sends nothing' -ForEach @(
        @{ Uri = 'http://contoso.blob.core.windows.net/a' }
        @{ Uri = 'https://contoso.example.com/a' }
        @{ Uri = 'https://blob.core.windows.net.example.com/a' }
        @{ Uri = 'https://contoso.blob.core.windows.net:8443/a' }
        @{ Uri = 'https://user@contoso.blob.core.windows.net/a' }
        @{ Uri = 'file:///c:/windows/win.ini' }
    ) {
        $package = New-TestIntuneWin -Path (Join-Path $TestDrive 'address\tool.intunewin') -ErrorAction Stop
        Set-TestPublished -Content $package.Content -Address $Uri
        $entry = (Invoke-TestBackup -Name ('address' + [guid]::NewGuid().ToString('N').Substring(0, 6))).Packages[0]
        $entry.status | Should -Be 'NotChecked'
        $entry.message | Should -BeLike '*not a known Azure storage address*'
        $script:ContentReads.Count | Should -Be 0
        Remove-Item -LiteralPath $package.Path
    }

    It 'accepts the storage of the public and national clouds' -ForEach @('https://mmcswda02.blob.core.windows.net/a/b', 'https://x.z12.blob.storage.azure.net/a', 'https://x.blob.core.usgovcloudapi.net/a', 'https://x.blob.core.chinacloudapi.cn/a') {
        Set-TestPublished -Content ([byte[]](1..64)) -Address $_
        InModuleScope SmartM365.IntuneBackupRecovery.Packages -Parameters @{ Address = $_ } { param($Address) Read-IbrContentPrefix -Uri $Address } | Should -HaveCount 1
    }
}

Describe 'Package library' {
    BeforeAll {
        $script:Source = Join-Path $TestDrive 'source'
        $script:Good = New-TestIntuneWin -Path (Join-Path $script:Source 'renamed by the user.intunewin') -Size 2500000
        $script:Other = New-TestIntuneWin -Path (Join-Path $script:Source 'ContosoTool.intunewin')
        Set-TestPublished -Content $script:Good.Content
        $script:First = Invoke-TestBackup -Name 'main' -Source $script:Source
        $script:MainStore = Join-Path $TestDrive 'main-store'
        $script:Stored = @(Get-ChildItem -LiteralPath $script:MainStore -Recurse -File)
        $script:FirstRequests = @($script:IbrFakeRequests)
    }

    It 'saves the published package, found by its content and not by its name' {
        $entry = $script:First.Packages[0]
        $entry.status | Should -Be 'Saved'
        $entry.packageId | Should -Be $script:Good.PackageId
        $entry.contentVersion | Should -Be '1'
        $script:Stored.Count | Should -Be 1 -Because 'the other file of the folder is not published'
        $script:Stored[0].Name | Should -Be ($script:Good.PackageId + '.ibrpkg')
        $script:Stored[0].Directory.Name | Should -Be $script:Tenant
    }

    It 'keeps the exact file, encrypted, without its key or the address in clear text' {
        InModuleScope SmartM365.IntuneBackupRecovery.Protection -Parameters @{ Path = $script:Stored[0].FullName; Protection = (New-TestProtection); Out = (Join-Path $TestDrive 'out.bin') } { param($Path, $Protection, $Out) [void](Invoke-IbrArchiveDecryption -Path $Path -Protection $Protection -OutputPath $Out) }
        (Get-FileHash (Join-Path $TestDrive 'out.bin')).Hash | Should -Be (Get-FileHash $script:Good.Path).Hash
        $script:First.Packages[0].sha256 | Should -Be (Get-FileHash $script:Good.Path).Hash
        $text = [Text.Encoding]::Latin1.GetString([IO.File]::ReadAllBytes($script:Stored[0].FullName))
        foreach ($secret in @($script:Good.Key, 'EncryptionKey', 'FakeSasSignature', 'Correct-Horse')) { $text.Contains($secret) | Should -BeFalse }  # secret-scan:allow
        ($script:LogLines -join "`n") | Should -Not -BeLike '*FakeSasSignature*'  # secret-scan:allow
        ($script:First.Packages | ConvertTo-Json) | Should -Not -BeLike '*blob.core*'
    }

    It 'only reads the tenant' {
        @($script:FirstRequests | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
    }

    It 'keeps a package once and does not need the package folder any more' {
        Set-TestPublished -Content $script:Good.Content
        $before = $script:Stored[0].LastWriteTimeUtc
        $again = Invoke-TestBackup -Name 'main'
        $again.Packages[0].status | Should -Be 'Saved'
        $again.Packages[0].message | Should -Be 'Already in the library.'
        $again.Packages[0].sha256 | Should -Be $script:First.Packages[0].sha256
        $files = @(Get-ChildItem -LiteralPath $script:MainStore -Recurse -File)
        $files.Count | Should -Be 1
        $files[0].LastWriteTimeUtc | Should -Be $before
    }

    It 'saves the package again for another password, so that no backup depends on an older one' {
        Set-TestPublished -Content $script:Good.Content
        $store = Join-Path $TestDrive 'password-store'
        [void](Invoke-TestBackup -Name 'password' -Source $script:Source)
        $second = Invoke-TestBackup -Name 'password' -Source $script:Source -Protection (New-TestProtection 'Another-Password-2027')  # secret-scan:allow
        $second.Packages[0].packageFile | Should -Be ($script:Good.PackageId + '-2.ibrpkg')
        (Test-IbrPackageLibrary -Entry $second.Packages -StoreRoot $store -TenantId $script:Tenant -Protection (New-TestProtection 'Another-Password-2027')).Valid | Should -BeTrue  # secret-scan:allow
        $third = Invoke-TestBackup -Name 'password' -Protection (New-TestProtection 'Third-Password-2028')  # secret-scan:allow
        $third.Packages[0].status | Should -Not -Be 'Saved' -Because 'the library has the package, but this password does not open it'
    }

    It 'writes the package again when the file of the library is truncated' {
        Set-TestPublished -Content $script:Good.Content
        [void](Invoke-TestBackup -Name 'truncated' -Source $script:Source)
        $file = @(Get-ChildItem -LiteralPath (Join-Path $TestDrive 'truncated-store') -Recurse -File)[0]
        $stream = [IO.File]::OpenWrite($file.FullName); $stream.SetLength($file.Length - 100); $stream.Dispose()
        $again = Invoke-TestBackup -Name 'truncated' -Source $script:Source
        $again.Packages[0].packageFile | Should -Be ($script:Good.PackageId + '-2.ibrpkg')
        (Test-Path $file.FullName) | Should -BeTrue -Because 'nothing is ever removed from the library'
    }

    It 'finds a missing or changed package when the library is checked' {
        $protection = New-TestProtection
        $entries = $script:First.Packages
        (Test-IbrPackageLibrary -Entry $entries -StoreRoot $script:MainStore -TenantId $script:Tenant -Protection $protection).Valid | Should -BeTrue
        (Test-IbrPackageLibrary -Entry $entries -StoreRoot (Join-Path $TestDrive 'empty') -TenantId $script:Tenant -Protection $protection).Error | Should -BeLike '*not in the library*'
        $copy = Join-Path $TestDrive "changed-store\$($script:Tenant)"
        [void][IO.Directory]::CreateDirectory($copy)
        $bytes = [IO.File]::ReadAllBytes($script:Stored[0].FullName); $bytes[$bytes.Length - 5000] = $bytes[$bytes.Length - 5000] -bxor 1
        [IO.File]::WriteAllBytes((Join-Path $copy $script:Stored[0].Name), $bytes)
        $changed = Test-IbrPackageLibrary -Entry $entries -StoreRoot (Split-Path $copy -Parent) -TenantId $script:Tenant -Protection $protection
        $changed.Valid | Should -BeFalse
        $changed.Error | Should -BeLike '*fails authentication*'
        $other = ConvertFrom-Json (ConvertTo-Json $entries[0]); $other.sha256 = 'A' * 64
        (Test-IbrPackageLibrary -Entry @($other) -StoreRoot $script:MainStore -TenantId $script:Tenant -Protection $protection).Error | Should -BeLike '*SHA-256*'
    }

    It 'refuses a package whose content is damaged (<_>) and keeps nothing' -ForEach @('Data', 'Digest', 'Key', 'Size') {
        $folder = Join-Path $TestDrive "damaged-$_"
        $package = New-TestIntuneWin -Path (Join-Path $folder 'tool.intunewin') -Change $_
        Set-TestPublished -Content $package.Content
        $backup = Invoke-TestBackup -Name "damaged$_" -Source $folder
        $backup.Packages[0].status | Should -Be 'Damaged'
        $backup.Status | Should -Be 'CompletedWithWarnings'
        @(Get-ChildItem -LiteralPath (Join-Path $TestDrive "damaged$($_)-store") -Recurse -File -ErrorAction SilentlyContinue).Count | Should -Be 0
    }

    It 'finishes the backup when the library cannot be written' {
        Set-TestPublished -Content $script:Good.Content
        $store = Join-Path $TestDrive 'nowrite-store'
        [void][IO.Directory]::CreateDirectory($store)
        [IO.File]::WriteAllText((Join-Path $store $script:Tenant), 'a file where the folder should be')
        $backup = Invoke-TestBackup -Name 'nowrite' -Source $script:Source
        $backup.Packages[0].status | Should -Be 'NotSaved'
        $backup.Status | Should -Be 'CompletedWithWarnings'
        (Test-IbrBackupPathIntegrity -Path $backup.Path -Protection (New-TestProtection)).Valid | Should -BeTrue
    }

    It 'leaves no partial file when the file written cannot be read back' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Protection Test-IbrEncryptedBackup { [pscustomobject]@{ Valid = $false; Reason = 'Corrupted'; Error = 'Disk problem' } }
        $target = Join-Path $TestDrive 'readback\file.ibrpkg'
        [void][IO.Directory]::CreateDirectory((Split-Path $target -Parent))
        $stream = [IO.MemoryStream]::new([byte[]](1..200))
        { Protect-IbrFile -InputStream $stream -Protection (New-TestProtection) -DestinationPath $target -Confirm:$false } | Should -Throw '*Disk problem*'
        @(Get-ChildItem -LiteralPath (Split-Path $target -Parent)).Count | Should -Be 0
    }

    It 'round trips a file of <_> bytes and finds its length wrong when it is cut' -ForEach @(0, 1, 1048576, 1048577) {
        $bytes = [byte[]]::new($_)
        $target = Join-Path $TestDrive "sizes-$_.ibrpkg"
        Protect-IbrFile -InputStream ([IO.MemoryStream]::new($bytes)) -Protection (New-TestProtection) -DestinationPath $target -Confirm:$false
        (Test-IbrProtectedFile -Path $target -Protection (New-TestProtection) -Quick).Valid | Should -BeTrue
        (Test-IbrProtectedFile -Path $target -Protection (New-TestProtection)).Sha256 | Should -Be ([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)))
        $all = [IO.File]::ReadAllBytes($target); [IO.File]::WriteAllBytes($target, $all[0..($all.Length - 2)])
        (Test-IbrProtectedFile -Path $target -Protection (New-TestProtection) -Quick).Reason | Should -Be 'Corrupted'
    }
}

Describe 'State of the packages in a backup' {
    BeforeAll {
        $script:StateSource = Join-Path $TestDrive 'state-source'
        $script:V1 = New-TestIntuneWin -Path (Join-Path $script:StateSource 'v1.intunewin')
        $script:V2 = New-TestIntuneWin -Path (Join-Path $TestDrive 'v2.intunewin')
    }

    It 'says that a package is missing, then outdated, and which file to look for' {
        Set-TestPublished -Content $script:V2.Content
        $missing = Invoke-TestBackup -Name 'state' -Source $script:StateSource
        $missing.Packages[0].status | Should -Be 'Missing'
        $missing.Packages[0].message | Should -BeLike '*Find the .intunewin file*'
        $missing.Status | Should -Be 'CompletedWithWarnings'
        ($missing.Manifest.warnings -join ' ') | Should -BeLike '*1 app package(s) are not saved (Missing: 1)*'
        Set-TestPublished -Content $script:V1.Content
        (Invoke-TestBackup -Name 'state' -Source $script:StateSource).Packages[0].status | Should -Be 'Saved'
        Set-TestPublished -Content $script:V2.Content
        (Invoke-TestBackup -Name 'state' -Source $script:StateSource).Packages[0].status | Should -Be 'Outdated'
    }

    It 'lists the other app types and an app without content, and goes on after a problem' {
        $extra = @(
            [ordered]@{ '@odata.type' = '#microsoft.graph.windowsMobileMSI'; id = 'a0000012-c8d9-4e0f-b1a2-b3c4d5e6f712'; displayName = 'Contoso MSI'; fileName = 'contoso.msi'; committedContentVersion = '1' }
            [ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; id = 'a0000013-c8d9-4e0f-b1a2-b3c4d5e6f713'; displayName = 'Contoso draft'; committedContentVersion = $null }
            [ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; id = 'a0000014-c8d9-4e0f-b1a2-b3c4d5e6f714'; displayName = 'Contoso refused'; committedContentVersion = '3' }
        )
        Set-TestPublished -Content $script:V1.Content -ExtraApp $extra
        $backup = Invoke-TestBackup -Name 'types' -Source $script:StateSource
        $state = @{}; foreach ($entry in $backup.Packages) { $state[$entry.displayName] = $entry.status }
        $state['Contoso LOB tool'] | Should -Be 'Saved'
        $state['Contoso MSI'] | Should -Be 'NotSupported'
        $state['Contoso draft'] | Should -Be 'NoContent'
        $state['Contoso refused'] | Should -Be 'NotChecked'
    }

    It 'does not guess when Intune gives several published files' {
        $file = { param($Number) [ordered]@{ id = "cf00000$Number-0000-4000-8000-000000000001"; name = 'IntunePackage.intunewin'; isCommitted = $true; isDependency = $false; sizeEncrypted = 100 } }
        Set-TestPublished -Content $script:V1.Content -File @((& $file 1), (& $file 2))
        $entry = (Invoke-TestBackup -Name 'several' -Source $script:StateSource).Packages[0]
        $entry.status | Should -Be 'NotChecked'
        $script:ContentReads.Count | Should -Be 0
    }

    It 'finishes the backup and uses the library when the package folder cannot be reached' {
        Set-TestPublished -Content $script:V1.Content
        [void](Invoke-TestBackup -Name 'offline' -Source $script:StateSource)
        $backup = Invoke-TestBackup -Name 'offline' -Source (Join-Path $TestDrive 'share-down')
        $backup.Packages[0].status | Should -Be 'Saved'
        ($backup.Manifest.warnings -join ' ') | Should -BeLike '*cannot be reached*'
    }

    It 'writes packages.json in the archive; the backup stays valid and opens for a restore' {
        Set-TestPublished -Content $script:V1.Content
        $backup = Invoke-TestBackup -Name 'open' -Source $script:StateSource
        $check = Test-IbrBackupPathIntegrity -Path $backup.Path -Protection (New-TestProtection)
        $check.Valid | Should -BeTrue
        $check.Packages.Count | Should -Be 1
        $check.Packages[0].status | Should -Be 'Saved'
        $opened = Open-IbrBackupSource -Path $backup.Path -Catalog $script:Catalog -Protection (New-TestProtection)
        $opened.Integrity.Valid | Should -BeTrue
        @($opened.Items).Count | Should -Be 1
    }

    It 'changes nothing in a backup made without the packages' {
        Set-TestPublished -Content $script:V1.Content
        $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AppTypes -BackupRoot (Join-Path $TestDrive 'plain') -TenantId $script:Tenant
        Test-Path (Join-Path $backup.Path 'packages.json') | Should -BeFalse
        $script:ContentReads.Count | Should -Be 0
        @($script:IbrFakeRequests | Where-Object { $_ -like '*contentVersions*' }).Count | Should -Be 0
        $null -eq (Test-IbrBackupPathIntegrity -Path $backup.Path).Packages | Should -BeTrue
    }

    It 'refuses to save packages without encryption, before anything is read' {
        Set-TestPublished -Content $script:V1.Content
        { Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AppTypes -BackupRoot (Join-Path $TestDrive 'noenc') -TenantId $script:Tenant -PackageStore (Join-Path $TestDrive 'noenc-store') } | Should -Throw '*needs an encrypted backup*'
        $script:IbrFakeRequests.Count | Should -Be 0
    }
}

Describe 'Command line' {
    BeforeAll {
        $script:Cli = Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.ps1'
        $script:Pwsh = (Get-Process -Id $PID).Path
        $config = [ordered]@{
            Tenants = [ordered]@{ lab = [ordered]@{ TenantId = $script:Tenant; AuthMode = 'Delegated'; Environment = 'Test' } }
            Paths = [ordered]@{ LogDirectory = (Join-Path $TestDrive 'Logs'); BackupRoot = (Join-Path $TestDrive 'CliBackups'); RunRoot = (Join-Path $TestDrive 'Runs'); PackageStore = (Join-Path $TestDrive 'cli-store') }
        }
        $script:ConfigPath = Join-Path $TestDrive 'cli.json'
        Set-Content -LiteralPath $script:ConfigPath -Value (ConvertTo-Json $config -Depth 5) -Encoding utf8NoBOM
        function Invoke-Cli([string[]]$Arguments) {
            $output = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $script:Cli @Arguments -ConfigPath $script:ConfigPath 2>&1
            [pscustomobject]@{ ExitCode = $LASTEXITCODE; Text = (($output | ForEach-Object { [string]$_ }) -join "`n") }
        }
    }

    It 'checks the package options without any connection' {
        $common = @('-Action', 'Backup', '-Tenant', 'lab', '-Type', 'AppWithContent', '-ValidateOnly')
        $good = Invoke-Cli ($common + @('-IncludePackages', '-Encryption', 'Password', '-PackageSource', "$TestDrive"))
        $good.ExitCode | Should -Be 0 -Because $good.Text
        $good.Text | Should -BeLike '*App packages: library=*cli-store*'
        (Invoke-Cli ($common + @('-IncludePackages'))).Text | Should -BeLike '*needs an encrypted backup*'
        (Invoke-Cli ($common + @('-IncludePackages', '-Encryption', 'Password', '-PackageStore', (Join-Path $script:AppRoot 'Packages')))).Text | Should -BeLike '*inside the application folder*'
        (Invoke-Cli ($common + @('-PackageSource', "$TestDrive"))).Text | Should -BeLike '*need -IncludePackages*'
    }

    It 'VerifyPackages gives 0 for a good library and 2 for a missing package' {
        # Certificates and passwords cannot be typed here: a plain folder with a packages.json is enough for the missing case.
        $folder = Join-Path $TestDrive 'verify\20261226-100000'
        [void][IO.Directory]::CreateDirectory($folder)
        $write = {
            param($Items)
            Save-IbrJsonFile -Path (Join-Path $folder 'packages.json') -InputObject ([pscustomobject]@{ packagesSchemaVersion = 1; items = @($Items) }) -Confirm:$false
            $release = New-IbrIntuneServiceRelease -Release ''
            $manifest = [ordered]@{ backupSchemaVersion = 3; tenantId = $script:Tenant; status = 'Complete'; types = @(); files = @([ordered]@{ path = 'packages.json'; sha256 = (Get-IbrFileSha256 -Path (Join-Path $folder 'packages.json')) }) }
            foreach ($property in $release.PSObject.Properties) { $manifest[$property.Name] = $property.Value }
            Save-IbrJsonFile -Path (Join-Path $folder 'manifest.json') -InputObject ([pscustomobject]$manifest) -Confirm:$false
        }
        & $write @()
        $none = Invoke-Cli @('-Action', 'VerifyPackages', '-BackupPath', $folder)
        $none.ExitCode | Should -Be 0 -Because $none.Text
        & $write @([ordered]@{ displayName = 'Contoso LOB tool'; status = 'Saved'; packageId = ('a' * 64); sha256 = ('B' * 64); message = '' })
        $missing = Invoke-Cli @('-Action', 'VerifyPackages', '-BackupPath', $folder)
        $missing.ExitCode | Should -Be 2
        $missing.Text | Should -BeLike '*Package NOT valid: Contoso LOB tool*not in the library*'
    }
}
