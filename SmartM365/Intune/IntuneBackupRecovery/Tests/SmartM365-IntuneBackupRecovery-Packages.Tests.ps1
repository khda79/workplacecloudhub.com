#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the package library: .intunewin files, proof that a file is the package published in
    Intune, encrypted library, state of the packages in a backup. The packages are fictitious and made
    here with the format of the Microsoft Win32 Content Prep Tool; no network request.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Protection.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Packages.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Seal.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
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

    It 'does not believe the readable part of a library file: only its content counts' {
        Set-TestPublished -Content $script:Good.Content
        $store = Join-Path $TestDrive "lying-store\$($script:Tenant)"
        [void][IO.Directory]::CreateDirectory($store)
        $protection = New-TestProtection
        # Encrypted with the right password, but it holds another package than the one it names.
        $stream = [IO.File]::OpenRead($script:Other.Path)
        try { Protect-IbrFile -InputStream $stream -Protection $protection -DestinationPath (Join-Path $store ($script:Good.PackageId + '.ibrpkg')) -Metadata @{ packageId = $script:Good.PackageId; sha256 = $script:First.Packages[0].sha256 } -Confirm:$false } finally { $stream.Dispose() }
        (Test-IbrPackageLibrary -Entry $script:First.Packages -StoreRoot (Split-Path $store -Parent) -TenantId $script:Tenant -Protection $protection).Valid | Should -BeFalse
        (Invoke-TestBackup -Name 'lying').Packages[0].status | Should -Be 'Missing'
        $again = Invoke-TestBackup -Name 'lying' -Source $script:Source
        $again.Packages[0].status | Should -Be 'Saved'
        $again.Packages[0].packageFile | Should -Be ($script:Good.PackageId + '-2.ibrpkg')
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

    It 'refuses a package whose content is damaged (<_>) and keeps nothing' -ForEach @('Data', 'Digest', 'Key', 'Size', 'NotZip') {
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
            [ordered]@{ '@odata.type' = '#microsoft.graph.managedIOSLobApp'; id = 'a0000012-c8d9-4e0f-b1a2-b3c4d5e6f712'; displayName = 'Contoso Mac'; fileName = 'contoso.ipa'; committedContentVersion = '1' }
            [ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; id = 'a0000013-c8d9-4e0f-b1a2-b3c4d5e6f713'; displayName = 'Contoso draft'; committedContentVersion = $null }
            [ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; id = 'a0000014-c8d9-4e0f-b1a2-b3c4d5e6f714'; displayName = 'Contoso refused'; committedContentVersion = '3' }
        )
        Set-TestPublished -Content $script:V1.Content -ExtraApp $extra
        $backup = Invoke-TestBackup -Name 'types' -Source $script:StateSource
        $state = @{}; foreach ($entry in $backup.Packages) { $state[$entry.displayName] = $entry.status }
        $state['Contoso LOB tool'] | Should -Be 'Saved'
        $state['Contoso Mac'] | Should -Be 'NotSupported'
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBHKaOnoGBu3FOT
# RhVwqq1VAKCquDuPQlfIocbw2hMIAqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINC1Z0aSO/Kxqw+qDIYRHsvqZdeqChVqlJwuBIZ3RnPzMA0GCSqG
# SIb3DQEBAQUABIIBgK/biz8yTBfQIQ+g+g1OT8FQcntCxajmWAFFLkoSiPFqvanC
# 3w3JQW8RfWZhk3IeZsSvKKWK04As4EypQ0TfDzCiGrpAGVIHx00srul4m2hsJZiz
# 78I929/qhLn6gt72KIV0jtG4VT7ku/E+psEsuUWbkcHuFTai6Ae1hkaU512LNBZG
# 3ol7PC4XGGmCeqQm50NugnD6wUVzdqGtuUXM4nZaoIuFi5QnmWk8VRQJeMMPrNJQ
# oepVlxXknUF9j0x0hpS5IQ9IWbG01TuyR0WAK6/IHPg/zdfFRYBu+9UGWwC00A+7
# v0fuETk3aEubf3LA1hqAS688DxfCkcfZI6YU8ctlw1P+zEm1hy1o2qO3VHWW66bL
# zyZ6dIY7o4HNKwCKvBDPc1dGo9I3KdRixXQ/hgWku9thhdc+nlo7l3fcOKu0SPaa
# 9+wOLAIj0FMYe5FxQR6y/nWZVuWMJuxcrYPi9Gs0jvum6iOHuWSZ0G5yTLXzB8Cp
# YCV0HxdrGx0fSt3EvqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzBaMC8GCSqGSIb3DQEJBDEiBCDpAq2/PpcklEdiuIWUyp96iGIoCGYIGcrBgnJy
# 58kN8zANBgkqhkiG9w0BAQEFAASCAgBnnllZWT83dfKnh1+PA5cxUQXjST7J7hyz
# 9Q9LqbQGakdrRMasSkLlu3WqbGlmScvyIsvoCU8w3PNBySC1bWFmEIGfydlG41ON
# MtQsI7CSZXCA49sNoKuVWkuKM0rd5Kw+y+epWr0Lsd/enInt1Z1WVfIVTyoak4kD
# /LbFjn2C6iqLL7op9eF+K8VvZtDsHEvGuJOg1VueRPqaiLnZncYFRGMGc5ZLENqm
# clW0pGyF4YCiNTljn1YtsHNLP1g7/CEVcnCpqe/E8m5pfyM0sb7oIOG9oNQM0mFX
# UxAR5zl0GjUZkYb6jF1qoYOlAmaKX6QIcAFgFdynfGY6PIk3a2j+Mgpb41kz5pnB
# f2VrbSaTAM7RqSgEHGeQCSfLiYn3y8IGZP7+Q/Uu+EdiFy/7iDdek763o85lsO+t
# BfqmHMxT/IEGMOzQwcZIvqH9DM5m4a9Z/3M7ixK62qejrWkmer3HtD9qQQlmBJQ5
# qz2ZodjNDguak8tj3krSHIjqP7QvO11BRWNS+B6RWg6PwNupodD/lHSlQmpgocbW
# Ga+DuIbEn4XfFBBid+G1udy9NfrqVNWnaJLKrcbVUHsE4PdEMmzZx22dPyYTHoWC
# yvZd3Okg9tnC7yQVThPNWCPAWGMjFMASCPMNIFHa4Wd4oX6C1Zpj9RvzAGVYGcmB
# ZIqrnyVuJA==
# SIG # End signature block
