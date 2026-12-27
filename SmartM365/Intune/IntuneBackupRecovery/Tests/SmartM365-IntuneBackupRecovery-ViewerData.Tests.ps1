#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the base of the backup viewer: menu of the 41 types, read-only opening,
    refused requests, secret values removed. Backups and secrets are invented.

.VERSION
    1.1.0
#>

BeforeDiscovery {
    $appRoot = Split-Path -Path $PSScriptRoot -Parent
    $catalog = Get-Content -LiteralPath (Join-Path $appRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -Raw | ConvertFrom-Json
    $typeCases = @($catalog.types | ForEach-Object { @{ Key = [string]$_.key } })
    $viewerFiles = @('UI\SmartM365.IntuneBackupRecovery.Viewer.Menu.ps1', 'UI\SmartM365.IntuneBackupRecovery.Viewer.Data.ps1', 'UI\SmartM365.IntuneBackupRecovery.Gui.Masking.ps1')
}

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($file in 'UI\SmartM365.IntuneBackupRecovery.Gui.Masking.ps1', 'UI\SmartM365.IntuneBackupRecovery.Viewer.Menu.ps1', 'UI\SmartM365.IntuneBackupRecovery.Viewer.Data.ps1', 'Tests\SmartM365-IntuneBackupRecovery-TestHelpers.ps1') { . (Join-Path $script:AppRoot $file) }
    $script:Catalog = Initialize-IbrViewerEngine -AppRoot $script:AppRoot
    $script:LogLines = [Collections.Generic.List[string]]::new()
    Set-IbrLogSink -Sink { param($Line) $script:LogLines.Add([string]$Line) } -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Tenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:Secret = 'FakeOmaSecret-7Q2x-NotReal'
    $script:PlainKey = 'FakeWifiKey-NotReal-81'

    # Own temporary folder: leftovers are looked for here, never in the one of the computer.
    $script:SavedTemp = $env:TEMP, $env:TMP
    $script:Temp = Join-Path $TestDrive 'temp'
    [void][IO.Directory]::CreateDirectory($script:Temp)
    $env:TEMP = $script:Temp; $env:TMP = $script:Temp

    function New-TestPassword([string]$Text = 'Correct-Horse-Battery-42') { $secure = [Security.SecureString]::new(); foreach ($character in $Text.ToCharArray()) { $secure.AppendChar($character) }; $secure }
    function Get-TestHash([string]$Path) { @(Get-ChildItem -LiteralPath $Path -Recurse -Force -File | Sort-Object FullName | ForEach-Object { '{0}|{1}|{2:o}' -f $_.FullName, (Get-FileHash -LiteralPath $_.FullName).Hash, $_.LastWriteTimeUtc }) -join "`n" }
    function Copy-TestFolder([string]$Name) { $copy = Join-Path $TestDrive $Name; Copy-Item -LiteralPath $script:Folder.Path -Destination $copy -Recurse; $copy }
    function Update-TestManifest([string]$Path, [string]$Relative) {
        $manifestPath = Join-Path $Path 'manifest.json'
        $manifest = Read-IbrJsonFile -Path $manifestPath
        (@($manifest.files | Where-Object { $_.path -eq $Relative })[0]).sha256 = Get-IbrFileSha256 -Path (Join-Path $Path $Relative)
        Save-IbrJsonFile -Path $manifestPath -InputObject $manifest -Confirm:$false
    }

    # One plain and one encrypted backup of the fictional tenant. A Wi-Fi key is returned in clear, as Graph should never do.
    Initialize-IbrFakeWritableGraph
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    $types = @(Select-IbrCatalogType -Catalog $script:Catalog)
    $script:Folder = Invoke-IbrBackup -Catalog $script:Catalog -Types $types -BackupRoot (Join-Path $TestDrive 'plain') -TenantId $script:Tenant -TenantDisplayName 'Contoso (demo)'
    $script:Archive = Invoke-IbrBackup -Catalog $script:Catalog -Types $types -BackupRoot (Join-Path $TestDrive 'secret') -TenantId $script:Tenant -Protection (New-IbrPasswordProtection -Password (New-TestPassword) -Iterations 100000) -IncludeSecrets
    # A certificate made in memory: none is added to the store of the computer.
    $rsa = [Security.Cryptography.RSA]::Create(2048)
    $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=Smart IBR viewer test', $rsa, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $script:Certificate = $request.CreateSelfSigned([DateTimeOffset]::Now.AddDays(-1), [DateTimeOffset]::Now.AddDays(30))
    $script:CertificateArchive = Invoke-IbrBackup -Catalog $script:Catalog -Types $types -BackupRoot (Join-Path $TestDrive 'certificate') -TenantId $script:Tenant -Protection (New-IbrCertificateProtection -Certificate $script:Certificate)
    Disable-IbrViewerNetwork
    $script:HashBefore = Get-TestHash $TestDrive
    $script:Password = New-TestPassword
    $script:Opened = Open-IbrViewerBackup -Path $script:Archive.Path -Catalog $script:Catalog -Password $script:Password
    $script:Plain = Open-IbrViewerBackup -Path $script:Folder.Path -Catalog $script:Catalog
    $script:HashAfter = Get-TestHash $TestDrive
}

AfterAll {
    $env:TEMP = $script:SavedTemp[0]; $env:TMP = $script:SavedTemp[1]
    Clear-IbrFakeGraph
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
}

Describe 'Viewer menu' {
    It 'places <Key> exactly once' -ForEach $typeCases {
        @($script:IbrViewerMenu.Values | ForEach-Object { $_.Values } | ForEach-Object { $_ } | Where-Object { $_ -ceq $Key }).Count | Should -Be 1
        (Get-IbrViewerMenuPlace -TypeKey $Key).Known | Should -BeTrue
    }

    It 'places the 41 types only, in the approved menus' {
        $keys = @($script:IbrViewerMenu.Values | ForEach-Object { $_.Values } | ForEach-Object { $_ })
        $keys.Count | Should -Be 41
        @($keys | Where-Object { $_ -cnotin @($script:Catalog.types.key) }).Count | Should -Be 0
        @($script:IbrViewerMenu.Keys | ForEach-Object { '{0} {1}' -f $_, @($script:IbrViewerMenu[$_].Values | ForEach-Object { $_ }).Count }) -join ', ' | Should -Be 'Devices 25, Apps 8, Endpoint security 2, Tenant administration 6'
    }

    It 'shows a type it does not know under Other' {
        $place = Get-IbrViewerMenuPlace -TypeKey 'FutureType'
        $place.Menu, $place.SubMenu, $place.Known | Should -Be @('Other', 'FutureType', $false)
    }

    It 'counts every object, keeps the empty entries and hides Other when it is not needed' {
        $tree = @(New-IbrViewerMenuTree -Row $script:Opened.Rows)
        @($tree.Name) | Should -Be @('Devices', 'Apps', 'Endpoint security', 'Tenant administration')
        ($tree | Measure-Object -Property Count -Sum).Sum | Should -Be $script:Opened.Rows.Count
        foreach ($menu in $tree) { ($menu.Children | Measure-Object -Property Count -Sum).Sum | Should -Be $menu.Count }
        @(New-IbrViewerMenuTree).Count | Should -Be 4
        @(New-IbrViewerMenuTree -Row @([pscustomobject]@{ Menu = 'Other'; SubMenu = 'FutureType' }))[-1].Children[0].Count | Should -Be 1
    }
}

Describe 'Viewer opening: offline and read only' {
    It 'opens an archive and a folder with all their objects' {
        $script:Opened.Encrypted, $script:Plain.Encrypted | Should -Be @($true, $false)
        $script:Opened.Rows.Count | Should -Be 42
        $script:Plain.Rows.Count | Should -Be 42
        $script:Opened.Details.Count | Should -Be 42
        $script:Opened.TenantId | Should -Be $script:Tenant
        $script:Opened.Integrity.Valid | Should -BeTrue
        @($script:Opened.Rows | Where-Object { -not $_.Readable }).Count | Should -Be 0
        @($script:Opened.Rows | Where-Object { $_.Assignments -gt 0 }).Count | Should -BeGreaterThan 0
        $script:Opened.TypeResults.Count | Should -Be 41
        $script:Opened.Unclassified.Count | Should -BeGreaterThan 0
    }

    It 'changes no file and no date of the backups, and leaves no decrypted folder' {
        $script:HashAfter | Should -BeExactly $script:HashBefore
        @(Get-ChildItem -LiteralPath $script:Temp -Force).Count | Should -Be 0
    }

    It 'refuses the request <Method> <Uri>' -ForEach @(
        @{ Method = 'GET'; Uri = '/deviceManagement/roleScopeTags' }, @{ Method = 'POST'; Uri = '/deviceManagement/roleScopeTags' }, @{ Method = 'DELETE'; Uri = '/deviceManagement/roleScopeTags/1' }
    ) {
        { Invoke-IbrGraphRequest -Method $Method -Uri $Uri } | Should -Throw $(if ($Method -eq 'GET') { '*works offline*' } else { '*' })
        # The transport refuses it by itself too, without the read-only mode in front.
        { & (Get-IbrGraphTransport) $Method $Uri $null } | Should -Throw '*works offline*'
    }

    It 'opens a backup in a new process, in strict mode, without the Microsoft Graph module' {
        $command = "Set-StrictMode -Version Latest; `$ErrorActionPreference = 'Stop'; foreach (`$f in 'Gui.Masking', 'Viewer.Menu', 'Viewer.Data') { . (Join-Path '$($script:AppRoot)' ('UI\SmartM365.IntuneBackupRecovery.' + `$f + '.ps1')) }; `$c = Initialize-IbrViewerEngine -AppRoot '$($script:AppRoot)'; Set-IbrLogSink -Sink {} -Console `$false; `$b = Open-IbrViewerBackup -Path '$($script:Folder.Path)' -Catalog `$c; [void]@(New-IbrViewerMenuTree -Row `$b.Rows); 'objects={0} graph={1}' -f `$b.Rows.Count, @(Get-Module 'Microsoft.Graph*').Count"
        $output = & (Get-Process -Id $PID).Path -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command $command 2>&1 | Out-String
        $output | Should -Match 'objects=42 graph=0'
    }

    It 'tells what is needed to open a backup' {
        Get-IbrViewerProtectionKind -Path $script:Archive.Path | Should -Be 'Password'
        Get-IbrViewerProtectionKind -Path $script:Folder.Path | Should -Be 'None'
    }

    It 'opens an archive protected by a certificate of the store, and refuses it without the certificate' {
        Get-IbrViewerProtectionKind -Path $script:CertificateArchive.Path | Should -Be 'Certificate'
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Protection Find-IbrCertificate { $null }
        { Open-IbrViewerBackup -Path $script:CertificateArchive.Path -Catalog $script:Catalog } | Should -Throw '*certificate*'
        $found = $script:Certificate
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Protection Find-IbrCertificate { $found }.GetNewClosure()
        @((Open-IbrViewerBackup -Path $script:CertificateArchive.Path -Catalog $script:Catalog).Rows).Count | Should -Be @($script:Opened.Rows).Count
        @(Get-ChildItem -LiteralPath $script:Temp -Directory).Count | Should -Be 0
    }

    It 'has no sign-in, request, restore, backup or file writing command in <_>' -ForEach $viewerFiles {
        $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot $_), [ref]$null, [ref]$null)
        $commands = @($ast.FindAll({ $args[0] -is [Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
        @($commands | Where-Object { $_ -match '^(Connect-|Invoke-|Save-|Export-|Protect-|Expand-|New-Item|Set-Content|Add-Content|Out-File|Copy-Item|Move-Item|Rename-Item|Remove-Item|Start-Process|New-IbrRestore)' }) | Should -BeNullOrEmpty
        $ast.Extent.Text | Should -Not -Match '\[(System\.)?IO\.File\]::|Net\.Http|WebClient'
        # Only the leftover function removes anything, and only decrypted temporary folders.
        @($commands | Where-Object { $_ -eq 'Remove-IbrPlainFolder' }).Count | Should -Be $(if ($_ -like '*Viewer.Data.ps1') { 1 } else { 0 })
    }
}

Describe 'Viewer opening: secret values' {
    It 'keeps no included secret in the opened backup' {
        $script:Opened.SecretValues | Should -Be 1 -Because 'the archive really holds the fictional secret'
        ConvertTo-Json -InputObject $script:Opened -Depth 60 -WarningAction SilentlyContinue | Should -Not -Match ([regex]::Escape($script:Secret))
        ($script:LogLines -join "`n") | Should -Not -Match ([regex]::Escape($script:Secret))
        @($script:Opened.Details | Where-Object { $_.PSObject.Properties['SecretValues'] }).Count | Should -Be 0
    }

    It 'says for each secret if it is in the backup' {
        $row = @($script:Opened.Rows | Where-Object SecretsHidden -GT 0)
        $row.Count | Should -Be 1
        @($script:Opened.Details[$row[0].Index].Secrets | Where-Object State -EQ 'Present, hidden')[0].Path | Should -Be 'omaSettings[1].value'
        @($script:Opened.Rows | Where-Object SecretsMissing -GT 0).Count | Should -BeGreaterThan 0
        # The same object in the backup without secrets.
        $same = @($script:Plain.Rows | Where-Object Id -EQ $row[0].Id)[0]
        $same.SecretsHidden | Should -Be 0
        @($script:Plain.Details[$same.Index].Secrets | Where-Object Path -EQ 'omaSettings[1].value')[0].State | Should -Be 'Not in the backup'
    }

    It 'removes a secret written in clear in an object file' {
        $copy = Copy-TestFolder 'clear-key'
        $row = @($script:Plain.Rows | Where-Object { $_.TypeKey -eq 'DeviceConfiguration' -and $_.Name -like '*Wi-Fi*' })[0]
        $file = $script:Plain.Details[$row.Index].File
        $envelope = Read-IbrJsonFile -Path (Join-Path $copy $file)
        $envelope.object | Add-Member -NotePropertyName extra -NotePropertyValue ([pscustomobject]@{ preSharedKey = $script:PlainKey })
        Save-IbrJsonFile -Path (Join-Path $copy $file) -InputObject $envelope -Confirm:$false
        Update-TestManifest -Path $copy -Relative $file
        $backup = Open-IbrViewerBackup -Path $copy -Catalog $script:Catalog
        $backup.Integrity.Valid | Should -BeTrue
        ConvertTo-Json -InputObject $backup -Depth 60 -WarningAction SilentlyContinue | Should -Not -Match $script:PlainKey
        @($backup.Details[$row.Index].Secrets | Where-Object Path -EQ 'extra.preSharedKey')[0].State | Should -Be 'Present, hidden'
    }

    It 'keeps scripts hidden until they are asked for' {
        $row = @($script:Opened.Rows | Where-Object TypeKey -EQ 'PowerShellScript')[0]
        $envelope = $script:Opened.Details[$row.Index].Envelope
        [string](Get-IbrGuiDisplayObject -Envelope $envelope).Object.scriptContent | Should -Match 'content hidden'
        [string](Get-IbrGuiDisplayObject -Envelope $envelope -ShowContent).Object.scriptContent | Should -Not -Match 'hidden'
    }

    It 'releases the password after the opening, and after a failure' {
        { $script:Password.Copy() } | Should -Throw
        $wrong = New-TestPassword 'Wrong-Password-Here-1' # secret-scan:allow
        { Open-IbrViewerBackup -Path $script:Archive.Path -Catalog $script:Catalog -Password $wrong } | Should -Throw '*Wrong password*'
        { $wrong.Copy() } | Should -Throw
        @(Get-ChildItem -LiteralPath $script:Temp -Force).Count | Should -Be 0
    }
}

Describe 'Viewer: app packages' {
    BeforeAll { . (Join-Path $script:AppRoot 'UI\SmartM365.IntuneBackupRecovery.Viewer.Detail.ps1') }

    It 'says if the package of an app was saved (<Status>)' -ForEach @(
        @{ Status = 'Saved'; Text = '^Saved in the package library when the backup was made \(3[.,]0 MB\)$'; Health = 0; Count = '1 saved, 0 not saved' }
        @{ Status = 'Missing'; Text = '^Not saved, Missing: Find the file\.$'; Health = 1; Count = '0 saved, 1 not saved' }
        @{ Status = 'NoContent'; Text = '^Find the file\.$'; Health = 0; Count = '0 saved, 0 not saved' }
    ) {
        $source = Open-IbrBackupSource -Path $script:Folder.Path -Catalog $script:Catalog
        $app = @($source.Items | Where-Object TypeKey -EQ 'AppWithContent')[0]
        $source.Integrity | Add-Member -NotePropertyName Packages -NotePropertyValue @([pscustomobject]@{ appId = $app.SourceId; status = $Status; sizeEncrypted = 3MB; message = 'Find the file.' }) -Force
        $backup = ConvertTo-IbrViewerBackup -Source $source -Catalog $script:Catalog
        $row = @($backup.Rows | Where-Object Id -EQ $app.SourceId)[0]
        (Get-IbrViewerOverviewRow -Row $row -Detail $backup.Details[$row.Index] -Catalog $script:Catalog | Where-Object Property -EQ 'App package').Value | Should -Match $Text
        @(Get-IbrViewerHealthRow -Backup $backup | Where-Object Category -EQ 'App package not saved').Count | Should -Be $Health
        (Get-IbrViewerBackupRow -Backup $backup | Where-Object Property -EQ 'App packages').Value | Should -Be $Count
    }

    It 'opens a backup made without the packages as before' {
        (Get-IbrViewerBackupRow -Backup $script:Plain | Where-Object Property -EQ 'App packages').Value | Should -Be 'Not included'
        @(Get-IbrViewerHealthRow -Backup $script:Plain | Where-Object Category -EQ 'App package not saved').Count | Should -Be 0
    }
}

Describe 'Viewer opening: difficult backups' {
    It 'asks for the password when none is given' {
        { Open-IbrViewerBackup -Path $script:Archive.Path -Catalog $script:Catalog } | Should -Throw '*password*'
    }

    It 'refuses a damaged archive and leaves nothing behind' {
        $bytes = [IO.File]::ReadAllBytes($script:Archive.Path)
        $bytes[$bytes.Length - 40] = $bytes[$bytes.Length - 40] -bxor 1
        $bad = Join-Path $TestDrive 'damaged.ibrenc'
        [IO.File]::WriteAllBytes($bad, $bytes)
        { Open-IbrViewerBackup -Path $bad -Catalog $script:Catalog -Password (New-TestPassword) } | Should -Throw '*damaged*'
        @(Get-ChildItem -LiteralPath $script:Temp -Force).Count | Should -Be 0
    }

    It 'refuses an interrupted backup' {
        { Open-IbrViewerBackup -Path (Copy-TestFolder 'stopped.partial') -Catalog $script:Catalog } | Should -Throw '*interrupted*'
    }

    It 'lists a changed, an unreadable and an unexpected file with their problem, and shows the others' {
        $copy = Copy-TestFolder 'changed'
        $files = @($script:Plain.Rows | Where-Object TypeKey -EQ 'DeviceConfiguration' | Select-Object -First 3 | ForEach-Object { $script:Plain.Details[$_.Index].File })
        [IO.File]::AppendAllText((Join-Path $copy $files[0]), ' ')
        [IO.File]::WriteAllText((Join-Path $copy $files[1]), '{ not json')
        [IO.File]::WriteAllText((Join-Path $copy $files[2]), '{"ibr":{"typeKey":"DeviceConfiguration","sourceId":"x","displayName":"odd"},"object":"text only"}')
        Update-TestManifest -Path $copy -Relative $files[2]
        $backup = Open-IbrViewerBackup -Path $copy -Catalog $script:Catalog
        $backup.Integrity.Valid | Should -BeFalse
        $backup.Rows.Count | Should -Be 42
        $rows = @($files | ForEach-Object { $file = $_; $backup.Rows | Where-Object { $backup.Details[$_.Index].File -eq $file } })
        $rows[0].Problems | Should -Match 'hash mismatch'
        $rows[1].Readable, $rows[2].Readable | Should -Be @($false, $false)
        $rows[2].Problems | Should -Match 'Missing or invalid object'
        @($backup.Rows | Where-Object { -not $_.Problems }).Count | Should -Be 39
    }

    It 'shows an object of an unknown type under Other' {
        $older = $script:Catalog | ConvertTo-Json -Depth 60 | ConvertFrom-Json
        $older.types = @($older.types | Where-Object key -NE 'AppCategory')
        $row = @((Open-IbrViewerBackup -Path $script:Folder.Path -Catalog $older).Rows | Where-Object TypeKey -EQ 'AppCategory')[0]
        $row.Problems | Should -Match 'not in this version of the catalog'
        $copy = Copy-TestFolder 'future'
        Rename-Item -LiteralPath (Join-Path $copy 'AppCategory') -NewName 'FutureType'
        $path = Join-Path $copy 'manifest.json'
        [IO.File]::WriteAllText($path, [IO.File]::ReadAllText($path).Replace('AppCategory', 'FutureType'))
        $backup = Open-IbrViewerBackup -Path $copy -Catalog $script:Catalog
        $future = @($backup.Rows | Where-Object TypeKey -EQ 'FutureType')
        $future.Count | Should -BeGreaterThan 0
        $future[0].Menu | Should -Be 'Other'
        @(New-IbrViewerMenuTree -Row $backup.Rows)[-1].Name | Should -Be 'Other'
    }
}

Describe 'Viewer: decrypted folders left by a killed process' {
    BeforeEach {
        $script:LeftRoot = Join-Path $TestDrive ('left-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        function New-TestLeftover([string]$Name, [int]$Hours) {
            $path = Join-Path $script:LeftRoot $Name
            [void][IO.Directory]::CreateDirectory($path)
            [IO.File]::WriteAllText((Join-Path $path 'object.json'), 'plain')
            $time = [datetime]::UtcNow.AddHours(-$Hours)
            [IO.Directory]::SetCreationTimeUtc($path, $time); [IO.Directory]::SetLastWriteTimeUtc($path, $time)
            $path
        }
        $script:Old = New-TestLeftover ('SmartM365-IBR-Open-' + 'a' * 32) 30
        $script:Recent = New-TestLeftover ('SmartM365-IBR-Verify-' + 'b' * 32) 2
        $script:Foreign = New-TestLeftover 'SmartM365-IBR-Demo-12345678' 30
    }

    It 'reports the folders of the tool only, and which ones are old enough' {
        $found = @(Get-IbrViewerLeftoverFolder -TempPath $script:LeftRoot)
        $found.Count | Should -Be 2
        @($found | Where-Object Removable).Path | Should -Be $script:Old
    }

    It 'removes only an old one, and nothing with -WhatIf' {
        Remove-IbrViewerLeftoverFolder -Path $script:Old -TempPath $script:LeftRoot -WhatIf
        Test-Path -LiteralPath $script:Old | Should -BeTrue
        foreach ($path in $script:Recent, $script:Foreign, $script:LeftRoot) { { Remove-IbrViewerLeftoverFolder -Path $path -TempPath $script:LeftRoot -Confirm:$false } | Should -Throw '*not a leftover*' }
        Remove-IbrViewerLeftoverFolder -Path $script:Old -TempPath $script:LeftRoot -Confirm:$false
        Test-Path -LiteralPath $script:Old | Should -BeFalse
        (Test-Path -LiteralPath $script:Recent) -and (Test-Path -LiteralPath $script:Foreign) | Should -BeTrue
    }

    It 'refuses a folder that holds a link' {
        $target = Join-Path $script:LeftRoot 'target'
        [void][IO.Directory]::CreateDirectory($target)
        [IO.File]::WriteAllText((Join-Path $target 'keep.txt'), 'keep')
        [void](New-Item -ItemType Junction -Path (Join-Path $script:Old 'link') -Target $target)
        [IO.Directory]::SetLastWriteTimeUtc($script:Old, [datetime]::UtcNow.AddHours(-30))
        { Remove-IbrViewerLeftoverFolder -Path $script:Old -TempPath $script:LeftRoot -Confirm:$false } | Should -Throw '*holds a link*'
        [IO.File]::ReadAllText((Join-Path $target 'keep.txt')) | Should -Be 'keep'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDBfGnl6XtkPOdd
# 8SytA0YoTiMk3oeDxZzFw8DMbuplYKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIH/1be8DFwDRgXowG5u4sOyK5wWLUBWUoCnryLIQ/kulMA0GCSqG
# SIb3DQEBAQUABIIBgLAcD0sBX1Mu+svx2thZfWAXsHSTLtM0KfJCoq6DyxrAxJC2
# bhWS50mt4Z5gMHyy6mIdG5S74q2R1WdMrkkTJ8qL02Khc1KKUq7qUGwEMvUOh9At
# MmdiDkMv9QbZDNwTbtUdCDR38t8B6jr5EO+XgnQ0mpBdkVFw5T++yRSXc1mFe9om
# c3NFdJRvgWKlP9l6x7pgdVkezFBngsWmA5DC/9nX1fWXBoS1swcjIuP9Pi1NvqiP
# B7tQzGhT6phcUINzw3wgIsoNaVGA9Og9OaKNr+5Sbg6FIzdF+XNqIvsCr9Tbi3+5
# kK3PDKXaN5rl7alVsAt7XBn/CGZLIWRtu8TULCTGuY7chnPNzAqX/Vc7pxZF6oeB
# LXjniU5aW8zHBh82auKy16YK1hmBDZQtu4Lf1sNHVVpKyK9rsJPcupdFihI1N/FM
# nYFwV7Bywu/wGQkVphBgu+rW90dDChiGPqTBjbN/w6oDl4w5uEAzqd9NF9IIbVcB
# FTUe0q7CNAPfTPEI4qGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MjBaMC8GCSqGSIb3DQEJBDEiBCDscpUauXh6CODQ/FfrTvNFPLDCFWlRPEoTsoV2
# g1uyJTANBgkqhkiG9w0BAQEFAASCAgB6Djxs9p27wwBzsbWtIZG/8HH54UJRnZDa
# qX5xlN14kztWILgY8C/gMqM2hy6g1hWzRTF9h5A4YPO+1fedJi/C15Qmq7j3mCCO
# fh2UmwktaSCiYc+Ks7N6W32KsvsLakvNSACuALPtr/IqbVCbC6tffYZqB+z18COP
# wDOjtJjbk6zyTNh0EGwLyQAk6OAmBa/7aHOpSJVOFhK+4Sop5f0EdreTvbw0+YZ+
# vFSG/WaJIU6JvetudDZkZ+fs7PYVEgwWiC1hsUiM9L5WJXl9wf6VUShT1bK/MWRF
# X0B5CWFZMy4gxSEXHKK5rmTrq4rEA4aVtFqIKkpL53nxtLJ64bSa/gfaT65zxSKi
# HbgOsSGzwV5FyItUVnlVZPXeidTcM38YmhUj5QDErkuHeRa38u4kIcWHF4U6qks3
# 4FiJ37lg2NmAmjicYhqnjYvKU5QyVGJvAVhAJb91VEpOCD7x44/kOwUk63a7xWYG
# XQ+rzEcTAsdccU57o+38KCUAIFxOmPtg9UAUq2DEXd2Y197ZwcH3c9If7TdRbLCu
# ULKCuykoW45IsQICPgLHk3+I4e7hFZ2sWOYwMdXWzpGCmMLWbQTQKLTPHkIgGYnH
# BO5i5gXdI7Do8UJ58pUkerIYyuIXZPK4cCS2Any906aKIi6oLTYtz/U/9eRZkmMj
# myalmJs50w==
# SIG # End signature block
