#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the base of the backup viewer: menu of the 32 types, read-only opening,
    refused requests, secret values removed. Backups and secrets are invented.

.VERSION
    0.4.0
#>

BeforeDiscovery {
    $appRoot = Split-Path -Path $PSScriptRoot -Parent
    $catalog = Get-Content -LiteralPath (Join-Path $appRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -Raw | ConvertFrom-Json
    $typeCases = @($catalog.types | ForEach-Object { @{ Key = [string]$_.key } })
    $viewerFiles = @('SmartM365.IntuneBackupRecovery.Viewer.Menu.ps1', 'SmartM365.IntuneBackupRecovery.Viewer.Data.ps1', 'SmartM365.IntuneBackupRecovery.Gui.Masking.ps1')
}

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($file in 'SmartM365.IntuneBackupRecovery.Gui.Masking.ps1', 'SmartM365.IntuneBackupRecovery.Viewer.Menu.ps1', 'SmartM365.IntuneBackupRecovery.Viewer.Data.ps1', 'Tests\SmartM365-IntuneBackupRecovery-TestHelpers.ps1') { . (Join-Path $script:AppRoot $file) }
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

    It 'places the 32 types only, in the approved menus' {
        $keys = @($script:IbrViewerMenu.Values | ForEach-Object { $_.Values } | ForEach-Object { $_ })
        $keys.Count | Should -Be 32
        @($keys | Where-Object { $_ -cnotin @($script:Catalog.types.key) }).Count | Should -Be 0
        @($script:IbrViewerMenu.Keys | ForEach-Object { '{0} {1}' -f $_, @($script:IbrViewerMenu[$_].Values | ForEach-Object { $_ }).Count }) -join ', ' | Should -Be 'Devices 20, Apps 8, Endpoint security 2, Tenant administration 2'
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
        $script:Opened.Rows.Count | Should -Be 29
        $script:Plain.Rows.Count | Should -Be 29
        $script:Opened.Details.Count | Should -Be 29
        $script:Opened.TenantId | Should -Be $script:Tenant
        $script:Opened.Integrity.Valid | Should -BeTrue
        @($script:Opened.Rows | Where-Object { -not $_.Readable }).Count | Should -Be 0
        @($script:Opened.Rows | Where-Object { $_.Assignments -gt 0 }).Count | Should -BeGreaterThan 0
        $script:Opened.TypeResults.Count | Should -Be 32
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
        $command = "Set-StrictMode -Version Latest; `$ErrorActionPreference = 'Stop'; foreach (`$f in 'Gui.Masking', 'Viewer.Menu', 'Viewer.Data') { . (Join-Path '$($script:AppRoot)' ('SmartM365.IntuneBackupRecovery.' + `$f + '.ps1')) }; `$c = Initialize-IbrViewerEngine -AppRoot '$($script:AppRoot)'; Set-IbrLogSink -Sink {} -Console `$false; `$b = Open-IbrViewerBackup -Path '$($script:Folder.Path)' -Catalog `$c; [void]@(New-IbrViewerMenuTree -Row `$b.Rows); 'objects={0} graph={1}' -f `$b.Rows.Count, @(Get-Module 'Microsoft.Graph*').Count"
        $output = & (Get-Process -Id $PID).Path -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command $command 2>&1 | Out-String
        $output | Should -Match 'objects=29 graph=0'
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
        $backup.Rows.Count | Should -Be 29
        $rows = @($files | ForEach-Object { $file = $_; $backup.Rows | Where-Object { $backup.Details[$_.Index].File -eq $file } })
        $rows[0].Problems | Should -Match 'hash mismatch'
        $rows[1].Readable, $rows[2].Readable | Should -Be @($false, $false)
        $rows[2].Problems | Should -Match 'cannot be shown'
        @($backup.Rows | Where-Object { -not $_.Problems }).Count | Should -Be 26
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
