#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the window of the backup viewer: start, navigation, search, sheet, error cases,
    read only. Backups and secrets are invented.

.VERSION
    0.4.0
#>

BeforeDiscovery {
    $viewerFiles = @('SmartM365-IntuneBackupRecovery-Viewer.ps1', 'SmartM365.IntuneBackupRecovery.Viewer.Detail.ps1')
    $sharedFiles = @('Gui.Theme', 'Gui.Masking', 'Viewer.Menu', 'Viewer.Data', 'Viewer.Detail' | ForEach-Object { "SmartM365.IntuneBackupRecovery.$_.ps1" })
}

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    $script:Pwsh = (Get-Process -Id $PID).Path
    $script:Viewer = Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery-Viewer.ps1'
    foreach ($file in 'Gui.Masking', 'Viewer.Menu', 'Viewer.Data', 'Viewer.Detail') { . (Join-Path $script:AppRoot "SmartM365.IntuneBackupRecovery.$file.ps1") }
    $script:Catalog = Initialize-IbrViewerEngine -AppRoot $script:AppRoot
    Set-IbrLogSink -Sink { param($Line) [void]$Line } -Console $false
    Set-IbrLogPath -Path ''
    $script:DemoText = 'Viewer-Test-Password-31' # secret-scan:allow
    $script:Work = Join-Path $TestDrive 'work'
    # Own temporary folder: leftovers are looked for here, never in the one of the computer.
    $script:Temp = Join-Path $TestDrive 'temp'
    $script:Backups = Join-Path $script:Temp 'SmartM365-IBR-Demo-test0001\BackupRoot'
    foreach ($path in $script:Work, $script:Backups) { [void][IO.Directory]::CreateDirectory($path) }
    $script:SavedTemp = $env:TEMP, $env:TMP
    $env:TEMP = $script:Temp; $env:TMP = $script:Temp
    function Get-TestHash([string]$Path) { @(Get-ChildItem -LiteralPath $Path -Recurse -Force -File | Sort-Object FullName | ForEach-Object { '{0}|{1}|{2:o}' -f $_.FullName, (Get-FileHash -LiteralPath $_.FullName).Hash, $_.LastWriteTimeUtc }) -join "`n" }

    $script:DemoOutput = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Viewer.Demo.ps1') -Folder $script:Backups -DemoText $script:DemoText *>&1 | Out-String
    $script:DemoExit = $LASTEXITCODE
    $script:HashBefore = Get-TestHash $script:Backups
    $resultPath = Join-Path $script:Work 'result.json'
    $script:DriverOutput = & $script:Pwsh -NoProfile -STA -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-ViewerDriver.ps1') -AppFolder $script:AppRoot -Backups $script:Backups -ResultPath $resultPath -DemoText $script:DemoText *>&1 | Out-String
    $script:Seen = if (Test-Path -LiteralPath $resultPath) { Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json -AsHashtable } else { @{ Failure = $script:DriverOutput } }
    $script:HashAfter = Get-TestHash $script:Backups

    $archive = @(Get-ChildItem -LiteralPath $script:Backups -Recurse -File -Filter '*.ibrenc')[0].FullName
    $password = [Security.SecureString]::new(); foreach ($character in $script:DemoText.ToCharArray()) { $password.AppendChar($character) }
    $script:Backup = Open-IbrViewerBackup -Path $archive -Catalog $script:Catalog -Password $password
    function Get-TestDetail([string]$Name) { $script:Backup.Details[@($script:Backup.Rows | Where-Object Name -EQ $Name)[0].Index] }
    function New-TestDetail([hashtable]$Object) { [pscustomobject]@{ File = 'x.json'; Envelope = [pscustomobject]@{ ibr = [pscustomobject]@{ typeKey = 'PowerShellScript' }; object = [pscustomobject]$Object }; Assignments = @(); Secrets = @(); Problems = @() } }
}

AfterAll { if ($script:SavedTemp) { $env:TEMP = $script:SavedTemp[0]; $env:TMP = $script:SavedTemp[1] } }

Describe 'Viewer window: start' {
    It 'stops with a clear message when <_> is missing' -ForEach $sharedFiles {
        $copy = Join-Path $TestDrive ('app-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        [void][IO.Directory]::CreateDirectory($copy)
        Get-ChildItem -LiteralPath $script:AppRoot -File | Where-Object { $_.Extension -in '.ps1', '.psm1', '.template' } | Copy-Item -Destination $copy
        Remove-Item -LiteralPath (Join-Path $copy $_)
        $output = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $copy 'SmartM365-IntuneBackupRecovery-Viewer.ps1') -ValidateOnly 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 1
        ($output -replace '\s+', ' ') | Should -Match 'missing or damaged'
    }

    It 'builds its window with -ValidateOnly -Demo, without any backup left' {
        $config = Join-Path $script:Work 'config.json'
        [IO.File]::WriteAllText($config, (@{ Paths = @{ LogDirectory = (Join-Path $script:Work 'validate-logs'); BackupRoot = $script:Backups } } | ConvertTo-Json))
        $before = (Get-FileHash -LiteralPath $config).Hash
        & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $script:Viewer -ConfigPath $config -Demo -ValidateOnly 2>&1 | Out-Null
        $LASTEXITCODE | Should -Be 0
        @(Get-ChildItem -LiteralPath $script:Temp -Directory).Name | Should -Be 'SmartM365-IBR-Demo-test0001'
        (Get-FileHash -LiteralPath $config).Hash | Should -Be $before
    }

    It 'never creates a missing configuration file' {
        $config = Join-Path $script:Work 'missing.json'
        $output = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $script:Viewer -ConfigPath $config -ValidateOnly 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 1
        ($output -replace '\s+', ' ') | Should -Match 'Configuration file not found'
        Test-Path -LiteralPath $config | Should -BeFalse
    }
}

Describe 'Viewer window: read only' {
    It 'has no sign-in, request, restore, backup or export command in <_>' -ForEach $viewerFiles {
        $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot $_), [ref]$null, [ref]$null)
        $commands = @($ast.FindAll({ param($node) $node -is [Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { [string]$_.GetCommandName() } | Sort-Object -Unique)
        $commands | Should -Not -Contain 'Invoke-Expression'
        $commands | Where-Object { $_ -match '^(Connect-|Invoke-(Ibr(Graph|Backup|Restore|Rollback|Gui)|Mg|Rest|Web)|New-Ibr(Restore|Backup)|Save-Ibr(Json|Config)|Import-IbrConfiguration|Set-Content|Add-Content|Out-File|Export-|Copy-Item|Move-Item|Remove-Item|Rename-Item|New-Item|Remove-IbrBackup)' } | Should -BeNullOrEmpty
    }

    It 'has no button that restores, exports, deletes or signs in' {
        $text = [IO.File]::ReadAllText($script:Viewer)
        $buttons = @([regex]::Matches($text, '<Button [^>]*Content="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
        $buttons.Count | Should -BeGreaterThan 8
        $buttons | Where-Object { $_ -match 'restore|roll ?back|export|delete|connect|sign|backup now' } | Should -BeNullOrEmpty
    }

    It 'changes no file and no date of the backups' {
        $script:DemoExit | Should -Be 0 -Because $script:DemoOutput
        $script:HashBefore | Should -Not -BeNullOrEmpty
        $script:HashAfter | Should -BeExactly $script:HashBefore
    }

    It 'writes no object name and no secret in its log' {
        $log = @(Get-ChildItem -LiteralPath (Join-Path $script:Work 'logs') -File | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }) -join "`n"
        $log | Should -Match 'Encrypted backup opened'
        $log | Should -Not -Match 'Contoso OMA|wallpaper|FakeOmaSecret|Viewer-Test-Password'
    }
}

Describe 'Viewer window: use' {
    It 'runs the whole scenario' { $script:Seen['Failure'] | Should -BeNullOrEmpty }

    It 'lists the backups and opens one with Enter' {
        $script:Seen.Listed | Should -Be 3
        $script:Seen.EnterOpened | Should -BeTrue
        $script:Seen.MenuEntries | Should -Be 'Overview:|Health:|Objects:All objects|Objects:Devices|Objects:Apps|Objects:Endpoint security|Objects:Tenant administration'
    }

    It 'sorts, filters and searches' {
        $script:Seen.Ascending | Should -BeTrue
        $script:Seen.Descending | Should -BeTrue
        $script:Seen.MissingSecrets | Should -Be 2
        $script:Seen.TypeFilter | Should -Be 'Remediation'
        $script:Seen.SearchById | Should -Be 'Contoso OMA custom'
    }

    It 'reaches every control with Tab, a table being one stop' {
        $script:Seen.TabStops | Should -Be 'ChangeBackupButton TreeViewItem SearchBox TypeCombo ShowCombo DataGridCell ShowContentCheck TabItem DataGridCell ToggleLogButton OpenLogFolderButton'
    }

    It 'hides scripts again when another object is selected' {
        $script:Seen.ScriptHidden | Should -BeTrue
        $script:Seen.ScriptShown | Should -BeTrue
        $script:Seen.ContentWarning | Should -Be 'Visible'
        $script:Seen.HiddenAgain | Should -BeTrue
    }

    It 'follows a reference and shows what uses an object' {
        $script:Seen.GoToEnabled | Should -BeTrue
        $script:Seen.ReferenceOpened | Should -Be 'Contoso-Paris'
        $script:Seen.UsedBy | Should -BeTrue
    }

    It 'shows every tab of every object without an error and without a secret value' {
        $script:Seen.SheetErrors | Should -Be 0 -Because $script:Seen.LastError
        $script:Seen.SheetCount | Should -Be 29
        $script:Seen.SheetTextLength | Should -BeGreaterThan 10000
        $script:Seen.SecretShown | Should -BeFalse
    }

    It 'drops the opened backup before another one, and keeps it when the password is canceled' {
        $script:Seen.DroppedFirst | Should -BeTrue
        $script:Seen.CancelKept | Should -BeTrue
    }

    It 'opens a chosen backup folder directly' {
        $script:Seen.FolderOpened | Should -BeTrue
        $script:Seen.RootKept | Should -BeTrue
    }

    It 'reports a file that is not an archive, and an empty folder' {
        $script:Seen.BadFileError | Should -BeTrue
        $script:Seen.EmptyText | Should -Be 'Visible'
    }

    It 'removes a leftover folder only after a Yes' {
        $script:Seen.Banner | Should -Be 'Visible'
        $script:Seen.KeptOnNo | Should -BeTrue
        $script:Seen.RemovedOnYes | Should -BeTrue
    }

    It 'leaves no decrypted folder when it is closed during an opening' {
        $script:Seen.StoppedWhileOpen | Should -BeTrue
        $script:Seen.NothingLeft | Should -BeTrue
    }

    It 'passes its own demonstration scenario and removes its folder' {
        $config = Join-Path $script:Work 'smoke.json'
        [IO.File]::WriteAllText($config, (@{ Paths = @{ LogDirectory = (Join-Path $script:Work 'smoke-logs') } } | ConvertTo-Json))
        $output = & $script:Pwsh -NoProfile -STA -ExecutionPolicy Bypass -File $script:Viewer -ConfigPath $config -Demo -SmokeTest 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 0 -Because $output
        @(Get-ChildItem -LiteralPath $script:Temp -Directory).Name | Should -Be 'SmartM365-IBR-Demo-test0001'
    }
}

Describe 'Viewer sheet: texts' {
    It 'writes <Name> as <Label>' -ForEach @(
        @{ Name = 'runAsAccount'; Label = 'Run as account' }, @{ Name = 'runAs32Bit'; Label = 'Run as 32 bit' }, @{ Name = 'omaUri'; Label = 'Oma uri' }, @{ Name = 'CompletedWithWarnings'; Label = 'Completed with warnings' }, @{ Name = 'DNSServers'; Label = 'DNS servers' }, @{ Name = ''; Label = '' }
    ) { ConvertTo-IbrViewerLabel -Name $Name | Should -BeExactly $Label }

    It 'reads a script saved as base64, and not a word or a binary value' {
        ConvertTo-IbrViewerText -Value ([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("Write-Output 'hello'"))) | Should -Be "Write-Output 'hello'"
        ConvertTo-IbrViewerText -Value 'notConfigured' | Should -Be 'notConfigured'
        ConvertTo-IbrViewerText -Value ([Convert]::ToBase64String([byte[]](@(0, 255, 254) * 100))) | Should -Match '^\(binary content'
        ConvertTo-IbrViewerText -Value $true | Should -Be 'Yes'
    }

    It 'lists the settings of a Settings Catalog policy by definition, with its missing secret' {
        $rows = @(Get-IbrViewerPropertyRow -Detail (Get-TestDetail 'Contoso Edge baseline'))
        $secret = @($rows | Where-Object Value -EQ '(secret value, not in the backup)')
        $secret.Count | Should -Be 1
        $secret[0].Property | Should -Not -Match '[\[\] >]' -Because 'the setting is named by its definition'
        @($rows | Where-Object Property -Match 'settingInstance|Setting instance').Count | Should -Be 0
    }

    It 'names the group, the filter and the scope tags of an object' {
        $detail = Get-TestDetail 'Contoso OMA custom'
        $assignment = @(Get-IbrViewerAssignmentRow -Detail $detail -References $script:Backup.References)
        $assignment.Count | Should -Be 1
        $assignment[0].Target | Should -Be 'Contoso-Devices-Pilot'
        $assignment[0].Filter | Should -Be 'Contoso corporate Windows'
        $assignment[0].Mode | Should -Be 'Included'
        (@(Get-IbrViewerScopeTagRow -Detail $detail -References $script:Backup.References).Name -join ',') | Should -Be 'Contoso-Paris,Default'
    }

    It 'shows exclusions, all devices, and a group whose name was not saved' {
        $detail = [pscustomobject]@{ Assignments = @(
                [pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = 'unknown-group' } },
                [pscustomobject]@{ intent = 'required'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' } }) }
        $rows = @(Get-IbrViewerAssignmentRow -Detail $detail -References $null)
        $rows[0].Mode | Should -Be 'Excluded'
        $rows[0].Target | Should -Be '(name not in the backup)'
        $rows[1].Target | Should -Be 'All devices'
        $rows[1].Intent | Should -Be 'Required'
    }

    It 'folds long base64 values and cuts a very long JSON until everything is asked for' {
        $folded = Get-IbrViewerJsonText -Detail (New-TestDetail @{ displayName = 'x'; blob = ('QUJD' * 300) })
        $folded.Shortened | Should -BeTrue
        $folded.Text | Should -Match 'base64 folded, 1200 characters'
        $detail = New-TestDetail @{ displayName = 'x'; text = ('a b ' * 60000) }
        $short = Get-IbrViewerJsonText -Detail $detail
        $short.Text | Should -Match 'text cut, use Show all'
        $full = Get-IbrViewerJsonText -Detail $detail -Full
        $full.Shortened | Should -BeFalse
        $full.Text.Length | Should -BeGreaterThan 240000
    }

    It 'puts the problems first in the health of a backup' {
        $damaged = @(Get-ChildItem -LiteralPath $script:Backups -Recurse -Filter 'manifest.json' | Sort-Object { $_.Directory.Name })[0].DirectoryName
        $rows = @(Get-IbrViewerHealthRow -Backup (Open-IbrViewerBackup -Path $damaged -Catalog $script:Catalog))
        $rows[0].Level | Should -Be 'Error'
        $rows.Category | Should -Contain 'Object with a problem'
        $rows.Category | Should -Contain 'Type not fully saved'
        $rows.Category | Should -Contain 'Object of an unknown type'
        $rows.Category | Should -Contain 'Secret not in the backup'
        $rows[-1].Level | Should -Be 'Information'
    }
}
