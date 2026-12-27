#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the window of the backup viewer: start, navigation, search, sheet, error cases,
    read only. Backups and secrets are invented.

.VERSION
    1.1.0
#>

BeforeDiscovery {
    $viewerFiles = @('UI\SmartM365-IntuneBackupRecovery-Viewer.ps1', 'UI\SmartM365.IntuneBackupRecovery.Viewer.Detail.ps1', 'UI\SmartM365.IntuneBackupRecovery.Viewer.Compare.ps1', 'UI\SmartM365.IntuneBackupRecovery.Viewer.CompareWindow.ps1')
    $sharedFiles = @('Gui.Theme', 'Gui.Masking', 'Viewer.Menu', 'Viewer.Data', 'Viewer.Detail', 'Viewer.Compare', 'Viewer.CompareWindow' | ForEach-Object { "UI\SmartM365.IntuneBackupRecovery.$_.ps1" })
}

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    $script:Pwsh = (Get-Process -Id $PID).Path
    $script:Viewer = Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-Viewer.ps1'
    foreach ($file in 'Gui.Masking', 'Viewer.Menu', 'Viewer.Data', 'Viewer.Detail') { . (Join-Path $script:AppRoot "UI\SmartM365.IntuneBackupRecovery.$file.ps1") }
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

    $script:DemoOutput = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $script:AppRoot 'UI\SmartM365.IntuneBackupRecovery.Viewer.Demo.ps1') -Folder $script:Backups -DemoText $script:DemoText *>&1 | Out-String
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
        foreach ($folder in 'Modules', 'UI') { Copy-Item -LiteralPath (Join-Path $script:AppRoot $folder) -Destination $copy -Recurse }
        Remove-Item -LiteralPath (Join-Path $copy $_)
        $output = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $copy 'UI\SmartM365-IntuneBackupRecovery-Viewer.ps1') -ValidateOnly 2>&1 | Out-String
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

    It 'reaches every control with Tab and with Shift+Tab, a table being one stop' {
        $script:Seen.TabStops | Should -Be 'ChangeBackupButton TreeViewItem SearchBox TypeCombo ShowCombo DataGridCell ShowContentCheck TabItem DataGridCell ToggleLogButton OpenLogFolderButton'
        $script:Seen.TabStopsBack | Should -Be $script:Seen.TabStops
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
        $script:Seen.SheetCount | Should -Be 42
        $script:Seen.SheetTextLength | Should -BeGreaterThan 10000
        $script:Seen.SecretShown | Should -BeFalse
    }

    It 'proposes two backups, compares them and shows only the differences first' {
        $script:Seen.CompareProposed | Should -Be '1,0'
        $script:Seen.CompareSwapped | Should -Be '0,1'
        $script:Seen.CompareSameRefused | Should -BeTrue
        $script:Seen.CompareStates | Should -Be 'Added,Changed,Removed'
        $script:Seen.CompareAll | Should -Be 43
        $script:Seen.CompareErrors | Should -Be 0 -Because $script:Seen.LastError
    }

    It 'never shows a secret value in a comparison, content shown included' {
        $script:Seen.CompareTextLength | Should -BeGreaterThan 500
        $script:Seen.CompareSecretShown | Should -BeFalse
        $script:Seen.CompareHiddenAgain | Should -BeTrue
    }

    It 'reaches every control of the comparison with Tab, both ways' {
        $script:Seen.CompareTabStops | Should -Be 'SaveReportButton ChangeCompareButton TreeViewItem CompareSearchBox CompareShowCombo DataGridCell CompareAllCheck CompareContentCheck TabItem DataGridCell ToggleLogButton OpenLogFolderButton'
        $script:Seen.CompareTabStopsBack | Should -Be $script:Seen.CompareTabStops
    }

    It 'keeps the previous choice when a password is canceled' { $script:Seen.CompareCanceled | Should -BeTrue }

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

    It 'shows the permissions and the assignments of a role with names, and says that it is assigned' {
        $row = @($script:Backup.Rows | Where-Object Name -EQ 'Contoso Site Operator')[0]
        $row.Assignments | Should -Be 1
        $detail = $script:Backup.Details[$row.Index]
        $lines = @(Get-IbrViewerPropertyRow -Detail $detail -References $script:Backup.References | ForEach-Object { '{0}={1}' -f $_.Property, $_.Value })
        $lines | Should -Contain 'Permission > Organization=Read'
        $lines | Should -Contain 'Role assignment > Contoso Paris operators > Members=Contoso-Paris-Admins'
        $lines | Should -Contain 'Role assignment > Contoso Paris operators > Scope groups=Contoso-Devices-Pilot'
        $lines | Should -Contain 'Role assignment > Contoso Paris operators > Scope tags=Contoso-Paris'
        @($lines | Where-Object { $_ -match 'Microsoft\.Intune|resource action' }).Count | Should -Be 0
        (Get-IbrViewerAssignmentRow -Detail $detail -References $script:Backup.References | ForEach-Object { '{0}:{1}' -f $_.Mode, $_.Target }) -join '|' | Should -Be 'Members:Contoso-Paris-Admins|Scope:Contoso-Devices-Pilot'
    }

    It 'lists each item of a policy set on one line' {
        $row = @($script:Backup.Rows | Where-Object TypeKey -EQ 'PolicySet')[0]
        $lines = @(Get-IbrViewerPropertyRow -Detail $script:Backup.Details[$row.Index] | ForEach-Object { '{0}={1}' -f $_.Property, $_.Value })
        $lines | Should -Contain 'Item > Contoso app=Office suite app, required'
        @($lines | Where-Object { $_ -match '^(Assignments|Items) ' }).Count | Should -Be 0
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCD9pMfRj3GXid/Q
# Eju2d/GF/H8/B3MifcYpLTIhpzfVVaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIIwAP/jVUSGwcIfMr3s7SXupp9RIL3aE9ud3miV0T67fMA0GCSqG
# SIb3DQEBAQUABIIBgBLys6xMEyKPqtmw6tv2SyWztWnA4D44HWCfM3KXkgBJYAL9
# nX3axG/+DSmQy/geGPlZBF99ijIawSBUjwt4UMwbcSvON5Y4pMKiKkRbksh1Obvp
# ysOJ0IAnPr3pfPq9MReiI/vkCWL4TEeTqxQWcPKjNIKTX2dpNQ3TpKtuv2MQIW80
# zlA0eRI5t/D4o6LIITWLn6V1uR1U85qVXpwsfM3Pvnm7R8LAfjNi4seMLVHvlkZO
# WQvmc60GM8ANkdTOx2AY4w7AJmdjzvnmdJ+bnLlLRwCIfJpYv+LprtgmEVyoX2hD
# JziGrEg53+aSCJZdTk1Apb3XewtZDPna0HvZUN+XrJFU+5ljBXPwVC+eAHlnRocH
# acVAMzxo1+zzAT/L9QUyEX2Vwo2ejNL7lwGTJx4HS5N4UXnzEMjwptYsVSTJrmpt
# t1U556JiixJawXmIXa2bal0BDgmj9H7hhnG1hzAhXUOulOuyTbvLufrZDYn23c+U
# jrImK/YacAs6Rv2m0aGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzdaMC8GCSqGSIb3DQEJBDEiBCBpTrvVvJWtR+5jDIj08AVSH8Knf5z+3aWTWb2D
# UcHYoTANBgkqhkiG9w0BAQEFAASCAgAv/DuafgCbXWVuz5R58MF7Ax+IbvM05T7q
# M0XqsGD+/xK1yJ8ccP7rytqJy95sMhGYkAXWUmC6xroCkbyKbD+EK/rUESRKCIsz
# TekIjsPC+mz1uhkFNhIdpo8ImD0t58H82fNEKusHt88Icr7mRO+GlYoM+NbGGJ6p
# YNZl7aivwYz81v53qMnzwop1ru5isU574KgbmjV0FHFr+wxswTolV4Yu1q3MRr0n
# ZlydXwuqx+VXzzJb8dwKXVfeO5gyvYvhPKtXUx3bIiRmcarJc2FJ240KHHkfTv6s
# utQOmQIcw/cKL7lMW5YdAOrJqA1zYmHIHOkJbvqITTKP7m9nHZ0ihfUp6OjiiMwD
# sTa1sDqt6H8De5W1YcchrOgcwSAHIH0A6qE8ZOdySp2DwFwr0ejbrb9w7SRdM57A
# jgvMrxaTilV3dNkgwf6Qzu3y9IAY9Ht0xW79CLFLg17LjWnqrb9C+ZT1umKnmfnF
# gyz1F4jC37Yv7NnMiQy5Rqc353Gs/C1RMf6uPly54hQcCbW+adF+1ovTwJxWirHp
# J4CXgVoa8epF7BWPN3xuY52wZwnZ65f80iwypoYE5fWHuA91NeelQqvmQCUvov2u
# oRpdlVQMZ/0e2vy+JqOohBMUq98nWIkzeXs9OijoqOQZ8sXx9rFC+IAoczO46b+4
# Z6Xa2QFg9A==
# SIG # End signature block
