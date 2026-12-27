#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the start of the backup and restore window and for its shared files.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    $script:Pwsh = (Get-Process -Id $PID).Path
    $script:GuiText = [IO.File]::ReadAllText((Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1'))
}

Describe 'Backup and restore window: start' {
    It 'stops with a clear message when <_> is missing' -ForEach @('UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1', 'UI\SmartM365.IntuneBackupRecovery.Gui.Masking.ps1', 'Modules\SmartM365.IntuneBackupRecovery.Terms.ps1', 'TERMS-OF-USE.md') {
        $copy = Join-Path $TestDrive ('app-' + [guid]::NewGuid().ToString('N').Substring(0, 6))
        [void][IO.Directory]::CreateDirectory($copy)
        Get-ChildItem -LiteralPath $script:AppRoot -File | Where-Object { $_.Extension -in '.ps1', '.psm1', '.template', '.md' } | Copy-Item -Destination $copy
        foreach ($folder in 'Modules', 'UI', 'Catalog') { Copy-Item -LiteralPath (Join-Path $script:AppRoot $folder) -Destination $copy -Recurse }
        Remove-Item -LiteralPath (Join-Path $copy $_)
        # The default log folder is the real Documents folder.
        [IO.File]::WriteAllText((Join-Path $copy 'SmartM365-IntuneBackupRecovery.config.json'), (@{ Paths = @{ LogDirectory = 'Logs' } } | ConvertTo-Json))
        $output = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $copy 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1') -ValidateOnly 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 1
        ($output -replace '\s+', ' ') | Should -Match 'missing or damaged'
        ($output -replace '\s+', '') | Should -Match ([regex]::Escape($_))
    }

    It 'leaves no demonstration folder after -ValidateOnly -Demo' {
        $temp = Join-Path $TestDrive 'temp'
        [void][IO.Directory]::CreateDirectory($temp)
        [IO.File]::WriteAllText((Join-Path $TestDrive 'config.json'), (@{ Paths = @{ LogDirectory = (Join-Path $TestDrive 'logs') } } | ConvertTo-Json))
        $saved = $env:TEMP, $env:TMP
        try {
            $env:TEMP = $temp; $env:TMP = $temp
            & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1') -ConfigPath (Join-Path $TestDrive 'config.json') -Demo -ValidateOnly 2>&1 | Out-Null
            $LASTEXITCODE | Should -Be 0
        }
        finally { $env:TEMP = $saved[0]; $env:TMP = $saved[1] }
        @(Get-ChildItem -LiteralPath $temp -Filter 'SmartM365-IBR-*').Count | Should -Be 0
    }
}

Describe 'Names for a screen reader' {
    It 'gives a name to every field, list, table and progress bar of <_>' -ForEach @('UI\SmartM365-IntuneBackupRecovery-GUI.ps1', 'UI\SmartM365-IntuneBackupRecovery-Viewer.ps1', 'UI\SmartM365-IntuneBackupRecovery-Home.ps1', 'UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1') {
        $text = [IO.File]::ReadAllText((Join-Path $script:AppRoot $_))
        $controls = @([regex]::Matches($text, '<(TextBox|PasswordBox|ComboBox|DataGrid|ListBox|TreeView|TabControl|ProgressBar)\s[^>]*x:Name="([^"]+)"[^>]*>'))
        @($controls | Where-Object { $_.Value -notmatch 'AutomationProperties\.Name="[^"]+"' } | ForEach-Object { $_.Groups[2].Value }) | Should -BeNullOrEmpty
        $buttons = @([regex]::Matches($text, '<(Button|CheckBox)\s[^>]*x:Name="([^"]+)"[^>]*>'))
        @($buttons | Where-Object { $_.Value -notmatch '(Content|AutomationProperties\.Name)="[^"]+"' -and $_.Groups[2].Value -notin 'AcceptButton', 'DeclineButton' } | ForEach-Object { $_.Groups[2].Value }) | Should -BeNullOrEmpty
    }
}

Describe 'Keyboard' {
    BeforeAll {
        $script:Stops = @{}
        foreach ($name in 'Home', 'GUI') {
            $folder = Join-Path $TestDrive "keyboard-$name"
            [void][IO.Directory]::CreateDirectory($folder)
            $result = Join-Path $folder 'result.json'
            [IO.File]::WriteAllText((Join-Path $folder 'config.json'), (@{ Paths = @{ LogDirectory = (Join-Path $folder 'logs') } } | ConvertTo-Json))
            $output = & $script:Pwsh -NoProfile -STA -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-KeyboardDriver.ps1') -AppFolder $script:AppRoot -Name $name -ConfigPath (Join-Path $folder 'config.json') -ResultPath $result 2>&1 | Out-String
            $seen = if (Test-Path -LiteralPath $result) { Get-Content -LiteralPath $result -Raw | ConvertFrom-Json -AsHashtable } else { @{ Failure = $output } }
            foreach ($key in $seen.Keys) { if ($key -ne 'Failure') { $script:Stops[$key] = $seen[$key] } }
            $script:Stops["Failure-$name"] = $seen.Failure
        }
    }

    It 'goes through <Place> in reading order with Tab, a table being one stop, and back with Shift+Tab' -ForEach @(
        @{ Place = 'Home'; Expected = 'RestoreButton ViewerButton CompareButton DemoCheck DocumentationLink ReleaseNotesLink TermsOfUseLink' }
        @{ Place = 'Backup'; Expected = 'Tab:Backup SelectAllTypesButton SelectNoTypesButton DomainFilterCombo SelectDomainButton DataGridCell EncryptionCombo IntuneReleaseBox BackupRootBox BrowseBackupRootButton OpenBackupFolderButton' }
        @{ Place = 'Backups'; Expected = 'Tab:Backups RefreshBackupsButton VerifyBackupButton CompareBackupButton LoadBackupButton DataGridCell ExplorerSearchBox ExplorerTypeCombo DataGridCell ShowContentCheck ObjectDetailBox' }
        @{ Place = 'Restore'; Expected = 'Tab:Restore ModeCombo AssignmentModeCombo CopySuffixBox MappingFileBox ClearMappingButton BrowseMappingButton OnlySelectedTypesCheck SkipUnresolvedCheck RestorePackagesCheck TargetIntuneReleaseBox ExportMappingButton ConfirmTenantBox TermsCheck TermsLink Tab:Plan DataGridCell' }
        @{ Place = 'Runs'; Expected = 'Tab:Runs RefreshRunsButton OpenRunReportButton DataGridCell DataGridCell' }
    ) {
        $script:Stops['Failure-Home'] | Should -BeNullOrEmpty
        $script:Stops['Failure-GUI'] | Should -BeNullOrEmpty
        if ($Place -ne 'Home') { $Expected = "TenantCombo RequestWriteCheck ConnectButton $Expected ToggleLogButton ExportLogButton OpenLogFolderButton ClearLogButton" }
        $script:Stops[$Place][0] | Should -Be $Expected
        $script:Stops[$Place][1] | Should -Be $Expected
    }
}

Describe 'Backup and restore window: Windows sign-in' {
    It 'opens the sign-in over the window, then gives the hidden console its first state back' {
        $start = $script:GuiText.IndexOf('function Set-IbrGuiSignInOwner {')
        $function = $script:GuiText.Substring($start, $script:GuiText.IndexOf('function Invoke-IbrGuiConnect {') - $start)
        $driver = Join-Path $TestDrive 'sign-in owner.ps1'
        $result = Join-Path $TestDrive 'sign-in owner.txt'
        [IO.File]::WriteAllText($driver, 'param($Result)' + "`n" + $function + @'
try {
    Add-Type -AssemblyName PresentationFramework
    # GetAncestor with GA_ROOTOWNER is how Microsoft Graph PowerShell finds the parent of the sign-in.
    $native = Add-Type -Namespace IbrTest -Name Owner -PassThru -MemberDefinition '[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow(); [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr window, uint flags); [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr window);'
    $window = [Windows.Window]@{ Width = 200; Height = 100; ShowActivated = $false; ShowInTaskbar = $false; WindowStartupLocation = 'Manual'; Left = -20000 }
    $window.Show()
    $handle = [Windows.Interop.WindowInteropHelper]::new($window).Handle
    $console = $native::GetConsoleWindow()
    $before = $native::GetAncestor($console, 3)
    $attached = Set-IbrGuiSignInOwner -Window $window
    $during = $native::GetAncestor($console, 3)
    Set-IbrGuiSignInOwner
    $after = $native::GetAncestor($console, 3)
    $window.Close()
    $text = "attached=$attached before=$($before -eq $handle) during=$($during -eq $handle) restored=$($after -eq $before) console=$($native::IsWindow($console))"
}
catch { $text = "$_" }
[IO.File]::WriteAllText($Result, $text)
'@)
        $process = Start-Process -FilePath $script:Pwsh -WindowStyle Hidden -PassThru -ArgumentList ('-NoProfile -STA -ExecutionPolicy Bypass -File "{0}" -Result "{1}"' -f $driver, $result)
        $process.WaitForExit(60000) | Should -BeTrue
        Get-Content -LiteralPath $result -Raw | Should -Be 'attached=True before=False during=True restored=True console=True'
    }

    It 'gives the console back after a sign-in, a failure and before the window closes' {
        [regex]::Matches($script:GuiText, '(?m)^\s+(if \(-not \$closeArgs\.Cancel\) \{ )?Set-IbrGuiSignInOwner( \})?\r?$').Count | Should -Be 3
    }
}

Describe 'Backup and restore window: interactive sign-in' {
    BeforeAll {
        Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Core.psm1') -Force
        $tree = [Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1'), [ref]$null, [ref]$null)
        foreach ($name in 'Get-IbrGuiSelectedProfile', 'Update-IbrGuiTenantSelection') {
            . ([scriptblock]::Create($tree.Find({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }, $true).Extent.Text))
        }
        $app = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Certificate'; ClientId = '7c2e9b14-5a3d-4f8e-b6c1-0d9a8e7f6b53'; CertificateThumbprint = ('AB' * 20) }
        $script:State = @{ Config = [pscustomobject]@{ Tenants = [pscustomobject]@{ app = [pscustomobject]$app; source = [pscustomobject]($app + @{ Usage = 'BackupOnly' }); plain = [pscustomobject]@{ TenantId = $app.TenantId; AuthMode = 'Delegated' } } } }
    }
    BeforeEach { $script:Ui = @{ EncryptionCombo = [pscustomobject]@{ SelectedItem = 'Certificate' }; IntuneReleaseBox = [pscustomobject]@{ Text = '2611' }; TargetIntuneReleaseBox = [pscustomobject]@{ Text = '' }; TenantCombo = [pscustomobject]@{ SelectedItem = 'app'; ToolTip = '' }; InteractiveCheck = [pscustomobject]@{ IsChecked = $false; Visibility = '' }; RequestWriteCheck = [pscustomobject]@{ IsChecked = $false; IsEnabled = $true } } }

    It 'offers it only for a profile with an app registration' {
        Update-IbrGuiTenantSelection
        $script:Ui.InteractiveCheck.Visibility | Should -Be 'Visible'
        $script:Ui.RequestWriteCheck.IsEnabled | Should -BeFalse -Because 'the certificate sign-in is read only'
        $script:Ui.InteractiveCheck.IsChecked = $true
        Update-IbrGuiTenantSelection
        $script:Ui.RequestWriteCheck.IsEnabled | Should -BeTrue
        (Get-IbrGuiSelectedProfile).AuthMode | Should -Be 'Delegated'
        $script:Ui.TenantCombo.ToolTip | Should -BeLike '*Delegated sign-in*'
        $script:Ui.TenantCombo.SelectedItem = 'plain'
        Update-IbrGuiTenantSelection
        $script:Ui.InteractiveCheck.Visibility | Should -Be 'Collapsed'
        $script:Ui.InteractiveCheck.IsChecked | Should -BeFalse
    }

    It 'never allows write permissions on a backup-only profile' {
        $script:Ui.TenantCombo.SelectedItem = 'source'
        $script:Ui.InteractiveCheck.IsChecked = $true
        Update-IbrGuiTenantSelection
        $script:Ui.RequestWriteCheck.IsEnabled | Should -BeFalse
    }
}

Describe 'Backup progress window' {
    BeforeAll {
        Add-Type -AssemblyName PresentationFramework
        . (Join-Path $script:AppRoot 'UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1')
        $script:Steps = @('Scope tags', 'Compliance policies', 'Writing the backup', 'Checking the backup')
    }

    It 'names the current step and counts those left' {
        $window = New-IbrGuiProgressWindow
        try {
            Update-IbrGuiProgressWindow -Window $window -Step $script:Steps -Index 1 -Detail 'object 3 of 12' -Objects 7 -Elapsed ([timespan]::FromSeconds(75))
            $window.FindName('StepText').Text | Should -Be 'Step 2 of 4 - 2 steps left'
            $window.FindName('CurrentText').Text | Should -Be 'Compliance policies - object 3 of 12'
            $window.FindName('CountText').Text | Should -Be '7 object(s) saved, 00:01:15 elapsed'
            @($window.FindName('StepsGrid').Items | ForEach-Object State) | Should -Be @('Done', 'Running', 'Waiting', 'Waiting')
            Update-IbrGuiProgressWindow -Window $window -Step $script:Steps -Index 2
            $window.FindName('StepText').Text | Should -Be 'Step 3 of 4 - 1 step left'
            Update-IbrGuiProgressWindow -Window $window -Step $script:Steps -Index 3
            $window.FindName('StepText').Text | Should -Be 'Step 4 of 4 - last step'
            @($window.FindName('StepsGrid').Items | Where-Object State -EQ 'Running').Name | Should -Be 'Checking the backup'
        }
        finally { $window.Close() }
    }
}

Describe 'Backup and restore window: app packages' {
    BeforeAll {
        $tree = [Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1'), [ref]$null, [ref]$null)
        foreach ($name in 'Update-IbrGuiUpload', 'Get-IbrGuiPackageText', 'Get-IbrGuiPlanPackageText', 'Set-IbrGuiStatus', 'Update-IbrGuiEncryptionState', 'Get-IbrGuiPackageStore') {
            . ([scriptblock]::Create($tree.Find({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }, $true).Extent.Text))
        }
    }
    BeforeEach {
        $script:Ui = @{ OperationProgress = [pscustomobject]@{ IsIndeterminate = $true; Value = 0 }; StatusText = [pscustomobject]@{ Text = 'Restore...' } }
        $script:State = @{ Job = @{ Title = 'Restore' } }
        $script:Upload = @{ Name = 'Contoso Tool'; Sent = [int64]0; Total = [int64]0 }
    }

    It 'shows how much of a package is sent, then the waiting bar again' {
        Update-IbrGuiUpload
        $script:Ui.OperationProgress.IsIndeterminate | Should -BeTrue
        $script:Upload.Sent = 25MB; $script:Upload.Total = 100MB
        Update-IbrGuiUpload
        $script:Ui.OperationProgress.IsIndeterminate | Should -BeFalse
        $script:Ui.OperationProgress.Value | Should -Be 25
        $script:Ui.StatusText.Text | Should -Match '^Restore: sending the package of Contoso Tool, 25[.,]0 of 100[.,]0 MB$'
        $script:Upload.Sent = 100MB
        Update-IbrGuiUpload
        $script:Ui.OperationProgress.IsIndeterminate | Should -BeTrue
        $script:Ui.StatusText.Text | Should -Be 'Restore: Intune checks and publishes the package of Contoso Tool'
        $script:Upload.Total = 0
        Update-IbrGuiUpload
        $script:Ui.OperationProgress.IsIndeterminate | Should -BeTrue
    }

    It 'puts the packages box back when an encryption is chosen again' {
        $script:State.PackagesUnchecked = $false
        foreach ($name in 'PasswordPanel', 'CertificatePanel', 'UnencryptedText', 'PackagePanel') { $script:Ui[$name] = [pscustomobject]@{ Visibility = '' } }
        foreach ($name in 'IncludeSecretsCheck', 'IncludePackagesCheck') { $script:Ui[$name] = [pscustomobject]@{ IsEnabled = $true; IsChecked = $false } }
        $script:Ui.EncryptionCombo = [pscustomobject]@{ SelectedItem = 'None' }
        $script:Ui.IncludePackagesCheck.IsChecked = $true
        foreach ($step in @(@('None', $false), @('Certificate', $true), @('None', $false), @('Password', $true))) {
            $script:Ui.EncryptionCombo.SelectedItem = $step[0]
            Update-IbrGuiEncryptionState
            $script:Ui.IncludePackagesCheck.IsChecked | Should -Be $step[1] -Because $step[0]
        }
        $script:Ui.IncludePackagesCheck.IsChecked = $false
        foreach ($kind in 'None', 'Password') { $script:Ui.EncryptionCombo.SelectedItem = $kind; Update-IbrGuiEncryptionState }
        $script:Ui.IncludePackagesCheck.IsChecked | Should -BeFalse -Because 'the user unchecked it'
    }

    It 'reports a wrong package library only when a package is needed' {
        function Get-IbrGuiRoot { param($Name) throw "Paths.$Name is empty." }
        $store = Get-IbrGuiPackageStore
        $store.Path | Should -Be ''
        $store.Problem | Should -Be 'Paths.PackageStore is empty.'
        # The two jobs check the need first; no other job than the backup and the plan reads the library folder directly.
        @([regex]::Matches($script:GuiText, '\$PackageStore\.Problem\) \{ throw')).Count | Should -Be 2
        foreach ($title in 'Verify backup', 'Resume preview') { $script:GuiText | Should -Match "Start-IbrGuiJob -Title '$title' .*\(Get-IbrGuiPackageStore\)\) -Script" }
    }

    It 'names the apps whose package is not saved' {
        Get-IbrGuiPackageText -Package $null | Should -BeNullOrEmpty
        Get-IbrGuiPackageText -Package @([pscustomobject]@{ status = 'Saved'; displayName = 'A' }, [pscustomobject]@{ status = 'Missing'; displayName = 'Contoso VPN' }, [pscustomobject]@{ status = 'NoContent'; displayName = 'C' }) | Should -Be 'App packages: 1 saved, 1 not saved (Missing: Contoso VPN)'
    }

    It 'counts only the packages of the apps the plan creates' {
        $package = [pscustomobject]@{ sizeEncrypted = 3MB }
        Get-IbrGuiPlanPackageText -Plan ([pscustomobject]@{ items = @([pscustomobject]@{ action = 'Assign'; package = $package }, [pscustomobject]@{ action = 'Create' }) }) | Should -BeNullOrEmpty
        Get-IbrGuiPlanPackageText -Plan ([pscustomobject]@{ items = @([pscustomobject]@{ action = 'Create'; package = $package }, [pscustomobject]@{ action = 'Blocked'; package = $package }) }) | Should -Match '^App packages to send 1 \(3[.,]0 MB\)$'
    }
}

Describe 'Backup and restore window: display' {
    It 'shows the object detail through the masking only' {
        $start = $script:GuiText.IndexOf('function Show-IbrGuiExplorerDetail {')
        $detail = $script:GuiText.Substring($start, $script:GuiText.IndexOf('function Invoke-IbrGuiVerifyBackup {') - $start)
        $detail | Should -Match 'Get-IbrGuiDisplayObject'
        $detail | Should -Not -Match '\$envelope\.object'
    }

    It 'hides scripts and custom values again when another object is selected' {
        $script:GuiText | Should -Match 'ShowContentCheck\.IsChecked = \$false; Show-IbrGuiExplorerDetail'
    }

    It 'uses the shared theme and no color of its own for the controls' {
        [regex]::Matches($script:GuiText, '<!--IBR-THEME-->').Count | Should -Be 1
        $script:GuiText | Should -Not -Match '<Style TargetType="(Button|TextBox|ComboBox|CheckBox|TabItem)"'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCpEHO51spvhsCs
# ey5u64nBx12Wqq60+LTtftx2OUeVdqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDrzB91C8dbmNKOONX5Kf+ebIxl3qzbmPtNDOc3YvuBRMA0GCSqG
# SIb3DQEBAQUABIIBgBUGfklf2HJYup2zzCfpwwJzpp2XKE+mP2fafTuqJ9oNB6ih
# tn0s10Ze+dtEnap05yu0rEDn+uSvb6n2XgLn+Uk2IvcGdVnjfSCEX3LER1/Mj7Ha
# dtnxmBpewFOE5xZ6rdZssaJnIlbobErHS3iLyPOTE8jIBrpBVh2Eoiu+mhpEGC/3
# KQNaQ2jgUobtUknt4NB0w6I8OQy7hOeWQAy8ZvIpcW+FTSV6V7kvfiZ0cSOqagq1
# lQwH85aSwlsUHsd1oMXXu4MwFiEmKx64wu2as5jJfZrvbZTKW3ROR9oFt9+MeKGk
# SOon7ztVJPk7YRkvuUSbyn31SAatkkaK1OJZJc1Izn1/4/eh1CuCIwqAnYShOABD
# J8HfNTV0rIAGTBk8Ujc0yva8LmW53XIejm3lxqL+N2czXoQLTcJ5aXXTrZPOsVbh
# KKMwz7g+WSRrOWbZwPpgNtWhlUnZkow8MKAtQ/gXJeiAynhnWRBvQ/YffmJnbKKP
# 70FbUgt8ZsKgFFdyBaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNjAw
# MzdaMC8GCSqGSIb3DQEJBDEiBCCX0EfvrtWkKn/0bCHmrBjrNMuNmo9n0OOtwY/v
# 4CdlbTANBgkqhkiG9w0BAQEFAASCAgAGqkqog/mri5MhmhkzbiXTZFE7d8eBbWmV
# hwytJgg0Ifk3ov4YSjOulxwFX6wDDp5QDiclByYub0ECaneBACS8v/hwtttDSQj2
# +C6dC8WNBRPRznisbXJugOqON3+F6KhbBAGHj7ZUdLgm9KSiCHjERbxhFe6bCEe9
# kALpIHCGuhdL37wJvvZdsH6s9zpULQefhNkD2Nj8X/hKJEONpxQdX5+ts7o/g2tg
# yIwcmlg6BRnu2686BlTTrU3M37vAIKnUhny8jzOf/4jRPc8JEljK9m5y0Xv5Hawq
# lHPwpQt6Igv3/ChErVWt4dPhonONGJ3svlNmQn1LSQcwRnspo53ZUQO0AJq0x8Dk
# VzI/t3yKaYLXqG5ERTpsH7HvD3/Dj8/DGypsabrJT1y0P75S8flAE7FZlZhy34+B
# KK/s2hPd+jGpUm2iZ6tjUtc9SbnlxIbN+2PTlsmNZN6jU0VT5bOBmFop2Di/txDa
# MT8UezkkiGC5FxVbRwlrGYPxk8oKPPir4PgnM24Bvh0bZcFq5nc1soeiOlcQyfkV
# qjnJBq5m5uTOzxTc1YJVRmtgFFZlMrBM6wYx33dLhl+C2Sd9Wu9pkW1kusmrh6NP
# WK3FWgFN6tsKyLKkwgSz+dGPvDyGT8i76WqWfugv0aHKpQhTD62eVax88yHt5u+b
# bFBu9rn/wA==
# SIG # End signature block
