#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for the shared window theme (SmartM365.IntuneBackupRecovery.Gui.Theme.ps1).

.VERSION
    0.4.0
#>

BeforeDiscovery {
    $interactive = 'Button', 'TextBox', 'PasswordBox', 'ComboBox', 'ComboBoxItem', 'CheckBox', 'TabControl', 'TabItem', 'ScrollBar', 'DataGrid', 'DataGridColumnHeader', 'DataGridRow', 'DataGridCell', 'TreeView', 'TreeViewItem', 'ProgressBar', 'ToolTip'
    $named = 'PrimaryButton', 'DangerButton', 'FieldLabel', 'SectionTitle', 'Hint', 'Card', 'GridCheckBox', 'GridCheckBoxEdit', 'GridText', 'AppTitle', 'ErrorText', 'Pill', 'PillSuccess', 'PillWarning', 'PillDanger'
    # Text on background, WCAG AA: 4.5 to 1. Edges and marks of controls: 3 to 1.
    $contrast = @(
        @{ Front = 'Ink'; Back = 'Page'; Least = 4.5 }, @{ Front = 'Ink'; Back = 'AccentSoft'; Least = 4.5 }
        @{ Front = 'Muted'; Back = 'Surface'; Least = 4.5 }, @{ Front = 'Muted'; Back = 'Page'; Least = 4.5 }, @{ Front = 'Muted'; Back = 'SurfaceAlt'; Least = 4.5 }, @{ Front = 'Muted'; Back = 'Hover'; Least = 4.5 }
        @{ Front = 'OnAccent'; Back = 'Accent'; Least = 4.5 }, @{ Front = 'OnAccent'; Back = 'AccentHover'; Least = 4.5 }, @{ Front = 'OnAccent'; Back = 'AccentPressed'; Least = 4.5 }
        @{ Front = 'OnAccent'; Back = 'Danger'; Least = 4.5 }, @{ Front = 'OnAccent'; Back = 'DangerHover'; Least = 4.5 }, @{ Front = 'OnAccent'; Back = 'DangerPressed'; Least = 4.5 }
        @{ Front = 'AccentText'; Back = 'AccentSoft'; Least = 4.5 }, @{ Front = 'Danger'; Back = 'Surface'; Least = 4.5 }, @{ Front = 'Danger'; Back = 'DangerSoft'; Least = 4.5 }
        @{ Front = 'SuccessText'; Back = 'SuccessSoft'; Least = 4.5 }, @{ Front = 'WarningText'; Back = 'WarningSoft'; Least = 4.5 }, @{ Front = 'DisabledText'; Back = 'Disabled'; Least = 4.3 }
        @{ Front = 'FieldBorder'; Back = 'Surface'; Least = 3 }, @{ Front = 'Accent'; Back = 'Page'; Least = 3 }, @{ Front = 'Accent'; Back = 'AccentSoft'; Least = 3 }
    )
}

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    $script:ThemePath = Join-Path $script:AppRoot 'UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1'
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    . $script:ThemePath
    $script:Head = '<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml">'
    $script:Window = New-IbrGuiThemedWindow -Xaml ($script:Head + '<Window.Resources><!--IBR-THEME--></Window.Resources><TabControl><TabItem Header="One"><TextBlock x:Name="Inside" Text="content"/></TabItem></TabControl></Window>')
    function Get-ThemeLuminance {
        param([Windows.Media.Color]$Color)
        $parts = foreach ($value in $Color.R, $Color.G, $Color.B) { $c = $value / 255; if ($c -le 0.03928) { $c / 12.92 } else { [math]::Pow(($c + 0.055) / 1.055, 2.4) } }
        return 0.2126 * $parts[0] + 0.7152 * $parts[1] + 0.0722 * $parts[2]
    }
    function Get-ThemeType {
        param([string]$Name)
        foreach ($space in 'System.Windows.Controls', 'System.Windows.Controls.Primitives') { $type = [Windows.Window].Assembly.GetType("$space.$Name"); if ($type) { return $type } }
    }
}

AfterAll { if ($script:Window) { $script:Window.Close() } }

Describe 'Shared theme: content' {
    It 'styles <_> for every window' -ForEach $interactive {
        $style = $script:Window.FindResource((Get-ThemeType $_))
        $style | Should -BeOfType ([Windows.Style])
        $style.IsSealed -or $style.Setters.Count -gt 0 | Should -BeTrue
    }

    It 'has the named style <_>' -ForEach $named {
        $script:Window.FindResource($_) | Should -BeOfType ([Windows.Style])
    }

    It 'keeps <Front> readable on <Back> (at least <Least> to 1)' -ForEach $contrast {
        $one = Get-ThemeLuminance $script:Window.FindResource("Ibr.$Front").Color
        $two = Get-ThemeLuminance $script:Window.FindResource("Ibr.$Back").Color
        ([math]::Max($one, $two) + 0.05) / ([math]::Min($one, $two) + 0.05) | Should -BeGreaterOrEqual $Least
    }

    It 'gives <_> a visible keyboard focus' -ForEach @('Button', 'CheckBox', 'TabItem', 'TextBox', 'PasswordBox', 'ComboBox', 'DataGridCell', 'TreeViewItem') {
        $style = $script:Window.FindResource((Get-ThemeType $_))
        $value = { param($name) ($style.Setters | Where-Object { $_.Property.Name -eq $name } | Select-Object -Last 1).Value }
        if ($null -eq (& $value 'FocusVisualStyle')) {
            @((& $value 'Template').Triggers | Where-Object { $_.Property.Name -in 'IsKeyboardFocused', 'IsKeyboardFocusWithin' }).Count | Should -BeGreaterThan 0
        }
    }

    It 'does not pass the tab title look to the tab content' {
        $script:Window.FindName('Inside').FontWeight | Should -Be ([Windows.FontWeights]::Normal)
        $script:Window.FindName('Inside').Foreground.Color | Should -Not -Be $script:Window.FindResource('Ibr.Muted').Color
    }
}

Describe 'Shared theme: loading' {
    It 'refuses a window with <Name>' -ForEach @(@{ Name = 'no marker'; Text = '' }, @{ Name = 'two markers'; Text = '<!--IBR-THEME--><!--IBR-THEME-->' }) {
        { New-IbrGuiThemedWindow -Xaml ($script:Head + "<Window.Resources>$Text</Window.Resources></Window>") } | Should -Throw '*theme marker once*'
    }

    It 'only defines display functions, with no Graph, engine, file or process call' {
        $errors = $null
        $ast = [Management.Automation.Language.Parser]::ParseFile($script:ThemePath, [ref]$null, [ref]$errors)
        $errors | Should -BeNullOrEmpty
        $commands = @($ast.FindAll({ $args[0] -is [Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Sort-Object -Unique)
        $commands | Should -Be @('Add-Type', 'Move-IbrGuiGridFocus', 'New-IbrGuiMessageWindow', 'New-IbrGuiThemedWindow', 'Switch-IbrGuiCheckCell')
    }
}

Describe 'Shared theme: field errors and messages' {
    It 'keeps the width of the table columns and shows cut texts in full in a tooltip' {
        $window = New-IbrGuiThemedWindow -Xaml ($script:Head + '<Window.Resources><!--IBR-THEME--></Window.Resources><DataGrid x:Name="G"><DataGrid.Columns><DataGridCheckBoxColumn Width="38"/><DataGridTextColumn Width="100"/><DataGridTextColumn Width="*" MinWidth="160"/></DataGrid.Columns></DataGrid></Window>')
        try {
            $grid = $window.FindName('G')
            Initialize-IbrGuiGrid -Grid $grid
            @($grid.Columns | ForEach-Object MinWidth) | Should -Be @(38, 100, 160)
            $grid.Columns[1].ElementStyle | Should -Be $window.FindResource('GridText')
        }
        finally { $window.Close() }
    }

    It 'changes a check box on the first click, leaves the other cells alone, and lets Tab leave the table' {
        $window = New-IbrGuiThemedWindow -Xaml ($script:Head + '<Window.Resources><!--IBR-THEME--></Window.Resources><StackPanel><DataGrid x:Name="G"><DataGrid.Columns><DataGridCheckBoxColumn Binding="{Binding Selected}" Width="38"/><DataGridTextColumn Binding="{Binding Name}" Width="100"/><DataGridCheckBoxColumn Binding="{Binding Fixed}" IsReadOnly="True" Width="38"/></DataGrid.Columns></DataGrid><Button Content="After"/></StackPanel></Window>')
        $window.ShowActivated = $false
        $window.WindowStartupLocation = 'Manual'
        $window.Left = -20000
        try {
            $grid = $window.FindName('G')
            $table = [Data.DataTable]::new()
            foreach ($name in 'Selected', 'Fixed') { [void]$table.Columns.Add($name, [bool]) }
            [void]$table.Columns.Add('Name', [string])
            foreach ($name in 'a', 'b') { [void]$table.Rows.Add($true, $true, $name) }
            $grid.ItemsSource = $table.DefaultView
            $window.Show()
            $window.UpdateLayout()
            $line = $grid.ItemContainerGenerator.ContainerFromIndex(1)
            $grid.SelectedIndex = 0
            foreach ($column in 1, 2) {
                Switch-IbrGuiCheckCell -Grid $grid -Element ([Windows.Media.VisualTreeHelper]::GetParent($grid.Columns[$column].GetCellContent($line))) | Should -BeFalse
                $grid.SelectedIndex | Should -Be 0
            }
            Switch-IbrGuiCheckCell -Grid $grid -Element $grid.Columns[0].GetCellContent($line) | Should -BeTrue
            $grid.SelectedIndex | Should -Be 1
            $table.Rows[1].Selected | Should -BeFalse
            $table.Rows[0].Selected | Should -BeTrue
            $table.Rows[1].Fixed | Should -BeTrue

            # Through the events of the table, as with the mouse and the keyboard.
            Initialize-IbrGuiGrid -Grid $grid
            $cell = $grid.Columns[0].GetCellContent($grid.ItemContainerGenerator.ContainerFromIndex(0)).Parent
            $click = [Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, 0, 'Left')
            $click.RoutedEvent = [Windows.UIElement]::PreviewMouseLeftButtonDownEvent
            $click.Source = $cell
            $grid.RaiseEvent($click)
            $click.Handled | Should -BeTrue
            $table.Rows[0].Selected | Should -BeFalse
            $cell.IsKeyboardFocusWithin | Should -BeTrue
            $tab = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, [Windows.PresentationSource]::FromVisual($grid), 0, 'Tab')
            $tab.RoutedEvent = [Windows.UIElement]::PreviewKeyDownEvent
            $grid.RaiseEvent($tab)
            $tab.Handled | Should -BeTrue
            $grid.IsKeyboardFocusWithin | Should -BeFalse
        }
        finally { $window.Close() }
    }

    It 'keeps the text color of a selected line, whatever has the focus' {
        $window = New-IbrGuiThemedWindow -Xaml '<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"><Window.Resources><!--IBR-THEME--></Window.Resources><Grid/></Window>'
        $cell = [Windows.Controls.DataGridCell]::new()
        $window.Content.Children.Add($cell) | Out-Null
        $cell.IsSelected = $true
        [Windows.DependencyPropertyHelper]::GetValueSource($cell, [Windows.Controls.Control]::ForegroundProperty).BaseValueSource | Should -Be 'Style'
        [string]$cell.Foreground | Should -Be ([string]$window.FindResource('Ibr.Ink'))
    }

    It 'gives a dialog the icon of its owner' {
        $owner = [Windows.Window]::new()
        $owner.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri](Join-Path (Split-Path $script:ThemePath) 'WorkplaceCloudHub.ico'))
        $owner.ShowActivated = $false
        $owner.WindowStartupLocation = 'Manual'
        $owner.Left = -20000
        $owner.Show()
        try { [object]::ReferenceEquals((New-IbrGuiPasswordWindow -FileName 'a.ibrenc' -Owner $owner).Icon, $owner.Icon) | Should -BeTrue }
        finally { $owner.Close() }
    }

    It 'asks the backup password in a hidden field only' {
        $window = New-IbrGuiPasswordWindow -FileName 'demo.ibrenc'
        try {
            $window.FindName('PasswordInput') | Should -BeOfType ([Windows.Controls.PasswordBox])
            $window.FindName('PromptText').Text | Should -Be 'Password of demo.ibrenc'
            $window.FindName('AcceptButton').IsDefault | Should -BeTrue
            $window.FindName('CancelButton').IsCancel | Should -BeTrue
        }
        finally { $window.Close() }
    }

    It 'marks a field in error and clears it' {
        $box = [Windows.Controls.TextBox]::new()
        Set-IbrGuiFieldError -Control $box -Message 'Wrong id'
        $box.Tag | Should -Be 'Error'
        $box.ToolTip | Should -Be 'Wrong id'
        [Windows.Automation.AutomationProperties]::GetHelpText($box) | Should -Be 'Wrong id'
        Set-IbrGuiFieldError -Control $box
        $box.Tag | Should -BeNullOrEmpty
        $box.ToolTip | Should -BeNullOrEmpty
    }

    It 'asks Yes or No with Yes as default and No on Escape' {
        $message = New-IbrGuiMessageWindow -Text 'Line <1> & "2"' -Title 'T' -Icon Warning -Buttons YesNo
        try {
            $message.FindName('MessageText').Text | Should -Be 'Line <1> & "2"'
            $message.FindName('AcceptButton').IsDefault | Should -BeTrue
            $message.FindName('AcceptButton').IsCancel | Should -BeFalse
            $message.FindName('DeclineButton').IsCancel | Should -BeTrue
        }
        finally { $message.Close() }
    }

    It 'returns <Expected> when <Button> is clicked (<Buttons>)' -ForEach @(
        @{ Buttons = 'YesNo'; Button = 'AcceptButton'; Expected = 'Yes' }
        @{ Buttons = 'YesNo'; Button = 'DeclineButton'; Expected = 'No' }
        @{ Buttons = 'YesNo'; Button = ''; Expected = 'No' }
        @{ Buttons = 'OK'; Button = 'AcceptButton'; Expected = 'OK' }
    ) {
        Mock New-IbrGuiMessageWindow {
            $created = & $script:RealMessageWindow @PesterBoundParameters
            $created.ShowActivated = $false; $created.WindowStartupLocation = 'Manual'; $created.Left = -20000
            $script:Target = if ($script:Pick) { $created.FindName($script:Pick) } else { $null }
            $script:Shown = $created
            $created.Add_ContentRendered({
                    if ($script:Target) {
                        $peer = [Windows.Automation.Peers.ButtonAutomationPeer]::new($script:Target)
                        $peer.GetPattern([Windows.Automation.Peers.PatternInterface]::Invoke).Invoke()
                    }
                    else { $script:Shown.Close() }
                })
            return $created
        }
        $script:Pick = $Button
        Show-IbrGuiMessageWindow -Text 'Question' -Buttons $Buttons | Should -Be $Expected
    }

    BeforeAll { $script:RealMessageWindow = ${function:New-IbrGuiMessageWindow} }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBV2F7hDPsD3QXc
# 52cpRRbCMrZ1Cz+5682g8aJ2KGYfQqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIPOSoQUemxDKqrTDGgDyERpFo9kFfj9VouXIKOYUIle8MA0GCSqG
# SIb3DQEBAQUABIIBgGv/j2pMUrorh3wBuPBfTyD5E1Guwhu50AVzesqHAaSda6w+
# H1CO8BxPWnTW12meHv6tud7SORRpgM5MQCTU2vLUI5cY0d1kCwRBMzasE3mY2zxR
# XHXOWKkkEStRz4YJf5U6QYcFZGb5EAG8rog/8UHTW+7bJ8ty/abWWRakxVBWHs10
# tyQYb2hVYwArMVWNT/Y2TpK+j8pW/8VBdxfqwAjueBqBMlg0DKqTKQvyfaY/vDZO
# KlKDHFDFzTpiO41d3YvnemB5c2vSk/Y5lQgGm+bAY62QgMt1LAvCdzIlPKVOnmvi
# YYIQPYP1ofgbuVWCeEcCAj1SHVamx0a8hyixSOVAeCmh5eZCx25iSPL+Pdijk60k
# DVZ5d24li+5bL4aRP1zEmE0dps9V5CveLkrV9ac4WeIJ7/YigBuPWPBmlZgKoQmo
# Wz492HrFB9bMig0LnrdL9n7FCPiDBRFZjOvOosFK65oszKL2VFRxE9yql5FLAbXy
# oVXIthGuCa/ni7RND6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQyMDQ5
# MDBaMC8GCSqGSIb3DQEJBDEiBCDv9eJd8XoP1du7vc93Sn/oLyTFKsd/l0RWr43p
# 9aqngjANBgkqhkiG9w0BAQEFAASCAgAQz4NV0UWk8s8HM7Cv5W+8Fozwy+RR7QwN
# pkhnUmKNgJ1WcGlSaNm68M3vKayBjLDKZE1X5a7tfdZSQgjla7tSyvh+Bv60d8Yo
# vXY6u9mEUiDjflFDbr748vsGVoOAfxsnnXyv2q6I+QgeKaroJ+TlRvEItvbrj0T0
# 4WNsYKd3m6xVRJfP0WIHcmh3gDfRAFaezCy7H3qjqvKv0rgL9TrDdNRo3xBQ6GLQ
# M9o1r2t3EB0YE34gWRe5XHht3YIt2EIZqDqR9xlMyNxRdN/9E/XoI6FxBlM2cRvn
# RIJ6LriyrMgOsPUYlTjteQ0glvm2viFt0jTCekSwqS+LTq5HwoSANf/q2kXYhmns
# sg3iNriMZ/GcyygdudCKuVP8E8M21Sf1MQJEMbgZBCfuNd8mFph1rzf/7ZcX9ooa
# TdWKBIv5sLVKfCqKl3X/pQIWt/Sk8zT19X8O2Mz8GXnhX2r4nio4zriVuI5Uxu/i
# 8zSnLszRodPJZmKB2eIa97MQGOxXvKjXfQp7qR7JbZSh6nUfjC6K/cbEnZG9llJs
# b2yYSpKr1SBufBWxPsYb00xdo7n6ldavw/E9Zby2LsuasibOsFp2DTgImdzVMzoE
# 4pYo6FuZzf9j7xiEgjVJfqp673MqQ5NQmiKz15WLRUDOjJrokR+WnTicQipDCh2E
# vEc7lCKsaA==
# SIG # End signature block
