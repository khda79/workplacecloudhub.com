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
    $script:ThemePath = Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Gui.Theme.ps1'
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
