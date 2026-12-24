#Requires -Version 7.5
<#
.SYNOPSIS
    Renders every themed control in every state to PNG files (fictional text, offline).

.DESCRIPTION
    Builds a window with the shared theme, sets the hover, pressed and focus states through the
    WPF read-only properties, and saves the pictures at 100, 125 and 150 %. Loads no engine module.

.VERSION
    0.4.0

.EXAMPLE
    pwsh -NoProfile -STA -File .\Tests\SmartM365-IntuneBackupRecovery-ThemeGallery.ps1 -CaptureFolder C:\Temp\Theme
#>
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$CaptureFolder)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
. (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'SmartM365.IntuneBackupRecovery.Gui.Theme.ps1')
[void][IO.Directory]::CreateDirectory($CaptureFolder)

$states = 'Normal', 'Hover', 'Pressed', 'Focus', 'Disabled', 'Error'
$controls = [ordered]@{
    'Button'         = '<Button Content="Browse..." {0}/>'
    'Primary button' = '<Button Content="Start backup" Style="{StaticResource PrimaryButton}" {0}/>'
    'Danger button'  = '<Button Content="Run restore" Style="{StaticResource DangerButton}" {0}/>'
    'Text box'       = '<TextBox Text="Contoso" Width="130" HorizontalAlignment="Left" {0}/>'
    'Password'       = '<PasswordBox Width="130" HorizontalAlignment="Left" {0}/>'
    'List'           = '<ComboBox Width="130" HorizontalAlignment="Left" SelectedIndex="0" {0}><ComboBoxItem>MissingOnly</ComboBoxItem></ComboBox>'
    'Check box'      = '<CheckBox Content="Include" IsChecked="True" {0}/>'
    'Check box off'  = '<CheckBox Content="Include" {0}/>'
}
$rows = [Text.StringBuilder]::new()
$index = 0
foreach ($control in $controls.GetEnumerator()) {
    [void]$rows.Append("<TextBlock Grid.Row='$($index + 1)' Text='$($control.Key)' Style='{StaticResource FieldLabel}'/>")
    foreach ($state in $states) {
        $attribute = "x:Name='C${index}_$state' Margin='0,8,14,8'" + $(if ($state -eq 'Disabled') { " IsEnabled='False'" } elseif ($state -eq 'Error') { " Tag='Error'" } else { '' })
        if ($state -eq 'Error' -and $control.Key -like '*button*') { continue }
        if ($state -eq 'Pressed' -and $control.Key -notlike '*button*') { continue }
        [void]$rows.Append("<Grid Grid.Row='$($index + 1)' Grid.Column='$([array]::IndexOf($states, $state) + 1)' HorizontalAlignment='Left'>" + $control.Value.Replace('{0}', $attribute) + '</Grid>')
    }
    $index++
}
$heads = -join (0..5 | ForEach-Object { "<TextBlock Grid.Column='$($_ + 1)' Text='$($states[$_])' FontWeight='SemiBold'/>" })
$tabs = @'
<TabControl Grid.Row="1" Margin="0,8,0,10" Height="250">
  <TabItem Header="Backup" x:Name="TabNormal"/><TabItem Header="Backups" x:Name="TabHover"/>
  <TabItem Header="Restore" IsSelected="True" x:Name="TabFocus">
    <DataGrid x:Name="Sample" Height="195"><DataGrid.Columns>
      <DataGridCheckBoxColumn Header="" Binding="{Binding On}" Width="40" ElementStyle="{StaticResource GridCheckBox}" EditingElementStyle="{StaticResource GridCheckBoxEdit}"/>
      <DataGridTextColumn Header="Type" Binding="{Binding Type}" Width="220" SortDirection="Ascending"/>
      <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="260" SortDirection="Descending"/>
      <DataGridTextColumn Header="Reasons and limitations" Binding="{Binding Note}" Width="600"/>
    </DataGrid.Columns></DataGrid>
  </TabItem>
  <TabItem Header="Runs" IsEnabled="False"/>
</TabControl>
'@
$bottom = @'
<Grid Grid.Row="2"><Grid.ColumnDefinitions><ColumnDefinition Width="230"/><ColumnDefinition/></Grid.ColumnDefinitions>
  <Border Style="{StaticResource Card}" Margin="0,0,10,0"><TreeView>
    <TreeViewItem Header="Devices" IsExpanded="True"><TreeViewItem Header="Configuration" IsSelected="True"/><TreeViewItem x:Name="TreeFocus" Header="Compliance"/><TreeViewItem Header="Enrollment" IsEnabled="False"/></TreeViewItem>
    <TreeViewItem Header="Apps"><TreeViewItem Header="All apps"/></TreeViewItem></TreeView></Border>
  <Border Grid.Column="1" Style="{StaticResource Card}" Margin="0"><StackPanel>
    <TextBlock Text="Section title" Style="{StaticResource SectionTitle}"/>
    <TextBlock Text="Hint text in the muted color, wrapped on several lines when the window is narrow." Style="{StaticResource Hint}"/>
    <WrapPanel Margin="0,0,0,8"><Border Style="{StaticResource Pill}"><TextBlock Text="Encrypted"/></Border><Border Style="{StaticResource PillSuccess}"><TextBlock Text="Test"/></Border><Border Style="{StaticResource PillWarning}"><TextBlock Text="Production"/></Border><Border Style="{StaticResource PillDanger}"><TextBlock Text="Damaged"/></Border></WrapPanel>
    <ProgressBar Value="40" Margin="0,0,0,8"/>
    <TextBox Height="62" IsReadOnly="True" FontFamily="Consolas" FontSize="12" VerticalContentAlignment="Top" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Text="Log line 1&#10;Log line 2&#10;Log line 3&#10;Log line 4&#10;Log line 5"/>
    <TextBlock Text="The tenant id does not match." Style="{StaticResource ErrorText}"/>
  </StackPanel></Border></Grid>
'@
$columns = '<ColumnDefinition Width="110"/>' + ('<ColumnDefinition Width="Auto" MinWidth="130"/>' * 6)
$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
 Width="1060" SizeToContent="Height" Foreground="#1F2937" ShowActivated="False" ShowInTaskbar="False" WindowStartupLocation="Manual" Left="-20000" Top="0" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
 <Window.Resources><!--IBR-THEME--></Window.Resources>
 <Grid Background="{StaticResource Ibr.Page}"><Grid Margin="16"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
 <Border Style="{StaticResource Card}"><Grid><Grid.ColumnDefinitions>$columns</Grid.ColumnDefinitions><Grid.RowDefinitions>$('<RowDefinition Height="Auto"/>' * ($index + 1))</Grid.RowDefinitions>$heads $rows</Grid></Border>
 $tabs $bottom</Grid></Grid></Window>
"@

function Set-GalleryState {
    param([Windows.DependencyObject]$Target, [Type]$Owner, [string]$Name)
    $key = $Owner.GetField($Name + 'PropertyKey', [Reflection.BindingFlags]'Static,NonPublic,Public').GetValue($null)
    $Target.SetValue([Windows.DependencyPropertyKey]$key, $true)
}

function Save-GalleryPicture {
    param([Windows.FrameworkElement]$Visual, [string]$Name, [int[]]$Scale = @(100, 125, 150))
    foreach ($percent in $Scale) {
        $factor = $percent / 100
        $bitmap = [Windows.Media.Imaging.RenderTargetBitmap]::new([int][math]::Ceiling(($Visual.ActualWidth + $Visual.Margin.Left + $Visual.Margin.Right) * $factor), [int][math]::Ceiling(($Visual.ActualHeight + $Visual.Margin.Top + $Visual.Margin.Bottom) * $factor), 96 * $factor, 96 * $factor, [Windows.Media.PixelFormats]::Pbgra32)
        $bitmap.Render($Visual)
        $encoder = [Windows.Media.Imaging.PngBitmapEncoder]::new()
        $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
        $stream = [IO.File]::Create((Join-Path $CaptureFolder ('{0}-{1}.png' -f $Name, $percent)))
        try { $encoder.Save($stream) } finally { $stream.Dispose() }
    }
}

function Wait-GalleryLayout {
    param([Windows.Window]$Window)
    $Window.UpdateLayout()
    $Window.Dispatcher.Invoke([action] {}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
}

$window = New-IbrGuiThemedWindow -Xaml $xaml
$items = foreach ($number in 1..14) { [pscustomobject]@{ On = ($number % 2 -eq 0); Type = 'Device configuration'; Name = "Contoso profile $number"; Note = $(if ($number -eq 2) { 'Secret value not in the backup: preSharedKey' } else { '' }) } }
$sample = $window.FindName('Sample')
$sample.ItemsSource = @($items)
$sample.SelectedIndex = 1
$window.Show()
try {
    Wait-GalleryLayout $window
    foreach ($row in 0..($index - 1)) {
        $password = $window.FindName("C${row}_Normal")
        if ($password -is [Windows.Controls.PasswordBox]) { foreach ($state in $states) { $box = $window.FindName("C${row}_$state"); if ($box) { $box.Password = 'demo' } } }
        Set-GalleryState -Target $window.FindName("C${row}_Hover") -Owner ([Windows.UIElement]) -Name 'IsMouseOver'
        $pressed = $window.FindName("C${row}_Pressed")
        if ($pressed) { Set-GalleryState -Target $pressed -Owner ([Windows.Controls.Primitives.ButtonBase]) -Name 'IsPressed' }
        $focus = $window.FindName("C${row}_Focus")
        if ($focus.FocusVisualStyle) {
            # WPF draws this style over the control when the keyboard gives it the focus.
            $ring = [Windows.Controls.Control]::new()
            $ring.Style = $focus.FocusVisualStyle; $ring.Margin = $focus.Margin; $ring.IsHitTestVisible = $false
            [void]$focus.Parent.Children.Add($ring)
        }
        elseif ($focus -is [Windows.Controls.ComboBox]) { Set-GalleryState -Target $focus -Owner ([Windows.UIElement]) -Name 'IsKeyboardFocusWithin' }
        else { Set-GalleryState -Target $focus -Owner ([Windows.UIElement]) -Name 'IsKeyboardFocused' }
    }
    Set-GalleryState -Target $window.FindName('TabHover') -Owner ([Windows.UIElement]) -Name 'IsMouseOver'
    Set-GalleryState -Target $window.FindName('TreeFocus') -Owner ([Windows.UIElement]) -Name 'IsKeyboardFocused'
    Wait-GalleryLayout $window
    Save-GalleryPicture -Visual $window.Content -Name 'controls'

    $combo = $window.FindName('C5_Normal')
    foreach ($value in 'MissingAndUpdate', 'Copy', 'AssignmentsOnly') { [void]$combo.Items.Add($value) }
    $combo.IsDropDownOpen = $true
    Wait-GalleryLayout $window
    Save-GalleryPicture -Visual $combo.Template.FindName('PART_Popup', $combo).Child -Name 'list-open' -Scale 150
    $combo.IsDropDownOpen = $false
}
finally { $window.Close() }

foreach ($case in @(
        @{ Icon = 'Information'; Buttons = 'OK'; Text = 'The mapping file was saved.' }
        @{ Icon = 'Warning'; Buttons = 'YesNo'; Text = "Restore 22 object(s) to the tenant Demo-Fabrikam?`n`nThis writes to the tenant." }
        @{ Icon = 'Error'; Buttons = 'OK'; Text = 'The backup is damaged and cannot be opened.' })) {
    $message = New-IbrGuiMessageWindow -Title 'Smart Intune Backup & Recovery' @case
    $message.ShowActivated = $false; $message.WindowStartupLocation = 'Manual'; $message.Left = -20000
    $message.Show()
    try { Wait-GalleryLayout $message; Save-GalleryPicture -Visual $message.Content -Name ('message-' + $case.Icon.ToLowerInvariant()) }
    finally { $message.Close() }
}
'Pictures: {0}' -f @(Get-ChildItem -LiteralPath $CaptureFolder -Filter '*.png').Count
