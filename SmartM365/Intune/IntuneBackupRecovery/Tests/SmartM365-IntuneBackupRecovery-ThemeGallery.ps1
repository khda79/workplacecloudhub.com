#Requires -Version 7.5
<#
.SYNOPSIS
    Renders every themed control in every state to PNG files (fictional text, offline).

.DESCRIPTION
    Builds a window with the shared theme, sets the hover, pressed and focus states through the
    WPF read-only properties, and saves the pictures at 100, 125 and 150 %. Loads no engine module.

.VERSION
    1.1.0

.EXAMPLE
    pwsh -NoProfile -STA -File .\Tests\SmartM365-IntuneBackupRecovery-ThemeGallery.ps1 -CaptureFolder C:\Temp\Theme
#>
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$CaptureFolder)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
. (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1')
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBlu7/Mz4iS/BFh
# TcjeiQOgY06msefvUnmq4Ulhubd62aCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIHYNzFctARdf0IJM706iZPw/Bo811LJu4QR85xYuL7EMMA0GCSqG
# SIb3DQEBAQUABIIBgDh/Di0d+nbl4c9UomCDtO8c8b6ja1l/D8n09TrIOCpt2XSm
# UBscJbox7AnYJA4F0CwnA9I0wabxLtMzS9Vs2e6+r/MEEaU/or36Dd3ACAzF1SmK
# AqBTjdPWoEHi9MWYUWYHdrReLZsVLa6tIp95TsDdytQf+A4DW+yCxX01Zo+Q9JPH
# FvG+HFCYxyyfXn9PbXjw9wyFIEOvZS8OQDM4teitP9FiLF3B8DSiBBZhtQPXVMCR
# 4Q2+uli4Y91aBr97iuXLTekY0KHPDqyfrO4U5goUAul7zJyMXTAsf2TwKJyXwHj4
# gqxd645QOIwy5RJX5DxAeARwljzglUR3IAE3zuAhNhfQLvuy6+KbqwQzeszBhE5V
# EytwhuI6apuzV3Ppl6l+FVoJXRYi7F6v3W972McP97c+zDNeVja+odz67uuLMnop
# c7kFxWmU80JEUNQPiGCmxmoChDXm0RVcfRyXZmm9AqPz5ZUhAogCzJk2lVFkg+ys
# xsktKdq1HCtGnHqVF6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQyMDQ5
# MDBaMC8GCSqGSIb3DQEJBDEiBCAcqdX0n2tQgUWOarOK52yi9UhJNtDwUJ7TkD4i
# Ik/esjANBgkqhkiG9w0BAQEFAASCAgATpPhkKfThF+Ds1RvGUhuFX6mAJLp3mbpt
# yN83qadDOW9qgw4fhrQxxGeyHUng8Sr5unxVf6hfw/u55PCE4ByFZAW4PXxPhOfR
# Sp319JTO9CrT+KFvHifxdheL5NE3F2CbMuEJSWZejCGeyCJMuQS2G2U8+vD8vssd
# vM5L6Qd5KWWGdZmnlbkmJAUw2wXHfAULDCeZ6vR05SKSg6k07+XwWXGq3MxNuRjN
# 0t6fj+/kvLEqKNDtfFFrDPTjd9uvkuMeaOCrb0qKLk0YuwXmw0gl5hkRPH7Vlnr9
# paf59dHNwERBY0NCgt7+CpqJg3X7rZ3fVpeKhL06WosYhdp1guC7sqvCsjvtmwAD
# rcvZ3rnPubrKOAu5yS2A2zO7zFEdc8sIk+PHjDV+0dOPNeTfmsIW/Ps+JMeCr4wk
# Dw5AZIk/dRAKXBr8c/0ZYheWx9bVsJsIT6aHuVIFFVnnEt+HAhZ26iwKZBuSP7e8
# B4PJWiMBjlhxyUlb0fZKi+8holBZMoD1axRZHiY5nwAnP8//AGzKeChGGnPnN+cq
# 08o3Biji+Unsyplhkr/e1YLsNs/cs242gGMPP9c9z70WLn9VwzrAH3zQqP/4KjOI
# fharxb4KbGeqvxBTYEKh4EixgofNoJCSwjb5zrj1jBZxKE+jcwO7wUaZjD2z1JHw
# c2Wt3Zn1tw==
# SIG # End signature block
