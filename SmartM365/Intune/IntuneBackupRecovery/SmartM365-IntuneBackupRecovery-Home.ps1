#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - home window (WPF).

.DESCRIPTION
    Presents the two tools and opens them: "Backup and restore" and "Backup viewer". Each one runs in
    its own PowerShell process, so closing this window never stops a backup or a restore.

    This window has no backup or restore logic. It loads neither the engine nor Microsoft Graph,
    reads no configuration and writes no file. -Demo and -ConfigPath are passed to the opened tool.

    -Demo starts with the demonstration mode (fictional data) selected.
    -ValidateOnly builds the window without showing it and exits.
    -SmokeTest shows the window, opens both tools with -SmokeTest, waits for them and closes. Exit
    code 0 when both tools opened and ended without an error.
    -CaptureFolder (with -SmokeTest) saves a PNG of the window after the main steps.
    -CaptureWidth, -CaptureHeight and -CaptureScale choose the window size and the scale (percent)
    of these pictures.

.VERSION
    0.4.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com

.EXAMPLE
    pwsh -NoProfile -STA -File .\SmartM365-IntuneBackupRecovery-Home.ps1

.EXAMPLE
    pwsh -NoProfile -STA -File .\SmartM365-IntuneBackupRecovery-Home.ps1 -Demo
#>
[CmdletBinding()]
param(
    [string]$ConfigPath = '',
    [switch]$Demo,
    [switch]$ValidateOnly,
    [switch]$SmokeTest,
    [string]$CaptureFolder = '',
    [int]$CaptureWidth = 0,
    [int]$CaptureHeight = 0,
    [ValidateRange(100, 300)][int]$CaptureScale = 100
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$script:AppRoot = $PSScriptRoot
$script:Title = 'Smart Intune Backup & Recovery'
$script:VersionText = '0.4.0 Preview'

if (-not $ValidateOnly -and [Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA) {
    # WPF requires STA: relaunch this script in an STA PowerShell process with the same arguments.
    $quote = { param($value) '"' + ([string]$value).Replace('"', '\"') + '"' }
    $arguments = '-NoProfile -STA -ExecutionPolicy Bypass -File {0}' -f (& $quote $PSCommandPath)
    if ($ConfigPath) { $arguments += ' -ConfigPath ' + (& $quote $ConfigPath) }
    if ($Demo) { $arguments += ' -Demo' }
    if ($SmokeTest) { $arguments += ' -SmokeTest' }
    if ($CaptureFolder) { $arguments += ' -CaptureFolder ' + (& $quote $CaptureFolder) + (' -CaptureWidth {0} -CaptureHeight {1} -CaptureScale {2}' -f $CaptureWidth, $CaptureHeight, $CaptureScale) }
    $process = Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $arguments -PassThru -Wait:$SmokeTest
    if ($SmokeTest) { exit $process.ExitCode }
    return
}

$sharedFile = 'SmartM365.IntuneBackupRecovery.Gui.Theme.ps1'
try { . (Join-Path $script:AppRoot $sharedFile) }
catch {
    $message = "The file '{0}' is missing or damaged. Copy the complete application folder again.`n`n{1}" -f $sharedFile, $_.Exception.Message
    if (-not $ValidateOnly -and -not $SmokeTest) { Add-Type -AssemblyName PresentationFramework; [void][Windows.MessageBox]::Show($message, $script:Title, 'OK', 'Error') }
    Write-Error $message -ErrorAction Continue
    exit 1
}

# The two tools: script to run, and prefix of their controls in the window.
$script:Tools = @{
    Restore = @{ Name = 'Backup and restore'; File = Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery-GUI.ps1' }
    Viewer  = @{ Name = 'Backup viewer'; File = Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery-Viewer.ps1' }
}
$script:Ui = @{}
$script:State = @{
    # Opened tools: Key, Demo, Process, Opened (its window was seen), Reported.
    Opened     = [Collections.Generic.List[object]]::new()
    ConfigPath = ''
    LastError  = ''
    Smoke      = $null
}

#region Opening a tool

function Get-IbrHomeArgument {
    <#
    .SYNOPSIS
        Command line of a tool, one value per argument: a path with spaces needs no quoting.
    #>
    param([Parameter(Mandatory = $true)][ValidateSet('Restore', 'Viewer')][string]$Key, [bool]$UseDemo)
    $list = [Collections.Generic.List[string]]::new()
    foreach ($value in '-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File', $script:Tools[$Key].File) { $list.Add($value) }
    if ($script:State.ConfigPath) { $list.Add('-ConfigPath'); $list.Add($script:State.ConfigPath) }
    if ($UseDemo) { $list.Add('-Demo') }
    if ($SmokeTest) { $list.Add('-SmokeTest') }
    return $list.ToArray()
}

function Start-IbrHomeProcess {
    param([Parameter(Mandatory = $true)][string[]]$ArgumentList)
    $information = [Diagnostics.ProcessStartInfo]::new((Get-Process -Id $PID).Path)
    foreach ($argument in $ArgumentList) { $information.ArgumentList.Add($argument) }
    $information.WorkingDirectory = $script:AppRoot
    $information.UseShellExecute = $false
    $information.CreateNoWindow = $true
    return [Diagnostics.Process]::Start($information)
}

function Set-IbrHomeStatus {
    param([Parameter(Mandatory = $true)][string]$Key, [AllowEmptyString()][string]$Text = '', [switch]$Failed)
    $control = $script:Ui[$Key + 'Status']
    $control.Text = $Text
    $control.Foreground = $script:Ui.Window.FindResource($(if ($Failed) { 'Ibr.Danger' } else { 'Ibr.Muted' }))
    if ($Failed) { $script:State.LastError = $Text }
}

function Open-IbrHomeTool {
    <#
    .SYNOPSIS
        Opens a tool in its own process, or brings it to the front when it is already open in the
        same mode.
    #>
    param([Parameter(Mandatory = $true)][ValidateSet('Restore', 'Viewer')][string]$Key)
    $tool = $script:Tools[$Key]
    $useDemo = [bool]$script:Ui.DemoCheck.IsChecked
    try {
        $running = @($script:State.Opened | Where-Object { $_.Key -eq $Key -and $_.Demo -eq $useDemo -and -not $_.Process.HasExited }) | Select-Object -First 1
        if ($running) {
            $running.Process.Refresh()
            if ($running.Process.MainWindowHandle -ne [IntPtr]::Zero) { [void][SmartIbr.HomeWindow]::Show($running.Process.MainWindowHandle) }
            return
        }
        if (-not (Test-Path -LiteralPath $tool.File -PathType Leaf)) { throw "The file '{0}' is missing. Copy the complete application folder again." -f (Split-Path -Path $tool.File -Leaf) }
        $process = Start-IbrHomeProcess -ArgumentList (Get-IbrHomeArgument -Key $Key -UseDemo $useDemo)
        $script:State.Opened.Add([pscustomobject]@{ Key = $Key; Demo = $useDemo; Process = $process; Opened = $false; Reported = $false })
        Set-IbrHomeStatus -Key $Key -Text $(if ($useDemo) { 'Opening the demonstration...' } else { 'Opening...' })
    }
    catch { Set-IbrHomeStatus -Key $Key -Text ('Not opened. {0}' -f $_.Exception.Message) -Failed }
}

function Update-IbrHomeTool {
    <#
    .SYNOPSIS
        Follows the opened tools. They are only watched: this window never stops one of them.
    #>
    foreach ($entry in $script:State.Opened) {
        if ($entry.Reported) { continue }
        if ($entry.Process.HasExited) {
            $entry.Reported = $true
            if ($entry.Process.ExitCode -ne 0) { Set-IbrHomeStatus -Key $entry.Key -Text $(if ($entry.Opened) { 'Closed after an error. See its log.' } else { 'Did not open (exit code {0}). See its log.' -f $entry.Process.ExitCode }) -Failed }
            # The same tool can still be open in the other mode.
            elseif (-not @($script:State.Opened | Where-Object { $_.Key -eq $entry.Key -and -not $_.Reported }).Count) { Set-IbrHomeStatus -Key $entry.Key }
            continue
        }
        if ($entry.Opened) { continue }
        $entry.Process.Refresh()
        if ($entry.Process.MainWindowHandle -ne [IntPtr]::Zero) {
            $entry.Opened = $true
            Set-IbrHomeStatus -Key $entry.Key -Text $(if ($entry.Demo) { 'Demonstration running' } else { 'Running' })
        }
    }
}

function Get-IbrHomeDocument {
    <#
    .SYNOPSIS
        Path of the documentation, or of the most recent release notes; empty when it is missing.
    #>
    param([Parameter(Mandatory = $true)][ValidateSet('Documentation', 'ReleaseNotes')][string]$Name)
    if ($Name -eq 'Documentation') { $path = Join-Path $script:AppRoot 'README.md'; return $(if (Test-Path -LiteralPath $path -PathType Leaf) { $path } else { '' }) }
    $notes = @(Get-ChildItem -LiteralPath $script:AppRoot -Filter 'RELEASE-NOTES-*.md' -File | Where-Object { $_.BaseName -match '^RELEASE-NOTES-\d+\.\d+\.\d+$' } | Sort-Object { [version]($_.BaseName -replace '^RELEASE-NOTES-', '') } -Descending)
    return $(if ($notes.Count) { $notes[0].FullName } else { '' })
}

function Open-IbrHomeDocument {
    param([Parameter(Mandatory = $true)][string]$Name)
    # Notepad opens a Markdown file on every computer, even when no program is associated with it.
    try { [void](Start-Process -FilePath 'notepad.exe' -ArgumentList ('"{0}"' -f (Get-IbrHomeDocument -Name $Name)) -PassThru) }
    catch { [void](Show-IbrGuiMessageWindow -Text ("The document could not be opened.`n`n{0}" -f $_.Exception.Message) -Title $script:Title -Icon Error -Buttons OK -Owner $script:Ui.Window) }
}

#endregion

#region Window

$script:HomeXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Smart Intune Backup &amp; Recovery" Width="940" Height="500" MinWidth="700" MinHeight="490"
        WindowStartupLocation="CenterScreen" Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IBR-THEME-->
    </Window.Resources>
    <DockPanel Background="{StaticResource Ibr.Page}">
        <Border DockPanel.Dock="Top" Style="{StaticResource Card}" Margin="12,12,12,10" Padding="18,12">
            <DockPanel>
                <Border DockPanel.Dock="Right" Background="{StaticResource Ibr.SurfaceAlt}" BorderBrush="{StaticResource Ibr.Border}" BorderThickness="1" CornerRadius="8" Padding="12,6" VerticalAlignment="Center">
                    <Image x:Name="HeaderLogo" Height="60" RenderOptions.BitmapScalingMode="HighQuality" AutomationProperties.Name="WorkplaceCloudHub"/>
                </Border>
                <StackPanel VerticalAlignment="Center" Margin="0,0,12,0">
                    <Border Style="{StaticResource Pill}" HorizontalAlignment="Left" Margin="0,0,0,4"><TextBlock Text="Intune backup"/></Border>
                    <TextBlock Text="Smart Intune Backup &amp; Recovery" Style="{StaticResource AppTitle}" TextWrapping="Wrap"/>
                    <TextBlock Text="Choose what you want to do." Foreground="{StaticResource Ibr.Muted}" Margin="0,2,0,0"/>
                </StackPanel>
            </DockPanel>
        </Border>
        <Border DockPanel.Dock="Bottom" Style="{StaticResource Card}" Margin="12,10,12,12" Padding="18,10">
            <WrapPanel>
                <CheckBox x:Name="DemoCheck" Content="_Demonstration mode (fictional data)" VerticalAlignment="Center" Margin="0,4,24,4" ToolTip="Opens the tools on invented data: no sign-in and no real tenant"/>
                <TextBlock x:Name="VersionText" Foreground="{StaticResource Ibr.Muted}" VerticalAlignment="Center" Margin="0,4,18,4"/>
                <TextBlock x:Name="DocumentationText" VerticalAlignment="Center" Margin="0,4,18,4"><Hyperlink x:Name="DocumentationLink" Foreground="{StaticResource Ibr.AccentText}">Documentation</Hyperlink></TextBlock>
                <TextBlock x:Name="ReleaseNotesText" VerticalAlignment="Center" Margin="0,4,0,4"><Hyperlink x:Name="ReleaseNotesLink" Foreground="{StaticResource Ibr.AccentText}">Release notes</Hyperlink></TextBlock>
            </WrapPanel>
        </Border>
        <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False" KeyboardNavigation.TabIndex="1" KeyboardNavigation.TabNavigation="Local">
            <UniformGrid Columns="2" Margin="6,0">
                <Border Style="{StaticResource Card}" Margin="6,0" Padding="18,14">
                    <DockPanel>
                        <DockPanel DockPanel.Dock="Bottom" Margin="0,12,0,0">
                            <Button x:Name="RestoreButton" Content="Open" Style="{StaticResource PrimaryButton}" MinWidth="96" Margin="0,0,12,0" VerticalAlignment="Center" AutomationProperties.Name="Open Backup and restore"/>
                            <TextBlock x:Name="RestoreStatus" TextWrapping="Wrap" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}" AutomationProperties.LiveSetting="Polite"/>
                        </DockPanel>
                        <StackPanel>
                            <Path Data="M4,6 C4,2 24,2 24,6 L24,22 C24,26 4,26 4,22 Z M4,6 C4,10 24,10 24,6 M4,14 C4,18 24,18 24,14" Stroke="{StaticResource Ibr.Accent}" StrokeThickness="2" Width="28" Height="28" HorizontalAlignment="Left"/>
                            <TextBlock Text="Backup and restore" Style="{StaticResource SectionTitle}" FontSize="17" Margin="0,8,0,4"/>
                            <TextBlock TextWrapping="Wrap" Foreground="{StaticResource Ibr.Muted}" Text="Back up a tenant, compare, build a restore plan, restore, resume and roll back."/>
                            <Border Style="{StaticResource PillWarning}" HorizontalAlignment="Left" Margin="0,10,0,0"><TextBlock Text="Connects to a tenant"/></Border>
                        </StackPanel>
                    </DockPanel>
                </Border>
                <Border Style="{StaticResource Card}" Margin="6,0" Padding="18,14">
                    <DockPanel>
                        <DockPanel DockPanel.Dock="Bottom" Margin="0,12,0,0">
                            <Button x:Name="ViewerButton" Content="Open" Style="{StaticResource PrimaryButton}" MinWidth="96" Margin="0,0,12,0" VerticalAlignment="Center" AutomationProperties.Name="Open Backup viewer"/>
                            <TextBlock x:Name="ViewerStatus" TextWrapping="Wrap" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}" AutomationProperties.LiveSetting="Polite"/>
                        </DockPanel>
                        <StackPanel>
                            <Path Data="M3,4 L25,4 L25,20 L3,20 Z M3,9 L25,9 M8,14 L20,14 M10,25 L18,25 M14,20 L14,25" Stroke="{StaticResource Ibr.Accent}" StrokeThickness="2" Width="28" Height="28" HorizontalAlignment="Left"/>
                            <TextBlock Text="Backup viewer" Style="{StaticResource SectionTitle}" FontSize="17" Margin="0,8,0,4"/>
                            <TextBlock TextWrapping="Wrap" Foreground="{StaticResource Ibr.Muted}" Text="Browse a saved backup offline: objects, properties, assignments and references."/>
                            <Border Style="{StaticResource PillSuccess}" HorizontalAlignment="Left" Margin="0,10,0,0"><TextBlock Text="Offline, read only"/></Border>
                        </StackPanel>
                    </DockPanel>
                </Border>
            </UniformGrid>
        </ScrollViewer>
    </DockPanel>
</Window>
'@

function Initialize-IbrHomeWindow {
    $window = New-IbrGuiThemedWindow -Xaml $script:HomeXaml
    $script:Ui = @{ Window = $window }
    foreach ($match in [regex]::Matches($script:HomeXaml, 'x:Name="([^"]+)"')) { $script:Ui[$match.Groups[1].Value] = $window.FindName($match.Groups[1].Value) }
    $u = $script:Ui
    $window.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri](Join-Path $script:AppRoot 'WorkplaceCloudHub.ico'))
    $u.HeaderLogo.Source = [Windows.Media.Imaging.BitmapFrame]::Create([Uri](Join-Path $script:AppRoot 'WorkplaceCloudHub-lockup-WPF.png'))
    $area = [Windows.SystemParameters]::WorkArea
    $window.Width = [math]::Max($window.MinWidth, [math]::Min($window.Width, $area.Width))
    $window.Height = [math]::Max($window.MinHeight, [math]::Min($window.Height, $area.Height))
    if ($CaptureWidth) { $window.Width = $CaptureWidth }
    if ($CaptureHeight) { $window.Height = $CaptureHeight }
    $u.VersionText.Text = $script:VersionText
    $u.DemoCheck.IsChecked = [bool]$Demo
    foreach ($name in 'Documentation', 'ReleaseNotes') { if (-not (Get-IbrHomeDocument -Name $name)) { $u[$name + 'Text'].Visibility = 'Collapsed' } }
    $u.RestoreButton.Add_Click({ Open-IbrHomeTool -Key Restore })
    $u.ViewerButton.Add_Click({ Open-IbrHomeTool -Key Viewer })
    $u.DocumentationLink.Add_Click({ Open-IbrHomeDocument -Name Documentation })
    $u.ReleaseNotesLink.Add_Click({ Open-IbrHomeDocument -Name ReleaseNotes })
    if (-not ('SmartIbr.HomeWindow' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace SmartIbr {
    public static class HomeWindow {
        [DllImport("user32.dll")] static extern bool IsIconic(IntPtr window);
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr window, int command);
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr window);
        public static bool Show(IntPtr window) { if (IsIconic(window)) { ShowWindow(window, 9); } return SetForegroundWindow(window); }
    }
}
'@
    }
    return $window
}

function Show-IbrHomeSplash {
    <#
    .SYNOPSIS
        Start screen of the Smart product range, six seconds. The window is built meanwhile.
    #>
    param([Parameter(Mandatory = $true)][scriptblock]$Build)
    $path = Join-Path $script:AppRoot 'SmartM365.GuiSplash.ps1'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return (& $Build) }
    . $path
    $splash = Start-SmartM365GuiSplash -Framework Wpf -ProductName 'Intune Backup & Recovery' -MinimumDurationMs 6000 -WindowIconPath (Join-Path $script:AppRoot 'WorkplaceCloudHub.ico')
    try { return (& $Build) }
    finally { Close-SmartM365GuiSplash -Splash $splash }
}

#endregion

#region Smoke test

function Save-IbrHomeCapture {
    param([Parameter(Mandatory = $true)][string]$Name)
    if (-not $CaptureFolder) { return }
    [void][IO.Directory]::CreateDirectory($CaptureFolder)
    $script:Ui.Window.UpdateLayout()
    $script:Ui.Window.Dispatcher.Invoke([action] {}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
    $visual = $script:Ui.Window.Content
    $bitmap = [Windows.Media.Imaging.RenderTargetBitmap]::new([int][math]::Ceiling($visual.ActualWidth * $CaptureScale / 100), [int][math]::Ceiling($visual.ActualHeight * $CaptureScale / 100), (0.96 * $CaptureScale), (0.96 * $CaptureScale), [Windows.Media.PixelFormats]::Pbgra32)
    $bitmap.Render($visual)
    $encoder = [Windows.Media.Imaging.PngBitmapEncoder]::new()
    $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $stream = [IO.File]::Create((Join-Path $CaptureFolder ($Name + '.png')))
    try { $encoder.Save($stream) } finally { $stream.Dispose() }
}

function Invoke-IbrHomeSmokeTick {
    <#
    .SYNOPSIS
        One step per tick: open both tools, wait until they end, then the missing file case.
    #>
    $smoke = $script:State.Smoke
    $click = { param($name) $script:Ui[$name].RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent)) }
    $assert = { param([bool]$condition, [string]$text) if (-not $condition) { throw "Smoke test: $text $($script:State.LastError)" } }
    try {
        & $assert (([datetime]::UtcNow - $smoke.Started).TotalMinutes -lt 4) 'time limit reached.'
        if ($smoke.Step -eq 0) {
            Save-IbrHomeCapture '01-home'
            & $click 'RestoreButton'; & $click 'ViewerButton'; & $click 'ViewerButton'
            & $assert ($script:State.Opened.Count -eq 2) 'a second click must not open the same tool twice.'
            Save-IbrHomeCapture '02-opening'
            $smoke.Step = 1
        }
        elseif ($smoke.Step -eq 1) {
            if (-not $smoke.Captured -and -not @($script:State.Opened | Where-Object { -not $_.Opened }).Count) { $smoke.Captured = $true; Save-IbrHomeCapture '03-open' }
            if (@($script:State.Opened | Where-Object { -not $_.Reported }).Count) { return }
            foreach ($entry in $script:State.Opened) { & $assert ($entry.Opened -and $entry.Process.ExitCode -eq 0) ('{0} must open and end without an error.' -f $script:Tools[$entry.Key].Name) }
            $script:Tools.Viewer.File += '.missing'
            & $click 'ViewerButton'
            & $assert ($script:State.LastError -like '*is missing*' -and $script:State.Opened.Count -eq 2) 'a missing tool must be reported.'
            Save-IbrHomeCapture '04-missing-tool'
            $script:Ui.Window.Close()
        }
    }
    catch { $smoke.Failure = $_.Exception.Message; $script:Ui.Window.Close() }
}

#endregion

#region Start

function Start-IbrHome {
    # The tools run in another process: they need the full path.
    if ($ConfigPath) { $script:State.ConfigPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ConfigPath) }
    if ($ValidateOnly) { [void](Initialize-IbrHomeWindow); Write-Output 'Home validation completed: the window was built without being displayed.'; return }
    $window = if ($SmokeTest) { Initialize-IbrHomeWindow } else { Show-IbrHomeSplash -Build { Initialize-IbrHomeWindow } }
    if ($SmokeTest) { $script:State.Smoke = @{ Step = 0; Started = [datetime]::UtcNow; Captured = $false; Failure = '' } }
    $timer = [Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(250)
    $timer.Add_Tick({ Update-IbrHomeTool; if ($SmokeTest) { Invoke-IbrHomeSmokeTick } })
    $window.Add_ContentRendered({ [void]$script:Ui.Window.Activate(); [void]$script:Ui.RestoreButton.Focus() })
    $timer.Start()
    [void]$window.ShowDialog()
    $timer.Stop()
    if ($SmokeTest -and $script:State.Smoke.Failure) { throw $script:State.Smoke.Failure }
}

try { Start-IbrHome }
catch {
    $message = $_.Exception.Message
    if (-not $ValidateOnly -and -not $SmokeTest) { try { [void][Windows.MessageBox]::Show($message, $script:Title, 'OK', 'Error') } catch { Write-Verbose 'Message box unavailable.' } }
    Write-Error $message -ErrorAction Continue
    exit 1
}
exit 0

#endregion
