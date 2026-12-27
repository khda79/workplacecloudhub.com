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
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com

.EXAMPLE
    pwsh -NoProfile -STA -File .\UI\SmartM365-IntuneBackupRecovery-Home.ps1

.EXAMPLE
    pwsh -NoProfile -STA -File .\UI\SmartM365-IntuneBackupRecovery-Home.ps1 -Demo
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
$script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
$script:Title = 'Smart Intune Backup & Recovery'
$script:VersionText = '1.1.0'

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

$sharedFile = 'UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1'
try { . (Join-Path $script:AppRoot $sharedFile) }
catch {
    $message = "The file '{0}' is missing or damaged. Copy the complete application folder again.`n`n{1}" -f $sharedFile, $_.Exception.Message
    if (-not $ValidateOnly -and -not $SmokeTest) { Add-Type -AssemblyName PresentationFramework; [void][Windows.MessageBox]::Show($message, $script:Title, 'OK', 'Error') }
    Write-Error $message -ErrorAction Continue
    exit 1
}

# The tools: script to run, and prefix of their controls in the window.
$script:Tools = @{
    Restore = @{ Name = 'Backup and restore'; File = Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1' }
    Viewer  = @{ Name = 'Backup viewer'; File = Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-Viewer.ps1' }
    # The same program as the viewer, opened on its comparison page.
    Compare = @{ Name = 'Compare two backups'; File = Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-Viewer.ps1' }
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
    param([Parameter(Mandatory = $true)][ValidateSet('Restore', 'Viewer', 'Compare')][string]$Key, [bool]$UseDemo)
    $list = [Collections.Generic.List[string]]::new()
    foreach ($value in '-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File', $script:Tools[$Key].File) { $list.Add($value) }
    if ($script:State.ConfigPath) { $list.Add('-ConfigPath'); $list.Add($script:State.ConfigPath) }
    if ($Key -eq 'Compare') { $list.Add('-Compare') }
    if ($UseDemo) { $list.Add('-Demo') }
    if ($SmokeTest) { $list.Add('-SmokeTest') }
    return $list.ToArray()
}

function Start-IbrHomeProcess {
    param([Parameter(Mandatory = $true)][string[]]$ArgumentList)
    $information = [Diagnostics.ProcessStartInfo]::new((Get-Process -Id $PID).Path)
    foreach ($argument in $ArgumentList) { $information.ArgumentList.Add($argument) }
    $information.WorkingDirectory = $script:AppRoot
    # A hidden console, not none: the Windows sign-in (WAM) attaches its window to the console of the
    # tool, and fails with "A window handle must be configured" when there is no console.
    $information.UseShellExecute = $true
    $information.WindowStyle = [Diagnostics.ProcessWindowStyle]::Hidden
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
    param([Parameter(Mandatory = $true)][ValidateSet('Restore', 'Viewer', 'Compare')][string]$Key)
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
        Path of the documentation, of the terms of use, or of the most recent release notes; empty when it is missing.
    #>
    param([Parameter(Mandatory = $true)][ValidateSet('Documentation', 'ReleaseNotes', 'TermsOfUse')][string]$Name)
    if ($Name -ne 'ReleaseNotes') { $path = Join-Path $script:AppRoot $(if ($Name -eq 'TermsOfUse') { 'TERMS-OF-USE.md' } else { 'README.md' }); return $(if (Test-Path -LiteralPath $path -PathType Leaf) { $path } else { '' }) }
    $notes = @(Get-ChildItem -LiteralPath (Join-Path $script:AppRoot 'Docs') -Filter 'RELEASE-NOTES-*.md' -File | Where-Object { $_.BaseName -match '^RELEASE-NOTES-\d+\.\d+\.\d+$' } | Sort-Object { [version]($_.BaseName -replace '^RELEASE-NOTES-', '') } -Descending)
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
        Title="Smart Intune Backup &amp; Recovery" Width="1080" Height="510" MinWidth="820" MinHeight="490"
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
                <TextBlock x:Name="ReleaseNotesText" VerticalAlignment="Center" Margin="0,4,18,4"><Hyperlink x:Name="ReleaseNotesLink" Foreground="{StaticResource Ibr.AccentText}">Release notes</Hyperlink></TextBlock>
                <TextBlock x:Name="TermsOfUseText" VerticalAlignment="Center" Margin="0,4,0,4"><Hyperlink x:Name="TermsOfUseLink" Foreground="{StaticResource Ibr.AccentText}">Terms of use</Hyperlink></TextBlock>
            </WrapPanel>
        </Border>
        <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False" KeyboardNavigation.TabIndex="1" KeyboardNavigation.TabNavigation="Local">
            <UniformGrid Columns="3" Margin="6,0">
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
                <Border Style="{StaticResource Card}" Margin="6,0" Padding="18,14">
                    <DockPanel>
                        <DockPanel DockPanel.Dock="Bottom" Margin="0,12,0,0">
                            <Button x:Name="CompareButton" Content="Open" Style="{StaticResource PrimaryButton}" MinWidth="96" Margin="0,0,12,0" VerticalAlignment="Center" AutomationProperties.Name="Open Compare two backups"/>
                            <TextBlock x:Name="CompareStatus" TextWrapping="Wrap" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}" AutomationProperties.LiveSetting="Polite"/>
                        </DockPanel>
                        <StackPanel>
                            <Path Data="M3,4 L12,4 L12,24 L3,24 Z M16,4 L25,4 L25,24 L16,24 Z M6,9 L9,9 M6,14 L9,14 M19,9 L22,9 M19,19 L22,19" Stroke="{StaticResource Ibr.Accent}" StrokeThickness="2" Width="28" Height="28" HorizontalAlignment="Left"/>
                            <TextBlock Text="Compare two backups" Style="{StaticResource SectionTitle}" FontSize="17" Margin="0,8,0,4"/>
                            <TextBlock TextWrapping="Wrap" Foreground="{StaticResource Ibr.Muted}" Text="See what was added, removed or changed, with the two values side by side."/>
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
    $window.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri](Join-Path $script:AppRoot 'UI\WorkplaceCloudHub.ico'))
    $u.HeaderLogo.Source = [Windows.Media.Imaging.BitmapFrame]::Create([Uri](Join-Path $script:AppRoot 'UI\WorkplaceCloudHub-lockup-WPF.png'))
    $area = [Windows.SystemParameters]::WorkArea
    $window.Width = [math]::Max($window.MinWidth, [math]::Min($window.Width, $area.Width))
    $window.Height = [math]::Max($window.MinHeight, [math]::Min($window.Height, $area.Height))
    if ($CaptureWidth) { $window.Width = $CaptureWidth }
    if ($CaptureHeight) { $window.Height = $CaptureHeight }
    $u.VersionText.Text = $script:VersionText
    $u.DemoCheck.IsChecked = [bool]$Demo
    foreach ($name in 'Documentation', 'ReleaseNotes', 'TermsOfUse') { if (-not (Get-IbrHomeDocument -Name $name)) { $u[$name + 'Text'].Visibility = 'Collapsed' } }
    $u.RestoreButton.Add_Click({ Open-IbrHomeTool -Key Restore })
    $u.ViewerButton.Add_Click({ Open-IbrHomeTool -Key Viewer })
    $u.CompareButton.Add_Click({ Open-IbrHomeTool -Key Compare })
    $u.DocumentationLink.Add_Click({ Open-IbrHomeDocument -Name Documentation })
    $u.ReleaseNotesLink.Add_Click({ Open-IbrHomeDocument -Name ReleaseNotes })
    $u.TermsOfUseLink.Add_Click({ Open-IbrHomeDocument -Name TermsOfUse })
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
    $path = Join-Path $script:AppRoot 'UI\SmartM365.GuiSplash.ps1'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return (& $Build) }
    . $path
    $splash = Start-SmartM365GuiSplash -Framework Wpf -ProductName 'Intune Backup & Recovery' -MinimumDurationMs 6000 -WindowIconPath (Join-Path $script:AppRoot 'UI\WorkplaceCloudHub.ico')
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
        One step per tick: open the tools, wait until they end, then the missing file case.
    #>
    $smoke = $script:State.Smoke
    $click = { param($name) $script:Ui[$name].RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent)) }
    $assert = { param([bool]$condition, [string]$text) if (-not $condition) { throw "Smoke test: $text $($script:State.LastError)" } }
    try {
        & $assert (([datetime]::UtcNow - $smoke.Started).TotalMinutes -lt 4) 'time limit reached.'
        if ($smoke.Step -eq 0) {
            Save-IbrHomeCapture '01-home'
            & $click 'RestoreButton'; & $click 'ViewerButton'; & $click 'ViewerButton'; & $click 'CompareButton'
            & $assert ($script:State.Opened.Count -eq 3) 'a second click must not open the same tool twice.'
            Save-IbrHomeCapture '02-opening'
            $smoke.Step = 1
        }
        elseif ($smoke.Step -eq 1) {
            if (-not $smoke.Captured -and -not @($script:State.Opened | Where-Object { -not $_.Opened }).Count) { $smoke.Captured = $true; Save-IbrHomeCapture '03-open' }
            if (@($script:State.Opened | Where-Object { -not $_.Reported }).Count) { return }
            # The smoke test of a tool ends with 0 only after its window was shown. That window can close
            # between two ticks, so Opened is not checked here.
            foreach ($entry in $script:State.Opened) { & $assert ($entry.Process.ExitCode -eq 0) ('{0} must open and end without an error.' -f $script:Tools[$entry.Key].Name) }
            $script:Tools.Viewer.File += '.missing'
            & $click 'ViewerButton'
            & $assert ($script:State.LastError -like '*is missing*' -and $script:State.Opened.Count -eq 3) 'a missing tool must be reported.'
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDour2oyI+Jw7m5
# djHslh0g0tkW+R/iv1dwAGUbNi6y3qCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIOoA208ZyErEM1Nf/51oi+SgzpfYNlZ2IHvYvr2PmDGCMA0GCSqG
# SIb3DQEBAQUABIIBgGtdWFvqXq7trexAxjsshi9qcJB+n2yU4svbnLGS5oScxZdf
# y6WNWAFmIU1Scg3j8PnFwumvI8XaowAmAjo7eP7FppU6FePar+XbRqhHsFpeRWU5
# 7Q5ntCHBjls8yR/3WzRPU5TgdUGyDO/kjVY4cK1+AfTMNjbPKqrQ7f7Brlwa6C8V
# g8iBF6N1gMzakkMh9z+qzoYk8cNN3oKiPdHFU35pLXgPUS2YLVvWuHcYYjeGMIdN
# BW8wVx6ENBw6pOOT96DFtENKR11n491RzfL5WYRlouXh36Obdpp9QPg9/vkcoo2g
# 48UkpkUy5yD7W64UOn5c0gzc2pZWbnFLJAw0tR/qY2ZV2Uk3Ej9F7MrIz09RUAU3
# TbEC0wg4cMkYcKs4L9niz4pPqouHWZ3MU2S9CAxJen/lvG7GHtJdAOl1uAE0PJst
# l1SRAzhqtN5DkHrN6b3Zv8CxtiCKg46muZ1Q4qrMOsnAuizHXAULHY+FvX5G6oZz
# MLi7wWsVcwSR2jhxd6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# NDFaMC8GCSqGSIb3DQEJBDEiBCD32JS+hXj9br+KHXMRoc/XaMYilH7chtKpdKhY
# T4HtLjANBgkqhkiG9w0BAQEFAASCAgAR9b3tG5G9hLMq3pyEswNSmrhRpLcrgwfn
# P/i/aYvFRUgn4ymCDnhHbdRTF+owXREscfisX4VYB9gPs6ZwRxDjpwdRFV7IGH1K
# 8E8jqWnPg5D0T4GXi8AMUM/vaMJQiI9lcYYObZY+dcUr+cSXA1qU2bbDKKAdDFql
# OLNb/9Ya2kBvc3cWXTSlBsfvaEtPLvrvmyUlwr3foJjEQuZVC6L/YDaHYemQm8FA
# 9K00HAY+rb8Ow5fN1E3lbQHH2kNbDhvz7vGTdJM09UvzzLMGfSi1FMEPjiibDM2x
# btVHyfIcRvRwCXm9XjOLR+VaC95CLxoeoeUXSM1vbCkrVcpWmvgkwSOqWH9ea2X+
# qIlq6jRUs0aGr4/rk6MM2dtlUuMnwvABYdgz3LmX5deXo/IML1ujfOIQWA4XmhNe
# sW683iFsXcGBeeLgvMqqtH4Z5WGFPWiOlEScWlL5qWdG0duWVoxbHm+5sSWODzgW
# fiVkjvPPO4JE8MiFVsEb3FgbatliaY4eQJlIl2cpOGMjpYokECuJMhE264qnjM+J
# WI6xP70sCoMqyvIKJVNXDevyI7scE8c5IQB19K1qWzWtXrMgLubervxKrpcFnLlG
# M+uRdHlTDpbMeJU8bAlQR4H7cq1zq30wzA7AlNre4jGcyC4gWgCoRm3t9KEK94KE
# INu3QkVtAw==
# SIG # End signature block
