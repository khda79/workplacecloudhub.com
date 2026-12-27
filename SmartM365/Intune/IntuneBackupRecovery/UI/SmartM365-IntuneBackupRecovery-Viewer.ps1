#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - backup viewer (WPF).

.DESCRIPTION
    Browses a saved Intune backup, offline and read only, in an order close to the Intune admin
    center: menu, list of objects, and the sheet of an object (overview, properties, assignments,
    scope tags, references, JSON). Shows the integrity check, the missing secrets and the known
    limitations of the backup. Can also compare two backups: objects added, removed and changed, with
    the two values side by side.

    The viewer has no sign-in and no restore. Every Graph request is refused, no file of a backup is
    changed, and secret values are removed before a backup is shown. An encrypted backup is
    read in memory; only a very large one is extracted by the engine to a temporary folder while it
    is opened. The only other files written are the log of the viewer and, when it is asked for, the
    report of a comparison, never inside a backup.

    -Compare opens the viewer on the page that compares two backups.

    -Demo opens the viewer on fictional backups written to a temporary folder.
    -ValidateOnly builds the window without showing it and exits.
    -SmokeTest shows the window and closes it automatically; with -Demo it first runs a full
    scenario. Exit code 0 when no error was found.
    -CaptureFolder (with -Demo -SmokeTest) saves a PNG of the window after the main steps.
    -CaptureWidth, -CaptureHeight and -CaptureScale choose the window size and the scale (percent)
    of these pictures.

.VERSION
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com

.EXAMPLE
    pwsh -NoProfile -STA -File .\UI\SmartM365-IntuneBackupRecovery-Viewer.ps1

.EXAMPLE
    pwsh -NoProfile -STA -File .\UI\SmartM365-IntuneBackupRecovery-Viewer.ps1 -Demo

.EXAMPLE
    pwsh -NoProfile -STA -File .\UI\SmartM365-IntuneBackupRecovery-Viewer.ps1 -Compare
#>
[CmdletBinding()]
param(
    [string]$ConfigPath = '',
    [switch]$Demo,
    [switch]$Compare,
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
$script:Title = 'Smart Intune Backup & Recovery - Viewer'

if (-not $ValidateOnly -and [Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA) {
    # WPF requires STA: relaunch this script in an STA PowerShell process with the same arguments.
    $quote = { param($value) '"' + ([string]$value).Replace('"', '\"') + '"' }
    $arguments = '-NoProfile -STA -ExecutionPolicy Bypass -File {0}' -f (& $quote $PSCommandPath)
    if ($ConfigPath) { $arguments += ' -ConfigPath ' + (& $quote $ConfigPath) }
    if ($Demo) { $arguments += ' -Demo' }
    if ($Compare) { $arguments += ' -Compare' }
    if ($SmokeTest) { $arguments += ' -SmokeTest' }
    if ($CaptureFolder) { $arguments += ' -CaptureFolder ' + (& $quote $CaptureFolder) + (' -CaptureWidth {0} -CaptureHeight {1} -CaptureScale {2}' -f $CaptureWidth, $CaptureHeight, $CaptureScale) }
    $process = Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $arguments -PassThru -Wait:$SmokeTest
    if ($SmokeTest) { exit $process.ExitCode }
    return
}

$script:SharedFiles = @('Gui.Theme', 'Gui.Masking', 'Viewer.Menu', 'Viewer.Data', 'Viewer.Detail', 'Viewer.Compare', 'Viewer.CompareWindow' | ForEach-Object { "UI\SmartM365.IntuneBackupRecovery.$_.ps1" })
foreach ($sharedFile in $script:SharedFiles) {
    try { . (Join-Path $script:AppRoot $sharedFile) }
    catch {
        $message = "The file '{0}' is missing or damaged. Copy the complete application folder again.`n`n{1}" -f $sharedFile, $_.Exception.Message
        if (-not $ValidateOnly -and -not $SmokeTest) { Add-Type -AssemblyName PresentationFramework; [void][Windows.MessageBox]::Show($message, $script:Title, 'OK', 'Error') }
        Write-Error $message -ErrorAction Continue
        exit 1
    }
}

$script:LogQueue = [Collections.Concurrent.ConcurrentQueue[string]]::new()
$script:Ui = @{}
$script:State = @{
    Catalog     = $null
    Worker      = $null
    Job         = $null
    BackupRoot  = ''
    DemoRoot    = ''
    # Shown in the demonstration banner: it only opens the fictional backup.
    DemoText    = 'Demo-Viewer-Password-2026' # secret-scan:allow
    Backup      = $null
    Links       = $null
    Node        = $null
    Detail      = $null
    FullJson    = $false
    Filling     = $false
    Sorts       = @{}
    Leftovers   = @()
    SearchTimer = $null
    LogFolder   = ''
    LastError   = ''
    ErrorCount  = 0
    Smoke       = $null
    # Comparison of two backups.
    CompareChoices = @()
    CompareAsked   = [bool]$Compare
    Comparison     = $null
    CompareNode    = $null
    CompareIndex   = -1
    CompareTimer   = $null
}

#region Helpers

function Write-IbrViewerError {
    param([Parameter(Mandatory = $true)][string]$Message)
    $script:State.ErrorCount++
    $script:State.LastError = $Message
    Write-IbrLog $Message -Level ERROR
}

function Show-IbrViewerMessage {
    <#
    .SYNOPSIS
        Message owned by the window. During -SmokeTest nothing is shown and a question is answered
        No: the test never confirms anything.
    #>
    param([Parameter(Mandatory = $true)][string]$Text, [ValidateSet('Information', 'Warning', 'Error', 'Question')][string]$Icon = 'Information', [ValidateSet('OK', 'YesNo')][string]$Buttons = 'OK')
    if ($SmokeTest) { return $(if ($Buttons -eq 'YesNo') { 'No' } else { 'OK' }) }
    $arguments = @{ Text = $Text; Title = $script:Title; Icon = $Icon; Buttons = $Buttons }
    if ($script:Ui['Window'] -and $script:Ui.Window.IsLoaded) { $arguments.Owner = $script:Ui.Window }
    return (Show-IbrGuiMessageWindow @arguments)
}

function Invoke-IbrViewerGuarded {
    <#
    .SYNOPSIS
        Runs a window callback; an exception is logged and shown in the status bar.
    #>
    param([Parameter(Mandatory = $true)][string]$Context, [Parameter(Mandatory = $true)][scriptblock]$ScriptBlock, [object[]]$Arguments = @())
    try { & $ScriptBlock @Arguments }
    catch {
        Write-IbrViewerError ('{0} failed: {1}' -f $Context, $_.Exception.Message)
        Write-IbrLog ('Error location: {0}' -f $_.ScriptStackTrace) -Level ERROR -FileOnly
        $script:Ui.StatusText.Text = $Context + ' failed'
    }
}

function Set-IbrViewerItems {
    <#
    .SYNOPSIS
        Fills a table and keeps the sort chosen by the user.
    #>
    param([Parameter(Mandatory = $true)][Windows.Controls.DataGrid]$Grid, [AllowNull()]$Items)
    $list = @(@($Items) | Where-Object { $null -ne $_ })
    $sort = $script:State.Sorts[$Grid.Name]
    if ($sort) { $list = @($list | Sort-Object -Property $sort.Path -Descending:$sort.Descending -Stable) }
    $Grid.ItemsSource = [object[]]$list
    foreach ($column in $Grid.Columns) { $column.SortDirection = $(if ($sort -and $column.SortMemberPath -eq $sort.Path) { if ($sort.Descending) { 'Descending' } else { 'Ascending' } } else { $null }) }
}

function Set-IbrViewerSort {
    param([Parameter(Mandatory = $true)][Windows.Controls.DataGrid]$Grid, [Parameter(Mandatory = $true)][string]$Path)
    $sort = $script:State.Sorts[$Grid.Name]
    $script:State.Sorts[$Grid.Name] = @{ Path = $Path; Descending = [bool]($sort -and $sort.Path -eq $Path -and -not $sort.Descending) }
    $selected = $Grid.SelectedItem
    $script:State.Filling = $true
    try { Set-IbrViewerItems -Grid $Grid -Items $Grid.ItemsSource; $Grid.SelectedItem = $selected } finally { $script:State.Filling = $false }
}

function Set-IbrViewerPill {
    param([Parameter(Mandatory = $true)][string]$Name, [AllowEmptyString()][string]$Text = '', [string]$Style = 'Pill')
    $script:Ui[$Name + 'Text'].Text = $Text
    $script:Ui[$Name].Style = $script:Ui.Window.FindResource($Style)
    $script:Ui[$Name].Visibility = $(if ($Text) { 'Visible' } else { 'Collapsed' })
}

function Set-IbrViewerLogVisible {
    param([bool]$Visible)
    $script:Ui.LogTextBox.Visibility = $(if ($Visible) { 'Visible' } else { 'Collapsed' })
    $script:Ui.ToggleLogButton.Content = $(if ($Visible) { 'Hide log' } else { 'Show log' })
    if ($Visible) { $script:Ui.LogTextBox.ScrollToEnd() }
}

function Update-IbrViewerLogPanel {
    $line = $null
    $added = $false
    while ($script:LogQueue.TryDequeue([ref]$line)) { $script:Ui.LogTextBox.AppendText($line + [Environment]::NewLine); $added = $true }
    if ($added) { $script:Ui.LogTextBox.ScrollToEnd() }
}

function Remove-IbrViewerDemoFolder {
    # Only the folder this process created for its fictional backups.
    if ($script:State.DemoRoot -and [IO.Directory]::Exists($script:State.DemoRoot)) {
        try { [IO.Directory]::Delete($script:State.DemoRoot, $true) } catch { Write-Verbose 'Demonstration folder not removed.' }
    }
}

function Get-IbrViewerConfigurationValue {
    <#
    .SYNOPSIS
        Backup root and log folder of the local configuration, or of its template. Read only: the
        viewer never creates or completes the configuration file.
    #>
    $template = Read-IbrJsonFile -Path (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.config.json.template')
    $path = if ($ConfigPath) { $ConfigPath } else { Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.config.json' }
    $config = if (Test-Path -LiteralPath $path -PathType Leaf) { Read-IbrJsonFile -Path $path } elseif ($ConfigPath -and -not $Demo) { throw "Configuration file not found: $path" } else { $template }
    $result = @{}
    foreach ($name in 'BackupRoot', 'LogDirectory') {
        $value = [string](Get-IbrObjectPropertyOrDefault (Get-IbrObjectPropertyOrDefault $config 'Paths' $null) $name '')
        if (-not $value) { $value = [string]$template.Paths.$name }
        $result[$name] = Resolve-IbrPath -Path $value -BaseDirectory $script:AppRoot
    }
    return $result
}

#endregion

#region Background worker

function Initialize-IbrViewerWorker {
    $runspace = [Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $runspace.ThreadOptions = [Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $runspace.Open()
    $runspace.SessionStateProxy.SetVariable('IbrViewerLogQueue', $script:LogQueue)
    $script:State.Worker = $runspace
    $initialize = [PowerShell]::Create()
    $initialize.Runspace = $runspace
    [void]$initialize.AddScript({
            param($AppRoot, $SharedFiles, $LogPath)
            Set-StrictMode -Version Latest
            $ErrorActionPreference = 'Stop'
            foreach ($file in $SharedFiles) { . (Join-Path $AppRoot $file) }
            $IbrViewerCatalog = Initialize-IbrViewerEngine -AppRoot $AppRoot
            Set-IbrLogPath -Path $LogPath
            Set-IbrLogSink -Sink { param($line, $level) [void]$level; $IbrViewerLogQueue.Enqueue($line) } -Console $false
        }.ToString()).AddArgument($script:AppRoot).AddArgument(@($script:SharedFiles | Where-Object { $_ -notlike '*Gui.Theme*' })).AddArgument((Get-IbrLogPath))
    try {
        [void]$initialize.Invoke()
        if ($initialize.HadErrors -and $initialize.Streams.Error.Count) { throw $initialize.Streams.Error[0].Exception }
    }
    finally { $initialize.Dispose() }
}

function Start-IbrViewerJob {
    param([Parameter(Mandatory = $true)][string]$Title, [Parameter(Mandatory = $true)][scriptblock]$Script, [object[]]$Arguments = @(), [Parameter(Mandatory = $true)][scriptblock]$OnSuccess, [scriptblock]$OnFailure)
    if ($script:State.Job) { $script:Ui.StatusText.Text = "'{0}' is still running." -f $script:State.Job.Title; return $false }
    $powerShell = [PowerShell]::Create()
    $powerShell.Runspace = $script:State.Worker
    [void]$powerShell.AddScript($Script.ToString())
    foreach ($argument in $Arguments) { [void]$powerShell.AddArgument($argument) }
    $script:State.Job = @{ PowerShell = $powerShell; Handle = $powerShell.BeginInvoke(); Title = $Title; Started = [datetime]::UtcNow; OnSuccess = $OnSuccess; OnFailure = $OnFailure }
    Set-IbrViewerBusy -Busy $true -Title $Title
    return $true
}

function Complete-IbrViewerJob {
    $job = $script:State.Job
    if (-not $job) { return }
    if (-not $job.Handle.IsCompleted) {
        # A large backup takes a while: the elapsed time shows that the work goes on.
        $seconds = [int][math]::Floor(([datetime]::UtcNow - $job.Started).TotalSeconds)
        if ($seconds -ge 3) { $script:Ui.StatusText.Text = '{0}... {1} s' -f $job.Title, $seconds }
        return
    }
    $script:State.Job = $null
    $output = $null
    $failure = $null
    try {
        $output = $job.PowerShell.EndInvoke($job.Handle)
        if ($job.PowerShell.HadErrors -and $job.PowerShell.Streams.Error.Count) { $failure = $job.PowerShell.Streams.Error[0].Exception }
    }
    catch { $failure = $_.Exception }
    finally { $job.PowerShell.Dispose() }
    Set-IbrViewerBusy -Busy $false
    if ($failure) {
        while ($failure -is [Management.Automation.MethodInvocationException] -and $failure.InnerException) { $failure = $failure.InnerException }
        Write-IbrViewerError ('{0} failed: {1}' -f $job.Title, $failure.Message)
        $script:Ui.StatusText.Text = $job.Title + ' failed'
        if ($job.OnFailure) { Invoke-IbrViewerGuarded -Context $job.Title -ScriptBlock $job.OnFailure }
        [void](Show-IbrViewerMessage -Text ("{0} failed.`n`n{1}" -f $job.Title, $failure.Message) -Icon Error)
        return
    }
    $script:Ui.StatusText.Text = $job.Title + ' completed'
    Invoke-IbrViewerGuarded -Context $job.Title -ScriptBlock $job.OnSuccess -Arguments @(, $output)
}

function Stop-IbrViewerWorker {
    # Stopping an opening lets the engine overwrite and remove its temporary folder first.
    if ($script:State.Job) {
        try { $script:State.Job.PowerShell.Stop() } catch { Write-Verbose 'The running operation could not be stopped.' }
        $script:State.Job = $null
    }
    if ($script:State.Worker) { $script:State.Worker.Close(); $script:State.Worker.Dispose(); $script:State.Worker = $null }
}

function Set-IbrViewerBusy {
    param([bool]$Busy, [string]$Title = '')
    $script:Ui.OperationProgress.IsIndeterminate = $Busy
    $script:Ui.OperationProgress.Visibility = $(if ($Busy) { 'Visible' } else { 'Hidden' })
    if ($Busy) { $script:Ui.StatusText.Text = $Title + '...' }
    foreach ($name in 'OpenBackupButton', 'OpenFileButton', 'RefreshBackupsButton', 'BrowseRootButton', 'ChangeBackupButton', 'CompareBackupsButton', 'CompareBackButton', 'FirstFileButton', 'SecondFileButton') { $script:Ui[$name].IsEnabled = -not $Busy }
    Update-IbrViewerCompareReady
    if (-not $Busy) { $script:Ui.OpenBackupButton.IsEnabled = $null -ne $script:Ui.BackupsGrid.SelectedItem }
}

#endregion

#region List of backups

function Show-IbrViewerPage {
    param([Parameter(Mandatory = $true)][ValidateSet('Backups', 'Browse', 'Compare')][string]$Name)
    $script:Ui.BackupsPage.Visibility = $(if ($Name -eq 'Backups') { 'Visible' } else { 'Collapsed' })
    $script:Ui.BrowsePage.Visibility = $(if ($Name -eq 'Browse') { 'Visible' } else { 'Collapsed' })
    $script:Ui.ComparePage.Visibility = $(if ($Name -eq 'Compare') { 'Visible' } else { 'Collapsed' })
    $script:Ui.BackupBar.Visibility = $script:Ui.BrowsePage.Visibility
    $script:Ui.ReturnButton.Visibility = $(if ($Name -eq 'Backups' -and $null -ne $script:State.Backup) { 'Visible' } else { 'Collapsed' })
}

function Update-IbrViewerBackupList {
    $script:Ui.BackupRootText.Text = $script:State.BackupRoot
    [void](Start-IbrViewerJob -Title 'List backups' -Arguments @($script:State.BackupRoot) -Script {
            param($Root)
            foreach ($backup in @(Get-IbrBackupList -BackupRoot $Root)) { $backup.Status = ConvertTo-IbrViewerLabel -Name ([string]$backup.Status); $backup | Add-Member -NotePropertyName Created -NotePropertyValue (Format-IbrViewerTime -Time $backup.CreatedUtc) -PassThru }
        } -OnSuccess {
            param($Backups)
            $list = @($Backups | Where-Object { $null -ne $_ })
            Set-IbrViewerItems -Grid $script:Ui.BackupsGrid -Items $list
            $script:Ui.BackupsCountText.Text = '{0} backup(s)' -f $list.Count
            $script:Ui.BackupsEmptyText.Visibility = $(if ($list.Count) { 'Collapsed' } else { 'Visible' })
            if ($list.Count) { $script:Ui.BackupsGrid.SelectedIndex = 0 }
            if ($script:State.CompareAsked) { $script:State.CompareAsked = $false; Show-IbrViewerCompareSetup }
        })
}

function Set-IbrViewerBackupRoot {
    <#
    .SYNOPSIS
        Folder chosen by the user: a backup folder is opened, any other one is listed.
    #>
    param([Parameter(Mandatory = $true)][string]$Path)
    if (Test-Path -LiteralPath (Join-Path $Path 'manifest.json') -PathType Leaf) { Open-IbrViewerSelection -Path $Path; return }
    $script:State.BackupRoot = $Path
    Update-IbrViewerBackupList
}

function Read-IbrViewerPassword {
    <#
    .SYNOPSIS
        Password typed for an archive as a secure string, or $null when the dialog is canceled.
    #>
    param([Parameter(Mandatory = $true)][string]$Path)
    if ($SmokeTest) {
        $secure = [Security.SecureString]::new()
        foreach ($character in $script:State.Smoke.Password.ToCharArray()) { $secure.AppendChar($character) }
        return $secure
    }
    $dialog = New-IbrGuiPasswordWindow -FileName (Split-Path -Path $Path -Leaf) -Owner $script:Ui.Window
    if (-not $dialog.ShowDialog()) { return $null }
    return $dialog.FindName('PasswordInput').SecurePassword.Copy()
}

function Open-IbrViewerSelection {
    param([string]$Path = '')
    if ($script:State.Job) { return }
    if (-not $Path) {
        if ($null -eq $script:Ui.BackupsGrid.SelectedItem) { return }
        $Path = [string]$script:Ui.BackupsGrid.SelectedItem.Path
    }
    try { $kind = Get-IbrViewerProtectionKind -Path $Path }
    catch {
        Write-IbrViewerError ('Open backup failed: {0}' -f $_.Exception.Message)
        [void](Show-IbrViewerMessage -Text ("Open backup failed.`n`n{0}" -f $_.Exception.Message) -Icon Error)
        return
    }
    $password = $null
    if ($kind -eq 'Password') {
        $password = Read-IbrViewerPassword -Path $Path
        if ($null -eq $password) { $script:Ui.StatusText.Text = 'Opening canceled'; return }
    }
    # The previous backup is dropped before another one is read.
    Clear-IbrViewerBackup
    [void](Start-IbrViewerJob -Title 'Open backup' -Arguments @($Path, $password) -Script {
            param($Path, [Security.SecureString]$Password)
            $backup = Open-IbrViewerBackup -Path $Path -Catalog $IbrViewerCatalog -Password $Password
            # Prepared here: with thousands of objects, this would freeze the window.
            [pscustomobject]@{ Backup = $backup; Links = New-IbrViewerReferenceIndex -Backup $backup -Catalog $IbrViewerCatalog; Health = @(Get-IbrViewerHealthRow -Backup $backup) }
        } -OnSuccess {
            param($Output)
            $opened = $Output[$Output.Count - 1]
            Show-IbrViewerBackup -Backup $opened.Backup -Links $opened.Links -Health $opened.Health
        } -OnFailure { Show-IbrViewerPage -Name Backups })
}

#endregion

#region Opened backup

function Clear-IbrViewerBackup {
    $script:State.Backup = $null
    $script:State.Links = $null
    $script:State.Node = $null
    $script:State.Detail = $null
    $script:State.Sorts.Remove('ObjectsGrid')
    $script:Ui.MenuTree.Items.Clear()
    foreach ($name in 'ObjectsGrid', 'HealthGrid', 'BackupInfoGrid', 'TypesGrid') { $script:Ui[$name].ItemsSource = $null }
    Clear-IbrViewerSheet
    Show-IbrViewerPage -Name Backups
}

function New-IbrViewerMenuItem {
    param([Parameter(Mandatory = $true)][string]$Text, [int]$Count = -1, [string]$Unit = 'object(s)', [Parameter(Mandatory = $true)][hashtable]$Tag)
    $panel = [Windows.Controls.DockPanel]::new()
    if ($Count -ge 0) {
        $number = [Windows.Controls.TextBlock]::new()
        $number.Text = [string]$Count
        $number.Foreground = $script:Ui.Window.FindResource('Ibr.Muted')
        $number.Margin = '8,0,2,0'
        [Windows.Controls.DockPanel]::SetDock($number, 'Right')
        [void]$panel.Children.Add($number)
    }
    $label = [Windows.Controls.TextBlock]::new()
    $label.Text = $Text
    $label.TextTrimming = 'CharacterEllipsis'
    if ($Count -eq 0) { $label.Opacity = 0.75 }
    [void]$panel.Children.Add($label)
    $item = [Windows.Controls.TreeViewItem]::new()
    $item.Header = $panel
    $item.Tag = $Tag
    [Windows.Automation.AutomationProperties]::SetName($item, $(if ($Count -ge 0) { '{0}, {1} {2}' -f $Text, $Count, $Unit } else { $Text }))
    return $item
}

function Show-IbrViewerBackup {
    param([Parameter(Mandatory = $true)]$Backup, [Parameter(Mandatory = $true)]$Links, [AllowEmptyCollection()][object[]]$Health = @())
    $script:State.Backup = $Backup
    $script:State.Links = $Links
    $u = $script:Ui
    $name = if ($Backup.TenantName) { $Backup.TenantName } else { $Backup.TenantId }
    $u.BackupTitleText.Text = '{0} - {1} UTC' -f $name, (Format-IbrViewerTime -Time $Backup.CreatedUtc)
    $u.BackupTitleText.ToolTip = $Backup.Path
    if ($Backup.Integrity.Valid) { Set-IbrViewerPill -Name IntegrityPill -Text 'Integrity passed' -Style PillSuccess }
    else { Set-IbrViewerPill -Name IntegrityPill -Text ('Integrity FAILED: {0} finding(s)' -f $Backup.Integrity.Errors.Count) -Style PillDanger }
    $u.IntegrityPill.ToolTip = $Backup.Integrity.Note
    Set-IbrViewerPill -Name EncryptedPill -Text $(if ($Backup.Encrypted) { 'Encrypted' } else { 'Not encrypted' })
    Set-IbrViewerPill -Name StatusPill -Text $(if ($Backup.Status -eq 'Incomplete') { 'Incomplete backup' } else { '' }) -Style PillWarning
    $problems = @($Backup.Rows | Where-Object { $_.Problems }).Count
    $missing = [int](($Backup.Rows | Measure-Object -Property SecretsMissing -Sum).Sum)
    $limited = @($Backup.Rows | Where-Object { $_.Limited }).Count
    Set-IbrViewerPill -Name ProblemPill -Text $(if ($problems) { '{0} object(s) with a problem' -f $problems } else { '' }) -Style PillDanger
    Set-IbrViewerPill -Name SecretPill -Text $(if ($missing) { '{0} secret(s) missing' -f $missing } else { '' }) -Style PillWarning
    Set-IbrViewerPill -Name LimitPill -Text $(if ($limited) { '{0} limited object(s)' -f $limited } else { '' }) -Style PillWarning

    Set-IbrViewerItems -Grid $u.HealthGrid -Items $Health
    $u.HealthSummaryText.Text = '{0} error(s), {1} warning(s), {2} note(s). {3}' -f @($Health | Where-Object Level -EQ 'Error').Count, @($Health | Where-Object Level -EQ 'Warning').Count, @($Health | Where-Object Level -EQ 'Information').Count, $Backup.Integrity.Note
    Set-IbrViewerItems -Grid $u.BackupInfoGrid -Items (Get-IbrViewerBackupRow -Backup $Backup)
    Set-IbrViewerItems -Grid $u.TypesGrid -Items (Get-IbrViewerTypeRow -Backup $Backup)

    $u.MenuTree.Items.Clear()
    $overview = New-IbrViewerMenuItem -Text 'Overview' -Tag @{ Kind = 'Overview' }
    [void]$u.MenuTree.Items.Add($overview)
    [void]$u.MenuTree.Items.Add((New-IbrViewerMenuItem -Text 'Backup health' -Tag @{ Kind = 'Health' }))
    [void]$u.MenuTree.Items.Add((New-IbrViewerMenuItem -Text 'All objects' -Count $Backup.Rows.Count -Tag @{ Kind = 'Objects'; Title = 'All objects'; Menu = ''; SubMenu = '' }))
    foreach ($menu in @(New-IbrViewerMenuTree -Row $Backup.Rows)) {
        $item = New-IbrViewerMenuItem -Text $menu.Name -Count $menu.Count -Tag @{ Kind = 'Objects'; Title = $menu.Name; Menu = $menu.Name; SubMenu = '' }
        $item.IsExpanded = $menu.Count -gt 0
        foreach ($child in $menu.Children) { [void]$item.Items.Add((New-IbrViewerMenuItem -Text $child.Name -Count $child.Count -Tag @{ Kind = 'Objects'; Title = '{0} > {1}' -f $menu.Name, $child.Name; Menu = $menu.Name; SubMenu = $child.Name })) }
        [void]$u.MenuTree.Items.Add($item)
    }
    Show-IbrViewerPage -Name Browse
    $overview.IsSelected = $true
}

function Find-IbrViewerMenuItem {
    param([string]$Menu = '', [string]$SubMenu = '', [string]$Kind = 'Objects')
    foreach ($item in $script:Ui.MenuTree.Items) {
        if ($item.Tag.Kind -ne $Kind) { continue }
        if ($Kind -ne 'Objects' -or ($item.Tag.Menu -eq $Menu -and -not $SubMenu)) { return $item }
        if ($item.Tag.Menu -eq $Menu) { foreach ($child in $item.Items) { if ($child.Tag.SubMenu -eq $SubMenu) { $item.IsExpanded = $true; return $child } } }
    }
    return $null
}

function Show-IbrViewerNode {
    $item = $script:Ui.MenuTree.SelectedItem
    if ($null -eq $item -or $null -eq $script:State.Backup) { return }
    $u = $script:Ui
    $script:State.Node = $item.Tag
    foreach ($pair in @('Overview', 'OverviewPanel'), @('Health', 'HealthPanel'), @('Objects', 'ObjectsPanel')) { $u[$pair[1]].Visibility = $(if ($item.Tag.Kind -eq $pair[0]) { 'Visible' } else { 'Collapsed' }) }
    if ($item.Tag.Kind -ne 'Objects') { return }
    $u.ListTitleText.Text = $item.Tag.Title
    $script:State.Filling = $true
    try {
        $u.SearchBox.Text = ''
        $names = @(Select-IbrViewerRow -Row $script:State.Backup.Rows -Menu $item.Tag.Menu -SubMenu $item.Tag.SubMenu | ForEach-Object TypeName | Sort-Object -Unique)
        $u.TypeCombo.ItemsSource = @('All types') + $names
        $u.TypeCombo.SelectedIndex = 0
        $u.ShowCombo.SelectedIndex = 0
    }
    finally { $script:State.Filling = $false }
    Update-IbrViewerObjectList
}

function Update-IbrViewerObjectList {
    if ($script:State.SearchTimer) { $script:State.SearchTimer.Stop() }
    if ($null -eq $script:State.Backup -or $null -eq $script:State.Node -or $script:State.Node.Kind -ne 'Objects') { return }
    $u = $script:Ui
    $node = $script:State.Node
    $type = [string]$u.TypeCombo.SelectedItem
    $rows = @(Select-IbrViewerRow -Row $script:State.Backup.Rows -Menu $node.Menu -SubMenu $node.SubMenu -Text $u.SearchBox.Text -TypeName $(if ($type -eq 'All types') { '' } else { $type }) -Show ([string]$u.ShowCombo.SelectedItem))
    $selected = $u.ObjectsGrid.SelectedItem
    $script:State.Filling = $true
    try { Set-IbrViewerItems -Grid $u.ObjectsGrid -Items $rows; $u.ObjectsGrid.SelectedItem = $(if ($null -ne $selected -and $rows -contains $selected) { $selected } elseif ($rows.Count) { $u.ObjectsGrid.Items[0] } else { $null }) }
    finally { $script:State.Filling = $false }
    $u.ObjectCountText.Text = '{0} object(s)' -f $rows.Count
    $u.ObjectsEmptyText.Visibility = $(if ($rows.Count) { 'Collapsed' } else { 'Visible' })
    Show-IbrViewerSheet
}

function Clear-IbrViewerSheet {
    $script:State.Detail = $null
    $u = $script:Ui
    $u.SheetTitleText.Text = 'No object selected'
    foreach ($name in 'SheetOverviewGrid', 'PropertiesGrid', 'AssignmentsGrid', 'ScopeTagsGrid', 'ReferencesGrid') { $u[$name].ItemsSource = $null }
    foreach ($name in 'JsonBox', 'ValueBox') { $u[$name].Text = '' }
    $u.AssignmentsTab.Header = 'Assignments'
    $u.SheetTabs.IsEnabled = $false
    # No object is selected any more: this does not redraw a sheet.
    $u.ShowContentCheck.IsChecked = $false
    $u.ShowContentCheck.IsEnabled = $false
    $u.ContentWarning.Visibility = 'Collapsed'
}

function Show-IbrViewerSheet {
    <#
    .SYNOPSIS
        Sheet of the selected object. Scripts and custom values are hidden again for each object.
    #>
    $row = $script:Ui.ObjectsGrid.SelectedItem
    if ($null -eq $row) { Clear-IbrViewerSheet; return }
    $u = $script:Ui
    $script:State.Detail = @{ Row = $row; Detail = $script:State.Backup.Details[$row.Index]; Filled = @{} }
    $script:State.FullJson = $false
    $script:State.Filling = $true
    try { $u.ShowContentCheck.IsChecked = $false } finally { $script:State.Filling = $false }
    $u.SheetTitleText.Text = $row.Name
    $u.SheetTabs.IsEnabled = $true
    $u.ShowContentCheck.IsEnabled = $row.Readable
    $u.AssignmentsTab.Header = 'Assignments ({0})' -f $row.Assignments
    Update-IbrViewerSheetTab
}

function Update-IbrViewerSheetTab {
    <#
    .SYNOPSIS
        Fills the visible tab only, once per object.
    #>
    $sheet = $script:State.Detail
    if ($null -eq $sheet) { return }
    $u = $script:Ui
    $show = [bool]$u.ShowContentCheck.IsChecked
    $u.ContentWarning.Visibility = $(if ($show) { 'Visible' } else { 'Collapsed' })
    $tab = [string]$u.SheetTabs.SelectedItem.Tag
    if ($sheet.Filled[$tab]) { return }
    $backup = $script:State.Backup
    switch ($tab) {
        'Overview' { Set-IbrViewerItems -Grid $u.SheetOverviewGrid -Items (Get-IbrViewerOverviewRow -Row $sheet.Row -Detail $sheet.Detail -Catalog $script:State.Catalog) }
        'Properties' { $u.ValueBox.Text = ''; $u.ValueBox.Visibility = 'Collapsed'; Set-IbrViewerItems -Grid $u.PropertiesGrid -Items (Get-IbrViewerPropertyRow -Detail $sheet.Detail -ShowContent:$show -References $backup.References) }
        'Assignments' { $rows = @(Get-IbrViewerAssignmentRow -Detail $sheet.Detail -References $backup.References); Set-IbrViewerItems -Grid $u.AssignmentsGrid -Items $rows; $u.AssignmentsEmptyText.Visibility = $(if ($rows.Count) { 'Collapsed' } else { 'Visible' }) }
        'ScopeTags' { $rows = @(Get-IbrViewerScopeTagRow -Detail $sheet.Detail -References $backup.References); Set-IbrViewerItems -Grid $u.ScopeTagsGrid -Items $rows; $u.ScopeTagsEmptyText.Visibility = $(if ($rows.Count) { 'Collapsed' } else { 'Visible' }) }
        'References' { $rows = @(Get-IbrViewerReferenceRow -Backup $backup -Links $script:State.Links -Index $sheet.Row.Index); Set-IbrViewerItems -Grid $u.ReferencesGrid -Items $rows; $u.ReferencesEmptyText.Visibility = $(if ($rows.Count) { 'Collapsed' } else { 'Visible' }); $u.GoToObjectButton.IsEnabled = $false }
        'Json' { $json = Get-IbrViewerJsonText -Detail $sheet.Detail -ShowContent:$show -Full:$script:State.FullJson; $u.JsonBox.Text = $json.Text; $u.JsonBox.ScrollToHome(); $u.ShowAllJsonButton.Visibility = $(if ($json.Shortened) { 'Visible' } else { 'Collapsed' }) }
    }
    $sheet.Filled[$tab] = $true
}

function Show-IbrViewerObject {
    <#
    .SYNOPSIS
        Opens an object from a reference or from the health page.
    #>
    param([Parameter(Mandatory = $true)][int]$Index)
    if ($Index -lt 0) { return }
    $row = $script:State.Backup.Rows[$Index]
    $item = Find-IbrViewerMenuItem -Menu $row.Menu -SubMenu $row.SubMenu
    if ($item.IsSelected) { Show-IbrViewerNode } else { $item.IsSelected = $true }
    $script:Ui.ObjectsGrid.SelectedItem = $row
    $script:Ui.ObjectsGrid.ScrollIntoView($row)
}

function Show-IbrViewerPropertyValue {
    # A script or a long value does not fit in its line: it is shown in full below the table.
    $row = $script:Ui.PropertiesGrid.SelectedItem
    $long = $null -ne $row -and ($row.Value.Length -gt 90 -or $row.Value.Contains("`n"))
    $script:Ui.ValueBox.Text = $(if ($long) { $row.Value } else { '' })
    $script:Ui.ValueBox.Visibility = $(if ($long) { 'Visible' } else { 'Collapsed' })
}

#endregion

#region Decrypted folders left by a killed process

function Update-IbrViewerLeftoverBanner {
    $script:State.Leftovers = @(Get-IbrViewerLeftoverFolder)
    $count = $script:State.Leftovers.Count
    $removable = @($script:State.Leftovers | Where-Object Removable).Count
    $script:Ui.LeftoverBanner.Visibility = $(if ($count) { 'Visible' } else { 'Collapsed' })
    $script:Ui.LeftoverText.Text = '{0} temporary folder(s) of an opening or a backup that did not end can hold clear files. {1} can be removed (older than 24 hours).' -f $count, $removable
    $script:Ui.RemoveLeftoverButton.IsEnabled = $removable -gt 0
}

function Remove-IbrViewerLeftover {
    $folders = @($script:State.Leftovers | Where-Object Removable)
    if (-not $folders.Count) { return }
    $text = "Overwrite and remove these temporary folders? This cannot be undone. The backups themselves are not touched.`n`n{0}" -f (@($folders | ForEach-Object { '{0}  ({1:yyyy-MM-dd HH:mm} UTC)' -f $_.Path, $_.TimeUtc }) -join "`n")
    if ((Show-IbrViewerMessage -Text $text -Icon Question -Buttons YesNo) -ne 'Yes') { return }
    $failed = 0
    foreach ($folder in $folders) {
        try { Remove-IbrViewerLeftoverFolder -Path $folder.Path -Confirm:$false; Write-IbrLog ('Temporary folder removed: {0}' -f $folder.Path) }
        catch { $failed++; Write-IbrViewerError ('Temporary folder not removed: {0}' -f $_.Exception.Message) }
    }
    Update-IbrViewerLeftoverBanner
    $script:Ui.StatusText.Text = '{0} temporary folder(s) removed, {1} not removed' -f ($folders.Count - $failed), $failed
}

#endregion

#region Window

$script:ViewerXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Smart Intune Backup &amp; Recovery - Viewer" Width="1360" Height="900" MinWidth="880" MinHeight="540"
        WindowStartupLocation="CenterScreen" Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IBR-THEME-->
        <!-- State of a comparison: the word says it, the color only helps. -->
        <Style x:Key="CompareState" TargetType="TextBlock" BasedOn="{StaticResource GridText}">
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Style.Triggers>
                <Trigger Property="Text" Value="Added"><Setter Property="Foreground" Value="{StaticResource Ibr.SuccessText}"/></Trigger>
                <Trigger Property="Text" Value="Removed"><Setter Property="Foreground" Value="{StaticResource Ibr.Danger}"/></Trigger>
                <Trigger Property="Text" Value="Changed"><Setter Property="Foreground" Value="{StaticResource Ibr.WarningText}"/></Trigger>
                <Trigger Property="Text" Value="Not compared"><Setter Property="Foreground" Value="{StaticResource Ibr.Danger}"/></Trigger>
            </Style.Triggers>
        </Style>
    </Window.Resources>
    <DockPanel Background="{StaticResource Ibr.Page}">
        <Border x:Name="HeaderCard" DockPanel.Dock="Top" Style="{StaticResource Card}" Margin="12,12,12,8" Padding="14,8">
            <DockPanel>
                <Border x:Name="HeaderLogoFrame" DockPanel.Dock="Right" Background="{StaticResource Ibr.SurfaceAlt}" BorderBrush="{StaticResource Ibr.Border}" BorderThickness="1" CornerRadius="8" Padding="10,4" VerticalAlignment="Center">
                    <Image x:Name="HeaderLogo" Height="44" RenderOptions.BitmapScalingMode="HighQuality" AutomationProperties.Name="WorkplaceCloudHub"/>
                </Border>
                <StackPanel VerticalAlignment="Center" Margin="0,0,12,0">
                    <WrapPanel>
                        <Border Style="{StaticResource Pill}" Margin="0,0,10,0"><TextBlock Text="Backup viewer"/></Border>
                        <TextBlock Text="Smart Intune Backup &amp; Recovery" Style="{StaticResource AppTitle}" FontSize="20" Margin="0,0,10,0"/>
                        <Border Style="{StaticResource PillSuccess}" Margin="0,0,10,0"><TextBlock Text="Offline, read only"/></Border>
                        <TextBlock x:Name="VersionText" Foreground="{StaticResource Ibr.Muted}" VerticalAlignment="Center"/>
                    </WrapPanel>
                    <TextBlock x:Name="HeaderSubtitle" Text="Browse a saved Intune configuration" Foreground="{StaticResource Ibr.Muted}" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
                </StackPanel>
            </DockPanel>
        </Border>
        <Border x:Name="DemoBanner" DockPanel.Dock="Top" Background="{StaticResource Ibr.AccentSoft}" BorderBrush="{StaticResource Ibr.AccentSoftBorder}" BorderThickness="1" CornerRadius="8" Margin="12,0,12,8" Padding="14,6" Visibility="Collapsed">
            <TextBlock x:Name="DemoText" TextWrapping="Wrap" Foreground="{StaticResource Ibr.AccentText}"/>
        </Border>
        <Border x:Name="LeftoverBanner" KeyboardNavigation.TabIndex="1" KeyboardNavigation.TabNavigation="Local" DockPanel.Dock="Top" Background="{StaticResource Ibr.WarningSoft}" BorderBrush="{StaticResource Ibr.WarningText}" BorderThickness="1" CornerRadius="8" Margin="12,0,12,8" Padding="14,6" Visibility="Collapsed">
            <DockPanel>
                <Button x:Name="RemoveLeftoverButton" DockPanel.Dock="Right" Content="Remove..." Margin="10,0,0,0"/>
                <TextBlock x:Name="LeftoverText" TextWrapping="Wrap" VerticalAlignment="Center" Foreground="{StaticResource Ibr.WarningText}"/>
            </DockPanel>
        </Border>
        <Border x:Name="BackupBar" KeyboardNavigation.TabIndex="1" KeyboardNavigation.TabNavigation="Local" DockPanel.Dock="Top" Style="{StaticResource Card}" Margin="12,0,12,8" Padding="14,8" Visibility="Collapsed">
            <DockPanel>
                <Button x:Name="ChangeBackupButton" DockPanel.Dock="Right" Content="Change backup" Margin="12,0,0,0" VerticalAlignment="Center"/>
                <WrapPanel VerticalAlignment="Center">
                    <TextBlock x:Name="BackupTitleText" FontSize="15" FontWeight="SemiBold" TextTrimming="CharacterEllipsis" MaxWidth="520" VerticalAlignment="Center" Margin="0,2,14,2"/>
                    <WrapPanel VerticalAlignment="Center">
                        <Border x:Name="IntegrityPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="IntegrityPillText"/></Border>
                        <Border x:Name="StatusPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="StatusPillText"/></Border>
                        <Border x:Name="ProblemPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="ProblemPillText"/></Border>
                        <Border x:Name="EncryptedPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="EncryptedPillText"/></Border>
                        <Border x:Name="SecretPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="SecretPillText"/></Border>
                        <Border x:Name="LimitPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="LimitPillText"/></Border>
                    </WrapPanel>
                </WrapPanel>
            </DockPanel>
        </Border>
        <Border DockPanel.Dock="Bottom" Style="{StaticResource Card}" Margin="12,0,12,12" Padding="14,8">
            <DockPanel>
                <DockPanel DockPanel.Dock="Top">
                    <StackPanel Orientation="Horizontal" DockPanel.Dock="Right">
                        <Button x:Name="ToggleLogButton" Content="Show log"/>
                        <Button x:Name="OpenLogFolderButton" Content="Log folder" Margin="0"/>
                    </StackPanel>
                    <ProgressBar x:Name="OperationProgress" AutomationProperties.Name="Progress of the operation" DockPanel.Dock="Right" Width="140" Margin="10,0,14,0" VerticalAlignment="Center" Visibility="Hidden"/>
                    <TextBlock x:Name="StatusText" Text="Ready" VerticalAlignment="Center" TextTrimming="CharacterEllipsis" Foreground="{StaticResource Ibr.Muted}" AutomationProperties.LiveSetting="Polite"/>
                </DockPanel>
                <TextBox x:Name="LogTextBox" Height="130" Margin="0,8,0,0" Visibility="Collapsed" IsReadOnly="True" FontFamily="Consolas" FontSize="12" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" TextWrapping="NoWrap" VerticalContentAlignment="Top" AutomationProperties.Name="Log"/>
            </DockPanel>
        </Border>
        <Grid Margin="12,0,12,8" KeyboardNavigation.TabIndex="2" KeyboardNavigation.TabNavigation="Local">
            <Border x:Name="BackupsPage" Style="{StaticResource Card}" Margin="0">
                <DockPanel>
                    <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                        <WrapPanel DockPanel.Dock="Right">
                            <Button x:Name="ReturnButton" Content="Back to the opened backup" Visibility="Collapsed"/>
                            <Button x:Name="RefreshBackupsButton" Content="Refresh" ToolTip="F5"/>
                            <Button x:Name="BrowseRootButton" Content="Choose folder..." ToolTip="Folder that holds your backups, or one backup folder"/>
                            <Button x:Name="CompareBackupsButton" Content="Compare two backups..." ToolTip="Objects added, removed and changed between two backups"/>
                            <Button x:Name="OpenFileButton" Content="Open file..." ToolTip="An encrypted backup file (.ibrenc)"/>
                            <Button x:Name="OpenBackupButton" Content="Open" Style="{StaticResource PrimaryButton}" Margin="0"/>
                        </WrapPanel>
                        <StackPanel VerticalAlignment="Center" Margin="0,0,12,0">
                            <TextBlock Text="Choose a backup" Style="{StaticResource SectionTitle}" Margin="0"/>
                            <TextBlock x:Name="BackupRootText" Foreground="{StaticResource Ibr.Muted}" TextTrimming="CharacterEllipsis" ToolTip="{Binding Text, RelativeSource={RelativeSource Self}}"/>
                        </StackPanel>
                    </DockPanel>
                    <TextBlock x:Name="BackupsCountText" DockPanel.Dock="Bottom" Foreground="{StaticResource Ibr.Muted}" Margin="0,8,0,0"/>
                    <Grid>
                        <DataGrid x:Name="BackupsGrid" IsReadOnly="True" AutomationProperties.Name="Backups">
                            <DataGrid.Columns>
                                <DataGridTextColumn Header="Created (UTC)" Binding="{Binding Created}" Width="130"/>
                                <DataGridTextColumn Header="Tenant" Binding="{Binding TenantName}" Width="160"/>
                                <DataGridTextColumn Header="Tenant id" Binding="{Binding TenantId}" Width="270"/>
                                <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="170"/>
                                <DataGridTextColumn Header="Objects" Binding="{Binding Objects}" Width="70"/>
                                <DataGridTemplateColumn Header="Encrypted" SortMemberPath="Encrypted" Width="80"><DataGridTemplateColumn.CellTemplate><DataTemplate><CheckBox IsChecked="{Binding Encrypted, Mode=OneWay}" Style="{StaticResource GridCheckBox}"/></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
                                <DataGridTemplateColumn Header="Secrets" SortMemberPath="Secrets" Width="70"><DataGridTemplateColumn.CellTemplate><DataTemplate><CheckBox IsChecked="{Binding Secrets, Mode=OneWay}" Style="{StaticResource GridCheckBox}"/></DataTemplate></DataGridTemplateColumn.CellTemplate></DataGridTemplateColumn>
                                <DataGridTextColumn Header="Backup" Binding="{Binding Name}" Width="*" MinWidth="180"/>
                            </DataGrid.Columns>
                        </DataGrid>
                        <TextBlock x:Name="BackupsEmptyText" Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" TextAlignment="Center" TextWrapping="Wrap" Foreground="{StaticResource Ibr.Muted}" Text="No backup in this folder. Choose the folder that holds your backups, or open an encrypted backup file."/>
                    </Grid>
                </DockPanel>
            </Border>
            <Grid x:Name="BrowsePage" Visibility="Collapsed">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="250" MinWidth="180"/>
                    <ColumnDefinition Width="10"/>
                    <ColumnDefinition Width="*" MinWidth="420"/>
                </Grid.ColumnDefinitions>
                <Border Style="{StaticResource Card}" Margin="0" Padding="8">
                    <TreeView x:Name="MenuTree" AutomationProperties.Name="Menu"/>
                </Border>
                <GridSplitter Grid.Column="1" Width="10" HorizontalAlignment="Stretch" Background="Transparent" Focusable="False" ToolTip="Drag to resize the menu"/>
                <ScrollViewer Grid.Column="2" VerticalScrollBarVisibility="Auto" Focusable="False">
                    <Grid MinHeight="490" Height="{Binding ViewportHeight, RelativeSource={RelativeSource AncestorType=ScrollViewer}}">
                        <Grid x:Name="OverviewPanel">
                            <Grid.RowDefinitions>
                                <RowDefinition Height="2*"/>
                                <RowDefinition Height="10"/>
                                <RowDefinition Height="3*"/>
                            </Grid.RowDefinitions>
                            <Border Style="{StaticResource Card}" Margin="0">
                                <DockPanel>
                                    <TextBlock DockPanel.Dock="Top" Text="Backup" Style="{StaticResource SectionTitle}"/>
                                    <DataGrid x:Name="BackupInfoGrid" IsReadOnly="True" HeadersVisibility="None" AutomationProperties.Name="Backup information">
                                        <DataGrid.Columns>
                                            <DataGridTextColumn Header="Property" Binding="{Binding Property}" Width="180" Foreground="{StaticResource Ibr.Muted}"/>
                                            <DataGridTextColumn Header="Value" Binding="{Binding Value}" Width="*" MinWidth="200"/>
                                        </DataGrid.Columns>
                                    </DataGrid>
                                </DockPanel>
                            </Border>
                            <Border Grid.Row="2" Style="{StaticResource Card}" Margin="0">
                                <DockPanel>
                                    <TextBlock DockPanel.Dock="Top" Text="Result of the backup for each type" Style="{StaticResource SectionTitle}"/>
                                    <DataGrid x:Name="TypesGrid" IsReadOnly="True" AutomationProperties.Name="Object types">
                                        <DataGrid.Columns>
                                            <DataGridTextColumn Header="Menu" Binding="{Binding Area}" Width="230"/>
                                            <DataGridTextColumn Header="Type" Binding="{Binding Type}" Width="*" MinWidth="220"/>
                                            <DataGridTextColumn Header="Objects" Binding="{Binding Objects}" Width="70"/>
                                            <DataGridTextColumn Header="Excluded" Binding="{Binding Excluded}" Width="76"/>
                                            <DataGridTextColumn Header="Failed" Binding="{Binding Failed}" Width="64"/>
                                            <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="90"/>
                                        </DataGrid.Columns>
                                    </DataGrid>
                                </DockPanel>
                            </Border>
                        </Grid>
                        <Border x:Name="HealthPanel" Style="{StaticResource Card}" Margin="0" Visibility="Collapsed">
                            <DockPanel>
                                <TextBlock DockPanel.Dock="Top" Text="Backup health" Style="{StaticResource SectionTitle}"/>
                                <TextBlock x:Name="HealthSummaryText" DockPanel.Dock="Top" Style="{StaticResource Hint}"/>
                                <TextBlock DockPanel.Dock="Bottom" Style="{StaticResource Hint}" Margin="0,8,0,0" Text="Double-click a line, or press Enter, to open its object."/>
                                <DataGrid x:Name="HealthGrid" IsReadOnly="True" AutomationProperties.Name="Backup health">
                                    <DataGrid.Columns>
                                        <DataGridTextColumn Header="Level" Binding="{Binding Level}" Width="90"/>
                                        <DataGridTextColumn Header="Category" Binding="{Binding Category}" Width="180"/>
                                        <DataGridTextColumn Header="Object or type" Binding="{Binding Item}" Width="230"/>
                                        <DataGridTextColumn Header="Detail" Binding="{Binding Detail}" Width="*" MinWidth="260"/>
                                    </DataGrid.Columns>
                                </DataGrid>
                            </DockPanel>
                        </Border>
                        <Grid x:Name="ObjectsPanel" Visibility="Collapsed">
                            <Grid.RowDefinitions>
                                <RowDefinition Height="2*" MinHeight="200"/>
                                <RowDefinition Height="10"/>
                                <RowDefinition Height="3*" MinHeight="230"/>
                            </Grid.RowDefinitions>
                            <Border Style="{StaticResource Card}" Margin="0">
                                <DockPanel>
                                    <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                                        <TextBlock x:Name="ObjectCountText" DockPanel.Dock="Right" Foreground="{StaticResource Ibr.Muted}" VerticalAlignment="Center"/>
                                        <TextBlock x:Name="ListTitleText" Style="{StaticResource SectionTitle}" Margin="0" TextTrimming="CharacterEllipsis"/>
                                    </DockPanel>
                                    <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8" KeyboardNavigation.TabNavigation="Local">
                                        <ComboBox x:Name="ShowCombo" TabIndex="3" DockPanel.Dock="Right" Width="165" AutomationProperties.Name="Show"/>
                                        <ComboBox x:Name="TypeCombo" TabIndex="2" DockPanel.Dock="Right" Width="175" Margin="0,0,8,0" AutomationProperties.Name="Type"/>
                                        <Label Content="_Search" Target="{Binding ElementName=SearchBox}" Padding="0" VerticalAlignment="Center" Margin="0,0,8,0" Foreground="{StaticResource Ibr.Muted}"/>
                                        <TextBox x:Name="SearchBox" TabIndex="1" Margin="0,0,8,0" ToolTip="Name, id or description (Ctrl+F). Escape clears it." AutomationProperties.Name="Search by name, id or description"/>
                                    </DockPanel>
                                    <Grid>
                                        <DataGrid x:Name="ObjectsGrid" IsReadOnly="True" AutomationProperties.Name="Objects">
                                            <DataGrid.Columns>
                                                <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="*" MinWidth="170"/>
                                                <DataGridTextColumn Header="Type" Binding="{Binding TypeName}" Width="190"/>
                                                <DataGridTextColumn Header="Assigned" Binding="{Binding Assignments}" Width="78"/>
                                                <DataGridTextColumn Header="Note" Binding="{Binding State}" Width="108"/>
                                                <DataGridTextColumn Header="Modified (UTC)" Binding="{Binding Modified}" Width="130"/>
                                            </DataGrid.Columns>
                                        </DataGrid>
                                        <TextBlock x:Name="ObjectsEmptyText" Text="No object to show here." Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}"/>
                                    </Grid>
                                </DockPanel>
                            </Border>
                            <GridSplitter Grid.Row="1" Height="10" HorizontalAlignment="Stretch" Background="Transparent" Focusable="False" ToolTip="Drag to resize the list"/>
                            <Border Grid.Row="2" Style="{StaticResource Card}" Margin="0" Padding="14,10">
                                <DockPanel>
                                    <DockPanel DockPanel.Dock="Top" Margin="0,0,0,4">
                                        <CheckBox x:Name="ShowContentCheck" DockPanel.Dock="Right" Content="Show content" VerticalAlignment="Center" Margin="12,0,0,0" ToolTip="Show the scripts, OMA-URI values, app configuration values and command lines of this object. Recognized secrets stay hidden."/>
                                        <TextBlock x:Name="SheetTitleText" Style="{StaticResource SectionTitle}" Margin="0" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" ToolTip="{Binding Text, RelativeSource={RelativeSource Self}}"/>
                                    </DockPanel>
                                    <Border x:Name="ContentWarning" DockPanel.Dock="Top" Background="{StaticResource Ibr.WarningSoft}" CornerRadius="6" Padding="10,4" Margin="0,2,0,4" Visibility="Collapsed">
                                        <TextBlock TextWrapping="Wrap" Foreground="{StaticResource Ibr.WarningText}" Text="Scripts and custom values are shown: they can hold a secret typed by an administrator that the tool cannot recognize."/>
                                    </Border>
                                    <TabControl x:Name="SheetTabs" AutomationProperties.Name="Details of the object">
                                        <TabItem Header="Overview" Tag="Overview">
                                            <DataGrid x:Name="SheetOverviewGrid" IsReadOnly="True" HeadersVisibility="None" AutomationProperties.Name="Overview of the object">
                                                <DataGrid.Columns>
                                                    <DataGridTextColumn Header="Property" Binding="{Binding Property}" Width="190" Foreground="{StaticResource Ibr.Muted}"/>
                                                    <DataGridTextColumn Header="Value" Binding="{Binding Value}" Width="*" MinWidth="200"/>
                                                </DataGrid.Columns>
                                            </DataGrid>
                                        </TabItem>
                                        <TabItem Header="Properties" Tag="Properties">
                                            <DockPanel>
                                                <TextBox x:Name="ValueBox" DockPanel.Dock="Bottom" Height="84" Margin="0,8,0,0" Visibility="Collapsed" IsReadOnly="True" TextWrapping="Wrap" FontFamily="Consolas" FontSize="12" VerticalScrollBarVisibility="Auto" VerticalContentAlignment="Top" AutomationProperties.Name="Full value"/>
                                                <DataGrid x:Name="PropertiesGrid" IsReadOnly="True" AutomationProperties.Name="Properties">
                                                    <DataGrid.Columns>
                                                        <DataGridTextColumn Header="Property" Binding="{Binding Property}" Width="2*" MinWidth="220"/>
                                                        <DataGridTextColumn Header="Value" Binding="{Binding Value}" Width="3*" MinWidth="220"/>
                                                    </DataGrid.Columns>
                                                </DataGrid>
                                            </DockPanel>
                                        </TabItem>
                                        <TabItem x:Name="AssignmentsTab" Header="Assignments" Tag="Assignments">
                                            <Grid>
                                                <DataGrid x:Name="AssignmentsGrid" IsReadOnly="True" AutomationProperties.Name="Assignments">
                                                    <DataGrid.Columns>
                                                        <DataGridTextColumn Header="Mode" Binding="{Binding Mode}" Width="80"/>
                                                        <DataGridTextColumn Header="Target" Binding="{Binding Target}" Width="*" MinWidth="180"/>
                                                        <DataGridTextColumn Header="Intent" Binding="{Binding Intent}" Width="90"/>
                                                        <DataGridTextColumn Header="Filter" Binding="{Binding Filter}" Width="180"/>
                                                        <DataGridTextColumn Header="Filter mode" Binding="{Binding FilterMode}" Width="86"/>
                                                        <DataGridTextColumn Header="Group id" Binding="{Binding TargetId}" Width="270"/>
                                                    </DataGrid.Columns>
                                                </DataGrid>
                                                <TextBlock x:Name="AssignmentsEmptyText" Text="Not assigned." Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}"/>
                                            </Grid>
                                        </TabItem>
                                        <TabItem Header="Scope tags" Tag="ScopeTags">
                                            <Grid>
                                                <DataGrid x:Name="ScopeTagsGrid" IsReadOnly="True" AutomationProperties.Name="Scope tags">
                                                    <DataGrid.Columns>
                                                        <DataGridTextColumn Header="Scope tag" Binding="{Binding Name}" Width="*" MinWidth="200"/>
                                                        <DataGridTextColumn Header="Id" Binding="{Binding Id}" Width="120"/>
                                                    </DataGrid.Columns>
                                                </DataGrid>
                                                <TextBlock x:Name="ScopeTagsEmptyText" Text="No scope tag saved for this object." Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}"/>
                                            </Grid>
                                        </TabItem>
                                        <TabItem Header="References" Tag="References">
                                            <DockPanel>
                                                <Button x:Name="GoToObjectButton" DockPanel.Dock="Bottom" Content="Go to object" HorizontalAlignment="Left" Margin="0,8,0,0" IsEnabled="False"/>
                                                <Grid>
                                                    <DataGrid x:Name="ReferencesGrid" IsReadOnly="True" AutomationProperties.Name="References">
                                                        <DataGrid.Columns>
                                                            <DataGridTextColumn Header="Link" Binding="{Binding Direction}" Width="70"/>
                                                            <DataGridTextColumn Header="Kind" Binding="{Binding Kind}" Width="170"/>
                                                            <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="*" MinWidth="180"/>
                                                            <DataGridTextColumn Header="Id" Binding="{Binding Id}" Width="270"/>
                                                            <DataGridTextColumn Header="Property" Binding="{Binding Where}" Width="190"/>
                                                        </DataGrid.Columns>
                                                    </DataGrid>
                                                    <TextBlock x:Name="ReferencesEmptyText" Text="No reference." Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}"/>
                                                </Grid>
                                            </DockPanel>
                                        </TabItem>
                                        <TabItem Header="JSON" Tag="Json">
                                            <DockPanel>
                                                <WrapPanel DockPanel.Dock="Bottom" Margin="0,8,0,0">
                                                    <Button x:Name="CopyJsonButton" Content="Copy" ToolTip="Copy the text shown, hidden values stay hidden"/>
                                                    <Button x:Name="ShowAllJsonButton" Content="Show all" ToolTip="Show the folded values and the whole text" Visibility="Collapsed"/>
                                                </WrapPanel>
                                                <TextBox x:Name="JsonBox" IsReadOnly="True" IsUndoEnabled="False" FontFamily="Consolas" FontSize="12" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" VerticalContentAlignment="Top" AutomationProperties.Name="JSON of the object"/>
                                            </DockPanel>
                                        </TabItem>
                                    </TabControl>
                                </DockPanel>
                            </Border>
                        </Grid>
                    </Grid>
                </ScrollViewer>
            </Grid>
            <Grid x:Name="ComparePage" Visibility="Collapsed">
                <Border x:Name="CompareSetup" Style="{StaticResource Card}" Margin="0" VerticalAlignment="Top">
                    <StackPanel>
                        <TextBlock Text="Compare two backups" Style="{StaticResource SectionTitle}"/>
                        <TextBlock x:Name="CompareHintText" Style="{StaticResource Hint}"/>
                        <Grid>
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="Auto"/>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="Auto"/>
                            </Grid.ColumnDefinitions>
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                            </Grid.RowDefinitions>
                            <Label Content="_First backup (older)" Target="{Binding ElementName=FirstBackupCombo}" Padding="0" Margin="0,0,12,0" VerticalAlignment="Center"/>
                            <ComboBox x:Name="FirstBackupCombo" Grid.Column="1" Margin="0,4,8,4" AutomationProperties.Name="First backup"/>
                            <Button x:Name="FirstFileButton" Grid.Column="2" Content="File..." Margin="0,4" ToolTip="Add an encrypted backup file, or the manifest.json of a backup folder" AutomationProperties.Name="Add a file for the first backup"/>
                            <Label Grid.Row="1" Content="_Second backup (newer)" Target="{Binding ElementName=SecondBackupCombo}" Padding="0" Margin="0,0,12,0" VerticalAlignment="Center"/>
                            <ComboBox x:Name="SecondBackupCombo" Grid.Row="1" Grid.Column="1" Margin="0,4,8,4" AutomationProperties.Name="Second backup"/>
                            <Button x:Name="SecondFileButton" Grid.Row="1" Grid.Column="2" Content="File..." Margin="0,4" ToolTip="Add an encrypted backup file, or the manifest.json of a backup folder" AutomationProperties.Name="Add a file for the second backup"/>
                        </Grid>
                        <WrapPanel Margin="0,10,0,0">
                            <Button x:Name="RunCompareButton" Content="Compare" Style="{StaticResource PrimaryButton}" MinWidth="96" IsEnabled="False"/>
                            <Button x:Name="SwapBackupsButton" Content="Swap" ToolTip="Exchange the first and the second backup" IsEnabled="False"/>
                            <Button x:Name="CompareBackButton" Content="Back to the backups"/>
                        </WrapPanel>
                    </StackPanel>
                </Border>
                <DockPanel x:Name="CompareResult" Visibility="Collapsed">
                    <Border DockPanel.Dock="Top" Style="{StaticResource Card}" Margin="0,0,0,8" Padding="14,8">
                        <DockPanel>
                            <WrapPanel DockPanel.Dock="Right" VerticalAlignment="Center" Margin="12,0,0,0">
                                <Button x:Name="SaveReportButton" Content="Save report..." ToolTip="Names and property paths, without any value"/>
                                <Button x:Name="ChangeCompareButton" Content="Change backups" Margin="0"/>
                            </WrapPanel>
                            <StackPanel>
                                <TextBlock x:Name="CompareTitleText" FontSize="15" FontWeight="SemiBold" TextTrimming="CharacterEllipsis"/>
                                <WrapPanel Margin="0,4,0,0">
                                    <Border x:Name="ChangedPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="ChangedPillText"/></Border>
                                    <Border x:Name="AddedPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="AddedPillText"/></Border>
                                    <Border x:Name="RemovedPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="RemovedPillText"/></Border>
                                    <Border x:Name="NotComparedPill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="NotComparedPillText"/></Border>
                                    <Border x:Name="SamePill" Style="{StaticResource Pill}" Margin="0,2,6,2"><TextBlock x:Name="SamePillText"/></Border>
                                </WrapPanel>
                            </StackPanel>
                        </DockPanel>
                    </Border>
                    <Border x:Name="CompareNotes" DockPanel.Dock="Top" Background="{StaticResource Ibr.WarningSoft}" CornerRadius="8" Padding="12,6" Margin="0,0,0,8" Visibility="Collapsed">
                        <ScrollViewer MaxHeight="72" VerticalScrollBarVisibility="Auto" Focusable="False"><TextBlock x:Name="CompareNotesText" TextWrapping="Wrap" Foreground="{StaticResource Ibr.WarningText}"/></ScrollViewer>
                    </Border>
                    <Grid>
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="250" MinWidth="180"/>
                            <ColumnDefinition Width="10"/>
                            <ColumnDefinition Width="*" MinWidth="420"/>
                        </Grid.ColumnDefinitions>
                        <Border Style="{StaticResource Card}" Margin="0" Padding="8">
                            <TreeView x:Name="CompareTree" AutomationProperties.Name="Differences by menu"/>
                        </Border>
                        <GridSplitter Grid.Column="1" Width="10" HorizontalAlignment="Stretch" Background="Transparent" Focusable="False" ToolTip="Drag to resize the menu"/>
                        <ScrollViewer Grid.Column="2" VerticalScrollBarVisibility="Auto" Focusable="False">
                            <Grid MinHeight="490" Height="{Binding ViewportHeight, RelativeSource={RelativeSource AncestorType=ScrollViewer}}">
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="*" MinHeight="200"/>
                                    <RowDefinition Height="10"/>
                                    <RowDefinition Height="*" MinHeight="230"/>
                                </Grid.RowDefinitions>
                                <Border Style="{StaticResource Card}" Margin="0">
                                    <DockPanel>
                                        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                                            <TextBlock x:Name="CompareCountText" DockPanel.Dock="Right" Foreground="{StaticResource Ibr.Muted}" VerticalAlignment="Center"/>
                                            <TextBlock x:Name="CompareListTitleText" Style="{StaticResource SectionTitle}" Margin="0" TextTrimming="CharacterEllipsis"/>
                                        </DockPanel>
                                        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8" KeyboardNavigation.TabNavigation="Local">
                                            <ComboBox x:Name="CompareShowCombo" TabIndex="2" DockPanel.Dock="Right" Width="165" AutomationProperties.Name="Show"/>
                                            <Label Content="_Search" Target="{Binding ElementName=CompareSearchBox}" Padding="0" VerticalAlignment="Center" Margin="0,0,8,0" Foreground="{StaticResource Ibr.Muted}"/>
                                            <TextBox x:Name="CompareSearchBox" TabIndex="1" Margin="0,0,8,0" ToolTip="Name or id (Ctrl+F). Escape clears it." AutomationProperties.Name="Search by name or id"/>
                                        </DockPanel>
                                        <Grid>
                                            <DataGrid x:Name="CompareGrid" IsReadOnly="True" AutomationProperties.Name="Compared objects">
                                                <DataGrid.Columns>
                                                    <DataGridTextColumn Header="State" Binding="{Binding State}" Width="105"/>
                                                    <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="*" MinWidth="170"/>
                                                    <DataGridTextColumn Header="Type" Binding="{Binding TypeName}" Width="190"/>
                                                    <DataGridTextColumn Header="Differences" Binding="{Binding Changes}" Width="90"/>
                                                    <DataGridTextColumn Header="Matched by" Binding="{Binding MatchedBy}" Width="90"/>
                                                </DataGrid.Columns>
                                            </DataGrid>
                                            <TextBlock x:Name="CompareEmptyText" Text="No object to show here." Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}"/>
                                        </Grid>
                                    </DockPanel>
                                </Border>
                                <GridSplitter Grid.Row="1" Height="10" HorizontalAlignment="Stretch" Background="Transparent" Focusable="False" ToolTip="Drag to resize the list"/>
                                <Border Grid.Row="2" Style="{StaticResource Card}" Margin="0" Padding="14,10">
                                    <DockPanel>
                                        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,4">
                                            <WrapPanel DockPanel.Dock="Right" Margin="12,0,0,0" VerticalAlignment="Center">
                                                <CheckBox x:Name="CompareAllCheck" Content="Show unchanged" VerticalAlignment="Center" Margin="0,0,14,0" ToolTip="Also list the properties that are the same on both sides"/>
                                                <CheckBox x:Name="CompareContentCheck" Content="Show content" VerticalAlignment="Center" ToolTip="Show the scripts and custom values of this object. Recognized secret values stay hidden."/>
                                            </WrapPanel>
                                            <TextBlock x:Name="CompareSheetTitleText" Style="{StaticResource SectionTitle}" Margin="0" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" ToolTip="{Binding Text, RelativeSource={RelativeSource Self}}"/>
                                        </DockPanel>
                                        <Border x:Name="CompareContentWarning" DockPanel.Dock="Top" Background="{StaticResource Ibr.WarningSoft}" CornerRadius="6" Padding="10,4" Margin="0,2,0,4" Visibility="Collapsed">
                                            <TextBlock TextWrapping="Wrap" Foreground="{StaticResource Ibr.WarningText}" Text="Scripts and custom values are shown: they can hold a secret typed by an administrator that the tool cannot recognize."/>
                                        </Border>
                                        <TabControl x:Name="CompareTabs" AutomationProperties.Name="Differences of the object">
                                            <TabItem Header="Properties" Tag="Properties">
                                                <DockPanel>
                                                    <Grid x:Name="CompareValues" DockPanel.Dock="Bottom" Height="92" Margin="0,8,0,0" Visibility="Collapsed">
                                                        <Grid.ColumnDefinitions>
                                                            <ColumnDefinition Width="*"/>
                                                            <ColumnDefinition Width="8"/>
                                                            <ColumnDefinition Width="*"/>
                                                        </Grid.ColumnDefinitions>
                                                        <TextBox x:Name="CompareFirstBox" IsReadOnly="True" TextWrapping="Wrap" FontFamily="Consolas" FontSize="12" VerticalScrollBarVisibility="Auto" VerticalContentAlignment="Top" AutomationProperties.Name="Full value in the first backup"/>
                                                        <TextBox x:Name="CompareSecondBox" Grid.Column="2" IsReadOnly="True" TextWrapping="Wrap" FontFamily="Consolas" FontSize="12" VerticalScrollBarVisibility="Auto" VerticalContentAlignment="Top" AutomationProperties.Name="Full value in the second backup"/>
                                                    </Grid>
                                                    <Grid>
                                                        <DataGrid x:Name="ComparePropertiesGrid" IsReadOnly="True" AutomationProperties.Name="Properties side by side">
                                                            <DataGrid.Columns>
                                                                <DataGridTextColumn Header="State" Binding="{Binding State}" Width="85"/>
                                                                <DataGridTextColumn Header="Property" Binding="{Binding Property}" Width="2*" MinWidth="170"/>
                                                                <DataGridTextColumn x:Name="CompareFirstColumn" Header="First" Binding="{Binding First}" Width="2*" MinWidth="150"/>
                                                                <DataGridTextColumn x:Name="CompareSecondColumn" Header="Second" Binding="{Binding Second}" Width="2*" MinWidth="150"/>
                                                            </DataGrid.Columns>
                                                        </DataGrid>
                                                        <TextBlock x:Name="CompareMessageText" Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" TextWrapping="Wrap" TextAlignment="Center" Margin="20,30,20,0" Foreground="{StaticResource Ibr.Muted}"/>
                                                    </Grid>
                                                </DockPanel>
                                            </TabItem>
                                            <TabItem x:Name="CompareAssignmentsTab" Header="Assignments" Tag="Assignments">
                                                <Grid>
                                                    <DataGrid x:Name="CompareAssignmentsGrid" IsReadOnly="True" AutomationProperties.Name="Assignments side by side">
                                                        <DataGrid.Columns>
                                                            <DataGridTextColumn Header="State" Binding="{Binding State}" Width="105"/>
                                                            <DataGridTextColumn Header="Backup" Binding="{Binding Side}" Width="70"/>
                                                            <DataGridTextColumn Header="Mode" Binding="{Binding Mode}" Width="80"/>
                                                            <DataGridTextColumn Header="Target" Binding="{Binding Target}" Width="*" MinWidth="170"/>
                                                            <DataGridTextColumn Header="Intent" Binding="{Binding Intent}" Width="90"/>
                                                            <DataGridTextColumn Header="Filter" Binding="{Binding Filter}" Width="180"/>
                                                            <DataGridTextColumn Header="Changed content" Binding="{Binding Detail}" Width="180"/>
                                                        </DataGrid.Columns>
                                                    </DataGrid>
                                                    <TextBlock x:Name="CompareAssignmentsEmptyText" Text="No assignment on either side." Visibility="Collapsed" HorizontalAlignment="Center" VerticalAlignment="Center" Foreground="{StaticResource Ibr.Muted}"/>
                                                </Grid>
                                            </TabItem>
                                        </TabControl>
                                    </DockPanel>
                                </Border>
                            </Grid>
                        </ScrollViewer>
                    </Grid>
                </DockPanel>
            </Grid>
        </Grid>
    </DockPanel>
</Window>
'@

function Initialize-IbrViewerWindow {
    $window = New-IbrGuiThemedWindow -Xaml $script:ViewerXaml
    $script:Ui = @{ Window = $window }
    foreach ($match in [regex]::Matches($script:ViewerXaml, 'x:Name="([^"]+)"')) { $script:Ui[$match.Groups[1].Value] = $window.FindName($match.Groups[1].Value) }
    $u = $script:Ui
    foreach ($control in @($u.Values)) { if ($control -is [Windows.Controls.DataGrid]) { Initialize-IbrGuiGrid -Grid $control } }
    foreach ($name in 'CompareGrid', 'ComparePropertiesGrid', 'CompareAssignmentsGrid') { $u[$name].Columns[0].ElementStyle = $window.FindResource('CompareState') }
    $window.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri](Join-Path $script:AppRoot 'UI\WorkplaceCloudHub.ico'))
    $u.VersionText.Text = 'Version ' + (Get-IbrToolInfo).ToolVersion
    $u.HeaderLogo.Source = [Windows.Media.Imaging.BitmapFrame]::Create([Uri](Join-Path $script:AppRoot 'UI\WorkplaceCloudHub-lockup-WPF.png'))
    $area = [Windows.SystemParameters]::WorkArea
    $window.Width = [math]::Max($window.MinWidth, [math]::Min($window.Width, $area.Width))
    $window.Height = [math]::Max($window.MinHeight, [math]::Min($window.Height, $area.Height))
    if ($CaptureWidth) { $window.Width = $CaptureWidth }
    if ($CaptureHeight) { $window.Height = $CaptureHeight }
    $u.ShowCombo.ItemsSource = @('All objects', 'With notes or problems', 'With missing secrets', 'Assigned', 'Not assigned')
    $u.ShowCombo.SelectedIndex = 0
    $u.CompareShowCombo.ItemsSource = @('Differences', 'Changed', 'Added', 'Removed', 'Not compared', 'Same', 'All objects')
    $u.CompareShowCombo.SelectedIndex = 0
    # A tab control that was never displayed has no selected tab.
    $u.SheetTabs.SelectedIndex = 0
    $u.CompareTabs.SelectedIndex = 0
    if ($Demo) {
        $u.DemoBanner.Visibility = 'Visible'
        $u.DemoText.Text = 'Demonstration mode: fictional backups. Password of the encrypted one: {0}' -f $script:State.DemoText
    }
    Clear-IbrViewerSheet
    Clear-IbrViewerCompareSheet
    Register-IbrViewerEventHandler
    Register-IbrViewerCompareHandler
    return $window
}

function Update-IbrViewerHeader {
    # A low window keeps its height for the list and the sheet.
    $compact = $script:Ui.Window.ActualHeight -lt 700
    $script:Ui.HeaderLogoFrame.Visibility = $script:Ui.HeaderSubtitle.Visibility = $(if ($compact) { 'Collapsed' } else { 'Visible' })
    $script:Ui.HeaderCard.Margin = $(if ($compact) { '12,8,12,6' } else { '12,12,12,8' })
    $script:Ui.HeaderCard.Padding = $(if ($compact) { '14,4' } else { '14,8' })
}

function Register-IbrViewerEventHandler {
    $u = $script:Ui
    $u.RefreshBackupsButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'List backups' -ScriptBlock { Update-IbrViewerBackupList } })
    $u.OpenBackupButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Open backup' -ScriptBlock { Open-IbrViewerSelection } })
    $u.BackupsGrid.Add_SelectionChanged({ $script:Ui.OpenBackupButton.IsEnabled = $null -ne $script:Ui.BackupsGrid.SelectedItem -and -not $script:State.Job })
    $u.BrowseRootButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Choose folder' -ScriptBlock {
                $dialog = [Microsoft.Win32.OpenFolderDialog]::new()
                $dialog.Title = 'Folder that holds your backups, or one backup folder'
                if (Test-Path -LiteralPath $script:State.BackupRoot -PathType Container) { $dialog.InitialDirectory = $script:State.BackupRoot }
                if ($dialog.ShowDialog($script:Ui.Window)) { Set-IbrViewerBackupRoot -Path $dialog.FolderName }
            } })
    $u.OpenFileButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Open file' -ScriptBlock {
                $dialog = [Microsoft.Win32.OpenFileDialog]::new()
                $dialog.Title = 'Open an encrypted backup'
                $dialog.Filter = 'Encrypted backup (*.ibrenc)|*.ibrenc'
                if ($dialog.ShowDialog($script:Ui.Window)) { Open-IbrViewerSelection -Path $dialog.FileName }
            } })
    $u.ReturnButton.Add_Click({ Show-IbrViewerPage -Name Browse })
    $u.ChangeBackupButton.Add_Click({ Show-IbrViewerPage -Name Backups })
    $u.RemoveLeftoverButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Remove temporary folders' -ScriptBlock { Remove-IbrViewerLeftover } })
    $u.MenuTree.Add_SelectedItemChanged({ Invoke-IbrViewerGuarded -Context 'Menu' -ScriptBlock { Show-IbrViewerNode } })

    $script:State.SearchTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:State.SearchTimer.Interval = [TimeSpan]::FromMilliseconds(250)
    $script:State.SearchTimer.Add_Tick({ Invoke-IbrViewerGuarded -Context 'Search' -ScriptBlock { Update-IbrViewerObjectList } })
    $u.SearchBox.Add_TextChanged({ if (-not $script:State.Filling) { $script:State.SearchTimer.Stop(); $script:State.SearchTimer.Start() } })
    foreach ($name in 'TypeCombo', 'ShowCombo') { $u[$name].Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IbrViewerGuarded -Context 'Filter' -ScriptBlock { Update-IbrViewerObjectList } } }) }
    $u.ObjectsGrid.Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IbrViewerGuarded -Context 'Object' -ScriptBlock { Show-IbrViewerSheet } } })
    # Selections inside a tab reach the tab control too: only its own changes count.
    $u.SheetTabs.Add_SelectionChanged({ param($eventSource, $eventData) if ([object]::ReferenceEquals($eventSource, $eventData.OriginalSource)) { Invoke-IbrViewerGuarded -Context 'Object' -ScriptBlock { Update-IbrViewerSheetTab } } })
    foreach ($name in 'Checked', 'Unchecked') {
        $u.ShowContentCheck."Add_$name"({ if (-not $script:State.Filling -and $null -ne $script:State.Detail) { Invoke-IbrViewerGuarded -Context 'Show content' -ScriptBlock { $script:State.Detail.Filled.Clear(); Update-IbrViewerSheetTab } } })
    }
    $u.PropertiesGrid.Add_SelectionChanged({ Invoke-IbrViewerGuarded -Context 'Property' -ScriptBlock { Show-IbrViewerPropertyValue } })
    $u.ReferencesGrid.Add_SelectionChanged({ $row = $script:Ui.ReferencesGrid.SelectedItem; $script:Ui.GoToObjectButton.IsEnabled = $null -ne $row -and $row.Index -ge 0 })
    $u.GoToObjectButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Go to object' -ScriptBlock { if ($script:Ui.ReferencesGrid.SelectedItem) { Show-IbrViewerObject -Index $script:Ui.ReferencesGrid.SelectedItem.Index } } })
    $u.CopyJsonButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Copy' -ScriptBlock { [Windows.Clipboard]::SetText($script:Ui.JsonBox.Text); $script:Ui.StatusText.Text = 'JSON copied' } })
    $u.ShowAllJsonButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'JSON' -ScriptBlock { $script:State.FullJson = $true; $script:State.Detail.Filled['Json'] = $false; Update-IbrViewerSheetTab } })
    $u.ToggleLogButton.Add_Click({ Set-IbrViewerLogVisible ($script:Ui.LogTextBox.Visibility -ne 'Visible') })
    $u.OpenLogFolderButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Log folder' -ScriptBlock { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f $script:State.LogFolder) } })

    # Double-click on a line, or Enter, opens it.
    $openRow = {
        param($grid)
        $row = $grid.SelectedItem
        if ($null -eq $row) { return }
        if ($grid.Name -eq 'BackupsGrid') { Open-IbrViewerSelection } elseif ($row.Index -ge 0) { Show-IbrViewerObject -Index $row.Index }
    }
    foreach ($name in 'BackupsGrid', 'HealthGrid', 'ReferencesGrid') {
        $u[$name].Add_MouseDoubleClick({
                param($eventSource, $eventData)
                # A double-click on a header or a scroll bar opens nothing.
                $element = $eventData.OriginalSource
                while ($element -is [Windows.Media.Visual] -and $element -isnot [Windows.Controls.DataGridRow] -and $element -isnot [Windows.Controls.DataGrid]) { $element = [Windows.Media.VisualTreeHelper]::GetParent($element) }
                if ($element -is [Windows.Controls.DataGridRow]) { Invoke-IbrViewerGuarded -Context 'Open' -ScriptBlock $openRow -Arguments @($eventSource) }
            }.GetNewClosure())
        $u[$name].Add_PreviewKeyDown({ param($eventSource, $eventData) if ($eventData.Key -eq 'Return') { $eventData.Handled = $true; Invoke-IbrViewerGuarded -Context 'Open' -ScriptBlock $openRow -Arguments @($eventSource) } }.GetNewClosure())
    }
    foreach ($control in @($u.Values)) {
        if ($control -isnot [Windows.Controls.DataGrid]) { continue }
        $control.Add_Sorting({ param($eventSource, $eventData) $eventData.Handled = $true; $path = [string]$eventData.Column.SortMemberPath; if ($path) { Invoke-IbrViewerGuarded -Context 'Sort' -ScriptBlock { param($grid, $sortPath) Set-IbrViewerSort -Grid $grid -Path $sortPath } -Arguments @($eventSource, $path) } })
    }
    $u.Window.Add_SizeChanged({ Update-IbrViewerHeader })
    $u.Window.Add_PreviewKeyDown({
            param($eventSource, $eventData)
            [void]$eventSource
            $browsing = $script:Ui.BrowsePage.Visibility -eq 'Visible' -and $script:Ui.ObjectsPanel.Visibility -eq 'Visible'
            $comparing = $script:Ui.ComparePage.Visibility -eq 'Visible' -and $script:Ui.CompareResult.Visibility -eq 'Visible'
            if ($comparing -and $eventData.Key -eq 'F' -and [Windows.Input.Keyboard]::Modifiers -eq 'Control') { [void]$script:Ui.CompareSearchBox.Focus(); $script:Ui.CompareSearchBox.SelectAll(); $eventData.Handled = $true }
            elseif ($comparing -and $eventData.Key -eq 'Escape' -and $script:Ui.CompareSearchBox.IsKeyboardFocused -and $script:Ui.CompareSearchBox.Text) { $script:Ui.CompareSearchBox.Text = ''; $eventData.Handled = $true }
            elseif ($eventData.Key -eq 'F' -and [Windows.Input.Keyboard]::Modifiers -eq 'Control' -and $browsing) { [void]$script:Ui.SearchBox.Focus(); $script:Ui.SearchBox.SelectAll(); $eventData.Handled = $true }
            elseif ($eventData.Key -eq 'Escape' -and $script:Ui.SearchBox.IsKeyboardFocused -and $script:Ui.SearchBox.Text) { $script:Ui.SearchBox.Text = ''; $eventData.Handled = $true }
            elseif ($eventData.Key -eq 'F5' -and $script:Ui.BackupsPage.Visibility -eq 'Visible' -and -not $script:State.Job) { Invoke-IbrViewerGuarded -Context 'List backups' -ScriptBlock { Update-IbrViewerBackupList }; $eventData.Handled = $true }
        })
}

#endregion

#region Smoke test

function Save-IbrViewerCapture {
    <#
    .SYNOPSIS
        -CaptureFolder: renders the window (demonstration data only) to <Name>.png.
    #>
    param([Parameter(Mandatory = $true)][string]$Name)
    if (-not $Demo -or -not $CaptureFolder) { return }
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

function Assert-IbrViewerSmoke { param([bool]$Condition, [string]$Text) if (-not $Condition) { throw "Smoke test: $Text" } }

function Select-IbrViewerSmokeTab { param([string]$Tag) $script:Ui.SheetTabs.SelectedItem = @($script:Ui.SheetTabs.Items | Where-Object { $_.Tag -eq $Tag })[0] }

function Initialize-IbrViewerSmokeTest {
    <#
    .SYNOPSIS
        Steps run by the timer, one at a time, when no operation is running.
    #>
    $steps = [Collections.Generic.List[scriptblock]]::new()
    if ($Demo) {
        $steps.Add({ Assert-IbrViewerSmoke ($script:Ui.BackupsGrid.Items.Count -eq 3) 'three fictional backups are expected'; Save-IbrViewerCapture '01-backups'; $script:State.Smoke.Password = 'Wrong-Password-Here'; Open-IbrViewerSelection }) # secret-scan:allow
        $steps.Add({
                Assert-IbrViewerSmoke ($script:State.LastError -like '*Wrong password*' -and $script:State.ErrorCount -eq 1) 'a wrong password must be refused'
                Assert-IbrViewerSmoke ($null -eq $script:State.Backup -and $script:Ui.BackupsPage.Visibility -eq 'Visible') 'nothing may be opened'
                $script:State.ErrorCount = 0
                $script:State.Smoke.Password = $script:State.DemoText
                Open-IbrViewerSelection
            })
        $steps.Add({
                Assert-IbrViewerSmoke ($null -ne $script:State.Backup -and $script:State.Backup.Encrypted -and $script:State.Backup.Rows.Count -gt 20) 'the encrypted backup must be open'
                Assert-IbrViewerSmoke ($script:Ui.OverviewPanel.Visibility -eq 'Visible' -and $script:Ui.TypesGrid.Items.Count -eq 41) 'the overview must list 41 types'
                Save-IbrViewerCapture '02-overview'
                (Find-IbrViewerMenuItem -Kind Health).IsSelected = $true
                Assert-IbrViewerSmoke ($script:Ui.HealthGrid.Items.Count -gt 0) 'the health page must have lines'
                Save-IbrViewerCapture '03-health'
                (Find-IbrViewerMenuItem -Menu 'Devices' -SubMenu 'Configuration').IsSelected = $true
                $script:Ui.ObjectsGrid.SelectedItem = @($script:Ui.ObjectsGrid.Items | Where-Object Name -Like '*OMA*')[0]
                Assert-IbrViewerSmoke ($script:Ui.SheetOverviewGrid.Items.Count -gt 5) 'the sheet must be filled'
                Save-IbrViewerCapture '04-object-overview'
                Select-IbrViewerSmokeTab 'Properties'
                Save-IbrViewerCapture '05-object-properties'
                Select-IbrViewerSmokeTab 'Assignments'
                Assert-IbrViewerSmoke ($script:Ui.AssignmentsGrid.Items.Count -eq 1) 'the assignment must be listed'
                Save-IbrViewerCapture '06-object-assignments'
                Select-IbrViewerSmokeTab 'ScopeTags'
                Assert-IbrViewerSmoke ($script:Ui.ScopeTagsGrid.Items.Count -eq 2) 'two scope tags are expected'
                Select-IbrViewerSmokeTab 'References'
                Save-IbrViewerCapture '07-object-references'
                Select-IbrViewerSmokeTab 'Json'
                Save-IbrViewerCapture '08-object-json'
                foreach ($show in $false, $true) {
                    $script:Ui.ShowContentCheck.IsChecked = $show
                    Assert-IbrViewerSmoke ($script:Ui.JsonBox.Text.Length -gt 100 -and $script:Ui.JsonBox.Text -notmatch 'FakeOmaSecret') 'a secret value is shown'
                }
                Save-IbrViewerCapture '09-content-shown'
                (Find-IbrViewerMenuItem -Menu '').IsSelected = $true
                $script:Ui.ObjectsGrid.SelectedItem = @($script:Ui.ObjectsGrid.Items | Where-Object Name -EQ 'Contoso LOB tool')[0]
                Select-IbrViewerSmokeTab 'Overview'
                Assert-IbrViewerSmoke (@($script:Ui.SheetOverviewGrid.Items | Where-Object { $_.Property -eq 'App package' -and $_.Value -like 'Saved*' }).Count -eq 1) 'the package of the app must be saved'
                Save-IbrViewerCapture '18-app-package'
            })
        $steps.Add({
                (Find-IbrViewerMenuItem -Menu '').IsSelected = $true
                Assert-IbrViewerSmoke (-not $script:Ui.ShowContentCheck.IsChecked) 'the content must be hidden again for another object'
                $script:Ui.SearchBox.Text = 'wallpaper'
                Update-IbrViewerObjectList
                Assert-IbrViewerSmoke ($script:Ui.ObjectsGrid.Items.Count -eq 1) 'the search must find one object'
                Select-IbrViewerSmokeTab 'Properties'
                $script:Ui.ShowContentCheck.IsChecked = $true
                $script:Ui.PropertiesGrid.SelectedItem = @($script:Ui.PropertiesGrid.Items | Where-Object Property -Like 'Script content*')[0]
                Save-IbrViewerCapture '10-search-script'
                $script:Ui.SearchBox.Text = 'nothing has this name'
                Update-IbrViewerObjectList
                Assert-IbrViewerSmoke ($null -eq $script:State.Detail) 'the sheet must be empty'
                Save-IbrViewerCapture '11-search-empty'
                Show-IbrViewerPage -Name Backups
                $script:Ui.BackupsGrid.SelectedIndex = 2
                Open-IbrViewerSelection
            })
        $steps.Add({
                Assert-IbrViewerSmoke ($null -ne $script:State.Backup -and -not $script:State.Backup.Integrity.Valid) 'the damage must be found'
                (Find-IbrViewerMenuItem -Kind Health).IsSelected = $true
                Save-IbrViewerCapture '12-damaged-health'
                Show-IbrViewerObject -Index @($script:Ui.HealthGrid.Items | Where-Object Index -GE 0)[0].Index
                Select-IbrViewerSmokeTab 'Overview'
                Assert-IbrViewerSmoke (@($script:Ui.SheetOverviewGrid.Items | Where-Object Property -EQ 'Problem').Count -gt 0) 'the problem must be on the sheet'
                Save-IbrViewerCapture '13-damaged-object'
                Show-IbrViewerPage -Name Backups
                $script:Ui.BackupsGrid.SelectedIndex = 0
                Show-IbrViewerCompareSetup
                Assert-IbrViewerSmoke ($script:Ui.RunCompareButton.IsEnabled -and $script:Ui.FirstBackupCombo.SelectedIndex -eq 1 -and $script:Ui.SecondBackupCombo.SelectedIndex -eq 0) 'the two last backups must be proposed'
                Save-IbrViewerCapture '14-compare-choice'
                Start-IbrViewerComparison
            })
        $steps.Add({
                Assert-IbrViewerSmoke ($null -ne $script:State.Comparison -and $script:Ui.CompareResult.Visibility -eq 'Visible') 'the comparison must be shown'
                foreach ($state in 'Changed', 'Added', 'Removed') { Assert-IbrViewerSmoke (@($script:Ui.CompareGrid.Items | Where-Object State -EQ $state).Count -gt 0) "an object must be $state" }
                Save-IbrViewerCapture '15-compare-list'
                $script:Ui.CompareGrid.SelectedItem = @($script:Ui.CompareGrid.Items | Where-Object Name -Like '*wallpaper*')[0]
                $script:Ui.CompareContentCheck.IsChecked = $true
                $script:Ui.ComparePropertiesGrid.SelectedIndex = 0
                Assert-IbrViewerSmoke ($script:Ui.CompareFirstBox.Text -and $script:Ui.CompareSecondBox.Text -and $script:Ui.CompareFirstBox.Text -cne $script:Ui.CompareSecondBox.Text) 'the two scripts must be side by side'
                Save-IbrViewerCapture '16-compare-script'
                $script:Ui.CompareGrid.SelectedItem = @($script:Ui.CompareGrid.Items | Where-Object Name -Like '*OMA*')[0]
                Assert-IbrViewerSmoke (-not $script:Ui.CompareContentCheck.IsChecked) 'the content must be hidden again for another object'
                $script:Ui.CompareTabs.SelectedIndex = 1
                Assert-IbrViewerSmoke (@($script:Ui.CompareAssignmentsGrid.Items | Where-Object State -NE 'Same').Count -gt 0) 'the assignments must differ'
                Save-IbrViewerCapture '17-compare-assignments'
            })
    }
    $script:State.Smoke = @{ Steps = $steps; Index = 0; Failed = $false; Password = ''; Started = [datetime]::UtcNow }
}

function Invoke-IbrViewerSmokeTick {
    $smoke = $script:State.Smoke
    if (([datetime]::UtcNow - $smoke.Started).TotalMinutes -gt 4) { $smoke.Failed = $true; Write-IbrViewerError 'Smoke test: time limit reached.' }
    elseif ($script:State.Job) { return }
    elseif ($smoke.Index -lt $smoke.Steps.Count) {
        $step = $smoke.Steps[$smoke.Index]
        $smoke.Index++
        try { & $step } catch { $smoke.Failed = $true; Write-IbrViewerError $_.Exception.Message; Write-IbrLog $_.ScriptStackTrace -Level ERROR -FileOnly }
        if (-not $smoke.Failed) { return }
    }
    $script:Ui.Window.Close()
}

#endregion

#region Start

function Start-IbrViewer {
    $script:State.Catalog = Initialize-IbrViewerEngine -AppRoot $script:AppRoot
    $paths = Get-IbrViewerConfigurationValue
    $script:State.BackupRoot = $paths.BackupRoot
    $script:State.LogFolder = $paths.LogDirectory
    if ($Demo) {
        $script:State.DemoRoot = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IBR-Demo-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
        $script:State.BackupRoot = Join-Path $script:State.DemoRoot 'BackupRoot'
    }
    [void](Initialize-IbrLog -Directory $paths.LogDirectory -BaseName 'SmartM365-IntuneBackupRecovery-Viewer')
    Set-IbrLogSink -Sink { param($line, $level) [void]$level; $script:LogQueue.Enqueue($line) } -Console $false
    $tool = Get-IbrToolInfo
    Write-IbrLog ('{0} {1} - Viewer{2}. Offline: every Graph request is refused.' -f $tool.ToolName, $tool.ToolVersion, $(if ($Demo) { ' (demonstration)' } else { '' }))
    $window = Initialize-IbrViewerWindow
    Initialize-IbrViewerWorker
    if ($ValidateOnly) { Write-IbrLog 'Viewer validation completed: the window was built without being displayed.'; return 0 }

    if ($SmokeTest) { Initialize-IbrViewerSmokeTest }
    Update-IbrViewerLeftoverBanner
    if ($Demo) {
        [void][IO.Directory]::CreateDirectory($script:State.BackupRoot)
        $script:Ui.BackupRootText.Text = $script:State.BackupRoot
        [void](Start-IbrViewerJob -Title 'Prepare the fictional backups' -Arguments @((Get-Process -Id $PID).Path, (Join-Path $script:AppRoot 'UI\SmartM365.IntuneBackupRecovery.Viewer.Demo.ps1'), $script:State.BackupRoot, $script:State.DemoText) -Script {
                param($Shell, $File, $Folder, $DemoText)
                $output = & $Shell -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $File -Folder $Folder -DemoText $DemoText *>&1 | Out-String
                if ($LASTEXITCODE -ne 0) { throw "The fictional backups were not written. $output" }
            } -OnSuccess { Update-IbrViewerBackupList })
    }
    else { Update-IbrViewerBackupList }

    $timer = [Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(150)
    $timer.Add_Tick({
            Update-IbrViewerLogPanel
            Complete-IbrViewerJob
            if ($SmokeTest) { Invoke-IbrViewerSmokeTick }
        })
    $window.Dispatcher.Add_UnhandledException({
            param($eventSource, $eventData)
            [void]$eventSource
            $eventData.Handled = $true
            Write-IbrViewerError ('Unexpected window error: {0}' -f $eventData.Exception.Message)
        })
    $timer.Start()
    [void]$window.ShowDialog()
    $timer.Stop()
    if (-not $SmokeTest) { return 0 }
    $failed = $script:State.Smoke.Failed -or $script:State.ErrorCount -gt 0
    Write-IbrLog ('Smoke test {0}.' -f $(if ($failed) { 'FAILED' } else { 'passed' }))
    if ($failed) { Write-Error $script:State.LastError -ErrorAction Continue }
    return $(if ($failed) { 1 } else { 0 })
}

$exitCode = 0
try { $exitCode = Start-IbrViewer }
catch {
    $exitCode = 1
    $message = $_.Exception.Message
    try { Write-IbrLog $message -Level ERROR; Write-IbrLog $_.ScriptStackTrace -Level ERROR -FileOnly } catch { Write-Verbose 'Log unavailable.' }
    if (-not $ValidateOnly -and -not $SmokeTest) { try { [void][Windows.MessageBox]::Show($message, $script:Title, 'OK', 'Error') } catch { Write-Verbose 'Message box unavailable.' } }
    else { Write-Error $message -ErrorAction Continue }
}
finally {
    Stop-IbrViewerWorker
    Remove-IbrViewerDemoFolder
}
exit $exitCode

#endregion

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCgdu2FH5UvdCi+
# miryt/EFcVBpK6dufPSmEqC/SbFC96CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEICGBLKExIbI8e6KstTQVmgVtEfo+8JPoKF53TnvTejDEMA0GCSqG
# SIb3DQEBAQUABIIBgCPrBnrMmZUKAqPcA1lQWahTSQsX5pNsIiqYLOVdbagW5yO1
# b9mXKzNJWKmuOydM3uLiAYXd+/7ZTw1qiEsAO/oLHInlqX6bPAW4IiGWKSInf/gJ
# AeGDp0y47+sMAyZPitrQoXMLLlHGIqLMTV9gXuCHceF21VmdDcUK4Fu8E4kK/+2V
# P9752syflHLYqz7YIAq95Oxo8c+uSd77THMy5W1rPTmmCozH1xYOwf8ouLN0Y2Ad
# 4s8oSdRWgQE/dbFzDT+jh2ICitjKVqmnIpz7BfwG7gyBORe8YQUdjrguUlH4yD2Z
# s0usJyJHGeYO3hSqgi/jc0mGGfe6uF+310CfIyqyb11ena+WJJGgMHUK0OjuvaXs
# Id2sGjLzoOvBqRv3VCbjeMXsMDI/ajX8uwZzzIDxl+m0zuXplIWsXVJWM1odJhSN
# TlCUxub0p7Cj+1FDimk0snMHWSqndtPeXuGEtrDTTM+50o+P3ESv3cfTM5Cs5/Ik
# n1rntCOOENABcCSQzKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# NDFaMC8GCSqGSIb3DQEJBDEiBCDtAjn1VnzZMfKvR05GoKiXjnA862yQQN+2gtCO
# MKULZTANBgkqhkiG9w0BAQEFAASCAgClUaBIOMwZGYh8ARI4NmL/+GFFXDT083Rb
# Sz9Em5j8JUT+T8Q0xuxXcexYyNzmjhWtqRmlyssnWoZqXGwuQ4OJpVbV9yqMWG+u
# wT9if485cpZLYmB+gbnYIfmtQHrv43I0dUZhKuV0tLlaHUwfrBfZK39DlHUhuHNn
# BdaDE3Y8yYWmnNWL8mThz/1C3upynOYS9brlFHCplpIW6PgfyJuJuPQ0eBlm854S
# TuSdCjsM+IggkfSg1TNGcgd5y37ooMCJs6A/Y/bEcQ2e8DkOeJZaKa+OKc0AuDBO
# ejKYzQuvqMkjUAO3mvCV8DTeKdQQkHcLbd648eNqBYSJocBC6Ho6HKAQte2w3INI
# 1npwsSEo62JiYx4Yrz/CEUBjNcUeMAGXMrM4cwZajbVwUvXHkO2UcByEgTWocKPL
# TFgLhg5UK2et/rvTJRIqDCYSWo0inwI+vX2Kb+7D2gQbBFiBfLlZPRdGp3ZhqBQb
# l13LAUaOTySn9fd6tzqQjmfKhCkmQ3M4TvDSJ2z8K9XqI4yiFw5Kynk3hMB4xUcx
# BWDW6x8KldFGfkhjNnzHZhW8S5LZygBx9byWEn/FTWX/MU31m7EZfOVwXNcyqSs6
# Gnw477RFKqpr2GVE9rtaox9X72Ut+0HcIRzVBrIODlpuv2HlG+skidkM0yLcUW6Q
# //i/8QuD3A==
# SIG # End signature block
