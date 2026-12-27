#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - WPF interface.

.DESCRIPTION
    Backs up the Intune configuration of a tenant, explores the backups, plans and runs a
    restore to the same or another tenant, rolls a restore back and compares backups (with each
    other or with the tenant). Backups can be encrypted (AES-256-GCM, password or certificate),
    with the secret values Graph returns ("Include secrets"). The window only calls the
    engine modules used by the command line (SmartM365-IntuneBackupRecovery.ps1).

    Graph sign-in, backups, plans, restores and rollbacks run in a background runspace; the
    window stays responsive and shows the log.

    The terms of use (TERMS-OF-USE.md) are asked the first time the window is opened, then before
    each restore, resume and rollback, in addition to their confirmations.

    -Demo opens the window on two simulated tenants (Demo-Contoso, Demo-Fabrikam) built from the
    anonymized test fixture: no request leaves the computer.
    -ValidateOnly builds the window without showing it and exits.
    -SmokeTest shows the window and closes it automatically; with -Demo it first runs a full
    scenario (encrypted backup with secrets, open, verify, compare with the tenant, plan,
    restore to the other tenant, rollback) through the same functions
    as the buttons. Exit code 0 when no error was logged.
    -CaptureFolder (with -Demo -SmokeTest) saves a PNG of the window after the main steps of the
    scenario, and the demonstration comparison and restore reports, into that folder.
    -CaptureWidth, -CaptureHeight and -CaptureScale choose the window size and the scale (percent)
    of these pictures.

.VERSION
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com

.EXAMPLE
    pwsh -NoProfile -STA -File .\UI\SmartM365-IntuneBackupRecovery-GUI.ps1 -Tenant test

.EXAMPLE
    pwsh -NoProfile -STA -File .\UI\SmartM365-IntuneBackupRecovery-GUI.ps1 -Demo
#>
[CmdletBinding()]
param(
    [string]$Tenant = '',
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
$script:ModuleFiles = @(
    'Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Seal.psm1',
    'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Protection.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Packages.psm1',
    'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1',
    'Modules\SmartM365.IntuneBackupRecovery.Compare.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Register.psm1'
)

if (-not $ValidateOnly -and [Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA) {
    # WPF requires STA: relaunch this script in an STA PowerShell process with the same arguments.
    $quote = { param($value) '"' + ([string]$value).Replace('"', '\"') + '"' }
    $arguments = '-NoProfile -STA -ExecutionPolicy Bypass -File {0}' -f (& $quote $PSCommandPath)
    if ($Tenant) { $arguments += ' -Tenant ' + (& $quote $Tenant) }
    if ($ConfigPath) { $arguments += ' -ConfigPath ' + (& $quote $ConfigPath) }
    if ($Demo) { $arguments += ' -Demo' }
    if ($SmokeTest) { $arguments += ' -SmokeTest' }
    if ($CaptureFolder) { $arguments += ' -CaptureFolder ' + (& $quote $CaptureFolder) + (' -CaptureWidth {0} -CaptureHeight {1} -CaptureScale {2}' -f $CaptureWidth, $CaptureHeight, $CaptureScale) }
    $process = Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $arguments -PassThru -Wait:$SmokeTest
    if ($SmokeTest) { exit $process.ExitCode }
    return
}

foreach ($moduleFile in $script:ModuleFiles) { Import-Module (Join-Path $script:AppRoot $moduleFile) -Force }

# Shared look and masking of the windows. Without them no window can be built: say it clearly.
foreach ($sharedFile in @('UI\SmartM365.IntuneBackupRecovery.Gui.Theme.ps1', 'UI\SmartM365.IntuneBackupRecovery.Gui.Masking.ps1', 'Modules\SmartM365.IntuneBackupRecovery.Terms.ps1')) {
    try { . (Join-Path $script:AppRoot $sharedFile) }
    catch {
        $message = "The file '{0}' is missing or damaged. Copy the complete application folder again.`n`n{1}" -f $sharedFile, $_.Exception.Message
        if (-not $ValidateOnly -and -not $SmokeTest) { Add-Type -AssemblyName PresentationFramework; [void][Windows.MessageBox]::Show($message, 'Smart Intune Backup & Recovery', 'OK', 'Error') }
        Write-Error $message -ErrorAction Continue
        exit 1
    }
}

$script:Tool = Get-IbrToolInfo
$script:LogQueue = [Collections.Concurrent.ConcurrentQueue[string]]::new()
# Upload of a package, written by the background operation and shown by the window: Name, Sent, Total (0 = none).
# Steps of the running backup, written by the background operation: Current = names, number of the current one, detail, objects saved.
$script:BackupProgress = [hashtable]::Synchronized(@{ Current = $null })
$script:Upload = [hashtable]::Synchronized(@{ Name = ''; Sent = [int64]0; Total = [int64]0 })
$script:Ui = @{}
$script:State = @{
    Config       = $null
    Catalog      = $null
    Worker       = $null
    Job          = $null
    PackagesUnchecked = $false   # The packages box was unchecked for a backup without encryption
    BackupView   = $null   # Window and start time of the running backup
    Connection   = $null
    Profile      = $null
    Backups      = @()
    SourcePath   = ''
    SourceRows   = @()
    SourceItems  = @{}
    LastCompare  = ''
    LastCompareSummary = $null
    SmokePassword = $null
    Plan         = $null
    PlanSourcePath = ''
    LastRun      = $null
    Runs         = @()
    ResumePreview = $null
    ErrorCount   = 0
    Smoke        = $null
    DemoRoot     = ''
    SearchTimer  = $null
}

#region Helpers

function Write-IbrGuiError {
    param([Parameter(Mandatory = $true)][string]$Message)
    $script:State.ErrorCount++
    Write-IbrLog $Message -Level ERROR
}

function Show-IbrGuiMessage {
    <#
    .SYNOPSIS
        Message box owned by the window. During -SmokeTest no box is shown: the text is logged
        and the default answer (Yes / OK) is returned.
    #>
    param([Parameter(Mandatory = $true)][string]$Text, [ValidateSet('Information', 'Warning', 'Error', 'Question')][string]$Icon = 'Information', [ValidateSet('OK', 'YesNo')][string]$Buttons = 'OK')
    if ($SmokeTest) {
        Write-IbrLog ('[Smoke test] Message: ' + ($Text -replace '\s+', ' '))
        return $(if ($Buttons -eq 'YesNo') { 'Yes' } else { 'OK' })
    }
    $owner = $script:Ui['Window']
    $title = $script:Tool.ToolName
    if ($owner -and $owner.IsLoaded) { return (Show-IbrGuiMessageWindow -Text $Text -Title $title -Icon $Icon -Buttons $Buttons -Owner $owner) }
    return (Show-IbrGuiMessageWindow -Text $Text -Title $title -Icon $Icon -Buttons $Buttons)
}

function Set-IbrGuiStatus { param([string]$Text) $script:Ui.StatusText.Text = $Text }

function Update-IbrGuiLogPanel {
    $line = $null
    $added = $false
    $failed = $false
    while ($script:LogQueue.TryDequeue([ref]$line)) {
        $script:Ui.LogTextBox.AppendText($line + [Environment]::NewLine)
        $added = $true
        if ($line -like '*`[ERROR`]*') { $failed = $true }
    }
    if ($added) { $script:Ui.LogTextBox.ScrollToEnd() }
    # The log is folded by default; an error opens it.
    if ($failed) { Set-IbrGuiLogVisible $true }
}

function Update-IbrGuiUpload {
    # Progress of the package being sent; the bar moves without a value for every other operation.
    $total = [int64]$script:Upload.Total
    $bar = $script:Ui.OperationProgress
    if (-not $script:State.Job -or $total -le 0) { if ($script:State.Job -and $script:State.Job.Title -ne 'Backup') { $bar.IsIndeterminate = $true }; return }
    $sent = [math]::Min([int64]$script:Upload.Sent, $total)
    # Everything is sent: Intune still checks and publishes the package, for some seconds or minutes.
    $bar.IsIndeterminate = $sent -ge $total
    $bar.Value = 100 * $sent / $total
    $text = if ($sent -ge $total) { '{0}: Intune checks and publishes the package of {1}' -f $script:State.Job.Title, $script:Upload.Name } else { '{0}: sending the package of {1}, {2:N1} of {3:N1} MB' -f $script:State.Job.Title, $script:Upload.Name, ($sent / 1MB), ($total / 1MB) }
    if ($script:Ui.StatusText.Text -ne $text) { Set-IbrGuiStatus $text }
}

function Update-IbrGuiBackupProgress {
    # Window of the running backup: opened with it, closed when it ends. The status bar says the same thing when the window is hidden.
    $view = $script:State.BackupView
    if ($null -eq $view) { return }
    if (-not $script:State.Job -or $script:State.Job.Title -ne 'Backup') { Close-IbrGuiBackupProgress; return }
    $current = $script:BackupProgress.Current
    if ($null -eq $current) { return }
    # The first window with several steps done is the one of the captures.
    $capture = $SmokeTest -and -not $view.Seen -and $view.Window.IsVisible -and $current.Index -ge 5
    if ($view.Window.IsVisible) { Update-IbrGuiProgressWindow -Window $view.Window -Step $current.Steps -Index $current.Index -Detail $current.Detail -Objects $current.Objects -Elapsed ([datetime]::UtcNow - $view.Started) }
    if ($capture) { $view.Seen = $true; $script:State.Smoke.ProgressSeen = $true; Save-IbrGuiCapture -Name '07-backup-progress' -Window $view.Window }
    $script:Ui.OperationProgress.IsIndeterminate = $false
    $script:Ui.OperationProgress.Value = 100 * $current.Index / $current.Steps.Count
    $text = 'Backup: step {0} of {1}, {2}' -f ($current.Index + 1), $current.Steps.Count, $current.Steps[$current.Index]
    if ($script:Ui.StatusText.Text -ne $text) { Set-IbrGuiStatus $text }
}

function Close-IbrGuiBackupProgress {
    $view = $script:State.BackupView
    $script:State.BackupView = $null
    if ($null -ne $view) { $view.Window.Close() }
}

function Get-IbrGuiPackageText {
    # 'App packages: 3 saved, 2 not saved (Missing: Contoso VPN, Contoso Tool)'; empty for a backup made without them.
    param([AllowNull()][object[]]$Package)
    $entries = @($Package | Where-Object { $null -ne $_ })
    if ($entries.Count -eq 0) { return '' }
    $open = @($entries | Where-Object { $_.status -notin @('Saved', 'NoContent') })
    $groups = @($open | Group-Object status | Sort-Object Name | ForEach-Object { '{0}: {1}{2}' -f $_.Name, ((@($_.Group | Select-Object -First 5 | ForEach-Object displayName)) -join ', '), $(if ($_.Count -gt 5) { ' and {0} more' -f ($_.Count - 5) } else { '' }) })
    return ('App packages: {0} saved, {1} not saved{2}' -f @($entries | Where-Object status -eq 'Saved').Count, $open.Count, $(if ($groups.Count) { ' (' + ($groups -join '; ') + ')' } else { '' }))
}

function Set-IbrGuiLogVisible {
    param([bool]$Visible)
    $script:Ui.LogTextBox.Visibility = $(if ($Visible) { 'Visible' } else { 'Collapsed' })
    $script:Ui.ToggleLogButton.Content = $(if ($Visible) { 'Hide log' } else { 'Show log' })
    if ($Visible) { $script:Ui.LogTextBox.ScrollToEnd() }
}

function Update-IbrGuiConnectionLayout {
    <#
    .SYNOPSIS
        Narrow window: the connection buttons go under the tenant name and id, which stay readable.
    #>
    $narrow = $script:Ui.Window.ActualWidth -lt 1060
    $panel = $script:Ui.ConnectionPanel
    [Windows.Controls.Grid]::SetRow($panel, $(if ($narrow) { 1 } else { 0 }))
    [Windows.Controls.Grid]::SetColumn($panel, $(if ($narrow) { 0 } else { 2 }))
    [Windows.Controls.Grid]::SetColumnSpan($panel, $(if ($narrow) { 3 } else { 1 }))
    $panel.Margin = $(if ($narrow) { '0,6,0,0' } else { '0' })
}

function Update-IbrGuiConfirmState {
    <#
    .SYNOPSIS
        Display help only: shows a typed tenant id that differs from the connected tenant in the
        error state. The checks that allow a write stay in the confirmation functions.
    #>
    $expected = if ($null -ne $script:State.Connection) { [string]$script:State.Connection.TenantId } else { '' }
    foreach ($name in 'ConfirmTenantBox', 'ResumeConfirmTenantBox', 'RollbackConfirmTenantBox') {
        $typed = ([string]$script:Ui[$name].Text).Trim()
        Set-IbrGuiFieldError -Control $script:Ui[$name] -Message $(if ($typed -and $typed -ne $expected) { 'This is not the id of the connected tenant.' } else { '' })
    }
}

function Get-IbrGuiInnermostException {
    param([AllowNull()]$ErrorObject)
    $exception = if ($ErrorObject -is [Management.Automation.ErrorRecord]) { $ErrorObject.Exception } else { $ErrorObject }
    for ($depth = 0; $depth -lt 10 -and $null -ne $exception; $depth++) {
        if ($exception -is [Management.Automation.MethodInvocationException] -and $exception.InnerException) { $exception = $exception.InnerException; continue }
        if ($exception -is [Management.Automation.ActionPreferenceStopException] -and $exception.ErrorRecord -and $exception.ErrorRecord.Exception -and -not [object]::ReferenceEquals($exception.ErrorRecord.Exception, $exception)) { $exception = $exception.ErrorRecord.Exception; continue }
        break
    }
    return $exception
}

function Invoke-IbrGuiGuarded {
    <#
    .SYNOPSIS
        Runs a UI callback; an exception is logged instead of closing the window.
    #>
    param([Parameter(Mandatory = $true)][string]$Context, [Parameter(Mandatory = $true)][scriptblock]$ScriptBlock, [object[]]$Arguments = @())
    try { & $ScriptBlock @Arguments }
    catch {
        Write-IbrGuiError ("{0} failed: {1}" -f $Context, $_.Exception.Message)
        Write-IbrLog ("Error location: {0}" -f $_.ScriptStackTrace) -Level ERROR -FileOnly
        try { Set-IbrGuiStatus ($Context + ' failed') } catch { Write-Verbose 'Status bar unavailable.' }
    }
}

function ConvertTo-IbrGuiItems {
    <#
    .SYNOPSIS
        Array without $null entries for an ItemsSource (WPF fails on $null rows).
    #>
    param([AllowNull()]$Items)
    return , [object[]]@(@($Items) | Where-Object { $null -ne $_ })
}

function Select-IbrGuiFolder {
    param([string]$Title, [string]$Initial = '')
    if ($SmokeTest) { return '' }
    $dialog = [Microsoft.Win32.OpenFolderDialog]::new()
    $dialog.Title = $Title
    if ($Initial -and (Test-Path -LiteralPath $Initial -PathType Container)) { $dialog.InitialDirectory = $Initial }
    if ($dialog.ShowDialog($script:Ui.Window)) { return $dialog.FolderName }
    return ''
}

function Select-IbrGuiFile {
    param([string]$Title, [string]$Filter, [switch]$Save, [string]$FileName = '')
    if ($SmokeTest) { return '' }
    $dialog = if ($Save) { [Microsoft.Win32.SaveFileDialog]::new() } else { [Microsoft.Win32.OpenFileDialog]::new() }
    $dialog.Title = $Title
    $dialog.Filter = $Filter
    if ($FileName) { $dialog.FileName = $FileName }
    if ($dialog.ShowDialog($script:Ui.Window)) { return $dialog.FileName }
    return ''
}

function Open-IbrGuiPath {
    param([string]$Path)
    if (-not $Path -or $SmokeTest) { return }
    if (Test-Path -LiteralPath $Path -PathType Container) { Start-Process explorer.exe -ArgumentList ('"{0}"' -f $Path) }
    elseif (Test-Path -LiteralPath $Path -PathType Leaf) { Start-Process -FilePath $Path }
}

function Get-IbrGuiRoot {
    <#
    .SYNOPSIS
        Resolves the backup or run root; in demonstration mode both live in a temporary folder.
    #>
    param([ValidateSet('BackupRoot', 'RunRoot', 'PackageStore')][string]$Name)
    if ($Demo) { return (Join-Path $script:State.DemoRoot $Name) }
    $value = [string](Get-IbrObjectPropertyOrDefault $script:State.Config.Paths $Name '')
    $path = Resolve-IbrPath -Path $value -BaseDirectory $script:AppRoot
    if (-not $path) { throw "Configuration error: Paths.$Name is empty." }
    if (Test-IbrPathInside -Path $path -Parent $script:AppRoot) { throw "Paths.$Name '$path' is inside the application folder. Choose a folder outside it." }
    return $path
}

function Get-IbrGuiPackageStore {
    # Package library for an operation that may not need it: Path, or Problem to report only when a package is needed.
    try { return [pscustomobject]@{ Path = (Get-IbrGuiRoot -Name PackageStore); Problem = '' } }
    catch { return [pscustomobject]@{ Path = ''; Problem = $_.Exception.Message } }
}

#endregion

#region Background worker

function Initialize-IbrGuiWorker {
    $runspace = [Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $runspace.ApartmentState = [Threading.ApartmentState]::STA
    $runspace.ThreadOptions = [Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $runspace.Open()
    $runspace.SessionStateProxy.SetVariable('IbrGuiLogQueue', $script:LogQueue)
    $runspace.SessionStateProxy.SetVariable('IbrGuiUpload', $script:Upload)
    $runspace.SessionStateProxy.SetVariable('IbrGuiBackupProgress', $script:BackupProgress)
    # State kept by the worker between operations (catalog, opened backup, map, plan).
    $runspace.SessionStateProxy.SetVariable('IbrGuiWorker', [hashtable]::Synchronized(@{ Catalog = $null; Demo = $false; Source = $null; SourceProtection = $null; SourceTypes = @{}; Map = $null; Plan = $null; Resume = $null }))
    # New runs are sealed, and a seal is checked before a resume or a rollback. The demonstration has its own key, removed with it.
    $sealKeyPath = if ($Demo) { Join-Path $script:State.DemoRoot 'run-seal.key' } else { '' }
    Initialize-IbrRunSeal -KeyPath $sealKeyPath
    $initialize = [PowerShell]::Create()
    $initialize.Runspace = $runspace
    [void]$initialize.AddScript({
            param($AppRoot, $ModuleFiles, $LogPath, $GraphSettings, $DemoMode, $SealKeyPath, $DemoPackageFolder)
            Set-StrictMode -Version Latest
            $ErrorActionPreference = 'Stop'
            foreach ($file in $ModuleFiles) { Import-Module (Join-Path $AppRoot $file) -Force }
            Initialize-IbrRunSeal -KeyPath $SealKeyPath
            Set-IbrLogPath -Path $LogPath
            Set-IbrLogSink -Sink { param($line, $level) [void]$level; $IbrGuiLogQueue.Enqueue($line) } -Console $false
            Set-IbrGraphSettings -BaseUri ([string]$GraphSettings.BaseUri) -V1BaseUri ([string]$GraphSettings.V1BaseUri) -MaxRetries ([int]$GraphSettings.MaxRetries)
            $IbrGuiWorker.Catalog = Import-IbrCatalog -Path (Join-Path $AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
            # Every Graph request, reads included, stays on the addresses of the catalog.
            Set-IbrGraphDestination -Destination (Get-IbrGraphDestination -Catalog $IbrGuiWorker.Catalog) -Confirm:$false
            $IbrGuiWorker.Demo = [bool]$DemoMode
            if ($DemoMode) {
                Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
                . (Join-Path $AppRoot 'UI\SmartM365.IntuneBackupRecovery.Demo.ps1')
                Initialize-IbrDemoTenant
                Initialize-IbrDemoPackage -Folder $DemoPackageFolder
            }
        }.ToString()).AddArgument($script:AppRoot).AddArgument($script:ModuleFiles).AddArgument((Get-IbrLogPath)).AddArgument($script:State.Config.Graph).AddArgument([bool]$Demo).AddArgument($sealKeyPath).AddArgument($(if ($Demo) { Join-Path $script:State.DemoRoot 'Package files' } else { '' }))
    try {
        [void]$initialize.Invoke()
        if ($initialize.HadErrors -and $initialize.Streams.Error.Count -gt 0) { throw $initialize.Streams.Error[0].Exception }
    }
    finally { $initialize.Dispose() }
    $script:State.Worker = $runspace
}

function Stop-IbrGuiWorker {
    $runspace = $script:State.Worker
    if ($null -eq $runspace) { return }
    if ($script:State.Job) {
        try { $script:State.Job.PowerShell.Stop() } catch { Write-Verbose 'The running operation could not be stopped.' }
        $script:State.Job = $null
    }
    if ($script:State.Connection -and -not $Demo) {
        $disconnect = [PowerShell]::Create()
        $disconnect.Runspace = $runspace
        [void]$disconnect.AddScript('Disconnect-IbrGraph')
        try { $handle = $disconnect.BeginInvoke(); [void]$handle.AsyncWaitHandle.WaitOne(10000) } catch { Write-Verbose 'Disconnect failed.' } finally { $disconnect.Dispose() }
    }
    $runspace.Close()
    $runspace.Dispose()
    $script:State.Worker = $null
}

function Start-IbrGuiJob {
    <#
    .SYNOPSIS
        Runs a script in the background runspace; OnSuccess and OnFailure run on the UI thread.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Title,
        [Parameter(Mandatory = $true)][scriptblock]$Script,
        [object[]]$Arguments = @(),
        [hashtable]$Context = @{},
        [scriptblock]$OnSuccess,
        [scriptblock]$OnFailure
    )
    if ($script:State.Job) { Write-IbrLog ("'{0}' is still running: wait until it ends." -f $script:State.Job.Title) -Level WARN; return $false }
    $powerShell = [PowerShell]::Create()
    $powerShell.Runspace = $script:State.Worker
    [void]$powerShell.AddScript($Script.ToString())
    foreach ($argument in $Arguments) { [void]$powerShell.AddArgument($argument) }
    $script:Upload.Total = [int64]0
    $script:State.Job = @{ PowerShell = $powerShell; Handle = $powerShell.BeginInvoke(); Title = $Title; Context = $Context; OnSuccess = $OnSuccess; OnFailure = $OnFailure }
    Set-IbrGuiBusy $true $Title
    return $true
}

function Complete-IbrGuiJob {
    $job = $script:State.Job
    if (-not $job -or -not $job.Handle.IsCompleted) { return }
    $script:State.Job = $null
    Close-IbrGuiBackupProgress
    $output = $null
    $failure = $null
    try {
        $output = $job.PowerShell.EndInvoke($job.Handle)
        if ($job.PowerShell.HadErrors -and $job.PowerShell.Streams.Error.Count -gt 0) { $failure = $job.PowerShell.Streams.Error[0] }
    }
    catch { $failure = $_ }
    finally { $job.PowerShell.Dispose() }
    Update-IbrGuiLogPanel
    Set-IbrGuiBusy $false

    if ($failure) {
        $inner = Get-IbrGuiInnermostException $failure
        Write-IbrGuiError ("{0} failed: {1}" -f $job.Title, $inner.Message)
        $record = if ($inner -is [Management.Automation.IContainsErrorRecord]) { $inner.ErrorRecord } else { $failure }
        if ($record -is [Management.Automation.ErrorRecord]) { Write-IbrLog ("Error location: {0}" -f $record.ScriptStackTrace) -Level ERROR -FileOnly }
        Set-IbrGuiStatus ($job.Title + ' failed')
        if ($job.OnFailure) { Invoke-IbrGuiGuarded -Context ($job.Title + ' result') -ScriptBlock $job.OnFailure -Arguments @($inner.Message, $job.Context) }
        else { [void](Show-IbrGuiMessage -Text ("{0} failed:`n`n{1}" -f $job.Title, $inner.Message) -Icon Error) }
        return
    }
    $result = if ($null -eq $output -or $output.Count -eq 0) { $null } else { $output[$output.Count - 1] }
    Set-IbrGuiStatus ($job.Title + ' completed')
    if ($job.OnSuccess) { Invoke-IbrGuiGuarded -Context ($job.Title + ' result') -ScriptBlock $job.OnSuccess -Arguments @($result, $job.Context) }
}

function Set-IbrGuiBusy {
    param([bool]$Busy, [string]$Title = '')
    $u = $script:Ui
    $u.OperationProgress.IsIndeterminate = $Busy
    $u.OperationProgress.Visibility = $(if ($Busy) { 'Visible' } else { 'Hidden' })
    if ($Busy) { Set-IbrGuiStatus ($Title + '...') }
    foreach ($name in @('ConnectButton', 'DisconnectButton', 'StartBackupButton', 'LoadBackupButton', 'VerifyBackupButton', 'CompareBackupButton', 'BuildPlanButton', 'RunRestoreButton', 'PreviewRollbackButton', 'RollbackButton', 'PreviewResumeButton', 'ResumeRunButton', 'ExportRegisterButton', 'ImportRegisterButton', 'TenantCombo', 'InteractiveCheck')) {
        $u[$name].IsEnabled = -not $Busy
    }
    if (-not $Busy) { Update-IbrGuiCommandState }
}

#endregion

#region Connection

function Update-IbrGuiConnectionStatus {
    $u = $script:Ui
    $connection = $script:State.Connection
    if ($null -eq $connection) {
        $u.ConnectionStatusText.Text = 'Not connected'
        $u.EnvironmentBadge.Visibility = 'Collapsed'
    }
    else {
        $u.ConnectionStatusText.Text = '{0} - {1}' -f $script:State.Profile.Name, $connection.TenantId
        $u.EnvironmentBadge.Visibility = 'Visible'
        $u.EnvironmentText.Text = [string]$script:State.Profile.Environment + $(if ((Get-IbrTenantProfileUsage -TenantProfile $script:State.Profile) -eq 'BackupOnly') { ' - backup only' } else { '' })
        if ((Test-IbrTenantProfileEncryptionRequired -TenantProfile $script:State.Profile) -and [string]$u.EncryptionCombo.SelectedItem -eq 'None') { $u.EncryptionCombo.SelectedItem = 'Password' }
        $u.EnvironmentBadge.Background = $(if ($script:State.Profile.Environment -eq 'Production') { '#C42B1C' } else { '#107C10' })
    }
    Update-IbrGuiCommandState
}

function Update-IbrGuiCommandState {
    $u = $script:Ui
    if ($script:State.Job) { return }
    $connected = $null -ne $script:State.Connection
    $u.ConnectButton.IsEnabled = -not $connected
    $u.DisconnectButton.IsEnabled = $connected
    $u.TenantCombo.IsEnabled = -not $connected
    $u.InteractiveCheck.IsEnabled = -not $connected
    $u.StartBackupButton.IsEnabled = $connected
    $u.BuildPlanButton.IsEnabled = $connected -and [bool]$script:State.SourcePath
    $writes = $connected -and $null -ne $script:State.Profile -and -not (Test-IbrTenantProfileWritable -TenantProfile $script:State.Profile)
    $u.BuildPlanButton.IsEnabled = $u.BuildPlanButton.IsEnabled -and (Get-IbrTenantProfileUsage -TenantProfile $script:State.Profile) -ne 'BackupOnly'
    $u.RunRestoreButton.IsEnabled = $writes -and $null -ne $script:State.Plan -and (([int]$script:State.Plan.summary.Create + [int]$script:State.Plan.summary.Update + [int]$script:State.Plan.summary.Assign) -gt 0)
    $u.PreviewRollbackButton.IsEnabled = $connected -and $null -ne $u.RunsGrid.SelectedItem -and $null -ne $script:State.RollbackCheck -and $script:State.RollbackCheck.Valid
    $u.RollbackButton.IsEnabled = $writes -and $null -ne $u.RunsGrid.SelectedItem -and (Test-IbrGuiRollbackPreviewCurrent)
    $u.ExportRegisterButton.IsEnabled = $connected
    $u.ImportRegisterButton.IsEnabled = $connected
    $u.PreviewResumeButton.IsEnabled = $writes -and $null -ne $u.RunsGrid.SelectedItem
    $u.ResumeRunButton.IsEnabled = $writes -and (Test-IbrGuiResumePreviewCurrent)
    $isTest = $null -ne $script:State.Profile -and $script:State.Profile.Environment -eq 'Test'
    $u.ValidationModeCheck.IsEnabled = $isTest
    if (-not $isTest) { $u.ValidationModeCheck.IsChecked = $false }
    $u.RollbackProductionCheck.Visibility = $(if ($null -ne $script:State.Profile -and $script:State.Profile.Environment -eq 'Production') { 'Visible' } else { 'Collapsed' })
    $u.ResumeProductionCheck.Visibility = $(if ($null -ne $script:State.Profile -and $script:State.Profile.Environment -eq 'Production') { 'Visible' } else { 'Collapsed' })
    $u.ProductionConfirmPanel.Visibility = $(if ($null -ne $script:State.Profile -and $script:State.Profile.Environment -eq 'Production') { 'Visible' } else { 'Collapsed' })
}

function Get-IbrGuiScope {
    <#
    .SYNOPSIS
        Permissions requested at sign-in: read for every catalog type, plus write for restore
        when the profile allows writes (delegated) and -Write is given.
    #>
    param([switch]$Write)
    $types = @($script:State.Catalog.types)
    $scopes = @(Get-IbrRequiredReadPermission -Types $types) + @('Group.Read.All')
    if ($Write) { $scopes += @(Get-IbrRequiredWritePermission -Types $types) }
    return @($scopes | Select-Object -Unique)
}

function Set-IbrGuiSignInOwner {
    <#
    .SYNOPSIS
        Makes a window the owner of the Windows sign-in (WAM), or gives the console its first state
        back when no window is given.
    .DESCRIPTION
        Microsoft Graph PowerShell opens the sign-in over the root owner of the console. That console
        is hidden, so the sign-in opened behind this window. A console that the user sees is left as
        it is. The state must be given back before the window closes: Windows closes what it owns.
    #>
    param([Windows.Window]$Window)
    if (-not ('SmartIbr.SignInOwner' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
namespace SmartIbr {
    public static class SignInOwner {
        [DllImport("kernel32.dll")] static extern IntPtr GetConsoleWindow();
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassNameW(IntPtr window, StringBuilder name, int size);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongPtrW")] static extern IntPtr GetValue(IntPtr window, int index);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW")] static extern IntPtr SetValue(IntPtr window, int index, IntPtr value);
        const int Style = -16, Owner = -8;
        static IntPtr console = IntPtr.Zero, firstStyle, firstOwner;
        public static bool Attach(IntPtr window) {
            Detach();
            IntPtr found = GetConsoleWindow();
            if (found == IntPtr.Zero || window == IntPtr.Zero) { return false; }
            StringBuilder name = new StringBuilder(64);
            GetClassNameW(found, name, name.Capacity);
            if (name.ToString() != "PseudoConsoleWindow" && IsWindowVisible(found)) { return false; }
            firstStyle = GetValue(found, Style); firstOwner = GetValue(found, Owner); console = found;
            SetValue(found, Style, new IntPtr(firstStyle.ToInt64() | 0x80000000L));
            SetValue(found, Owner, window);
            return true;
        }
        public static void Detach() {
            if (console == IntPtr.Zero) { return; }
            SetValue(console, Owner, firstOwner); SetValue(console, Style, firstStyle);
            console = IntPtr.Zero;
        }
    }
}
'@
    }
    if ($Window) { return [SmartIbr.SignInOwner]::Attach([Windows.Interop.WindowInteropHelper]::new($Window).Handle) }
    [SmartIbr.SignInOwner]::Detach()
}

function Get-IbrGuiSelectedProfile {
    # Selected tenant profile, with the interactive sign-in when it is asked.
    $selected = Get-IbrTenantProfile -Config $script:State.Config -Tenant ([string]$script:Ui.TenantCombo.SelectedItem)
    if ([bool]$script:Ui.InteractiveCheck.IsChecked) { return (ConvertTo-IbrInteractiveProfile -TenantProfile $selected) }
    return $selected
}

function Invoke-IbrGuiConnect {
    param([switch]$Write, [scriptblock]$Then)
    $name = [string]$script:Ui.TenantCombo.SelectedItem
    if (-not $name) { [void](Show-IbrGuiMessage -Text 'Select a tenant profile.' -Icon Warning); return }
    $tenantProfile = Get-IbrGuiSelectedProfile
    if ([bool]$script:Ui.InteractiveCheck.IsChecked) { Write-IbrLog ('Interactive sign-in asked: the app registration of tenant profile {0} is not used. Its other rules apply.' -f $name) }
    $writable = -not (Test-IbrTenantProfileWritable -TenantProfile $tenantProfile)
    $wantWrite = $writable -and ($Write -or [bool]$script:Ui.RequestWriteCheck.IsChecked)
    $scopes = Get-IbrGuiScope -Write:$wantWrite
    if (-not $Demo -and -not $SmokeTest) {
        $script:Ui.SignInBanner.Visibility = 'Visible'
        $script:Ui.SignInBannerText.Text = ("Sign in to the tenant of profile '{0}' in the window that opens. Permissions: {1}" -f $name, ($scopes -join ', '))
        if ((Resolve-IbrSignInMode -TenantProfile $tenantProfile) -eq 'Wam') {
            try { [void](Set-IbrGuiSignInOwner -Window $script:Ui.Window) } catch { Write-IbrLog ('The sign-in window can open behind this window: ' + $_.Exception.Message) -Level WARN }
        }
    }
    [void](Start-IbrGuiJob -Title ('Connect to ' + $name) -Context @{ Profile = $tenantProfile; Then = $Then; Write = $wantWrite } -Arguments @($tenantProfile, $scopes, $name) -Script {
            param($TenantProfile, $Scopes, $Name)
            if ($IbrGuiWorker.Demo) { return (Connect-IbrDemoTenant -Name $Name -Scopes $Scopes) }
            $connection = Connect-IbrGraph -TenantProfile $TenantProfile -Scopes $Scopes
            $displayName = ''
            try { $displayName = [string](@((Invoke-IbrGraphRequest -Method GET -Uri '/organization?$select=id,displayName' -Api 'v1.0' -Step 'Organization').value)[0].displayName) }
            catch { Write-IbrLog ('Tenant display name not read: ' + $_.Exception.Message) -Level WARN }
            $connection | Add-Member -NotePropertyName DisplayName -NotePropertyValue $displayName -Force
            return $connection
        } -OnSuccess {
            param($Connection, $Context)
            Set-IbrGuiSignInOwner
            $script:Ui.SignInBanner.Visibility = 'Collapsed'
            $script:State.Connection = $Connection
            $script:State.Profile = $Context.Profile
            $script:State.Connection | Add-Member -NotePropertyName WriteRequested -NotePropertyValue ([bool]$Context.Write) -Force
            Write-IbrLog ("Connected to {0} ({1}) as {2}." -f $(if ($Connection.DisplayName) { $Connection.DisplayName } else { 'tenant' }), $Connection.TenantId, $Connection.Identity)
            $script:State.Plan = $null
            Set-IbrGuiPlan $null
            Update-IbrGuiConnectionStatus
            if ($Context.Then) { & $Context.Then }
        } -OnFailure {
            param($Message)
            Set-IbrGuiSignInOwner
            $script:Ui.SignInBanner.Visibility = 'Collapsed'
            [void](Show-IbrGuiMessage -Text ("Sign-in failed:`n`n{0}" -f $Message) -Icon Error)
        })
}

function Invoke-IbrGuiDisconnect {
    param([scriptblock]$Then)
    [void](Start-IbrGuiJob -Title 'Disconnect' -Context @{ Then = $Then } -Script {
            if (-not $IbrGuiWorker.Demo) { Disconnect-IbrGraph }
        } -OnSuccess {
            param($Result, $Context)
            [void]$Result
            $script:State.Connection = $null
            $script:State.Profile = $null
            $script:State.Plan = $null
            Set-IbrGuiPlan $null
            Write-IbrLog 'Disconnected.'
            Update-IbrGuiConnectionStatus
            if ($Context.Then) { & $Context.Then }
        })
}

function Test-IbrGuiWriteReady {
    <#
    .SYNOPSIS
        Checks that the session can write: delegated profile, write permissions granted.
    #>
    $connection = $script:State.Connection
    if ($null -eq $connection) { [void](Show-IbrGuiMessage -Text 'Connect to the target tenant first.' -Icon Warning); return $false }
    $notWritable = Test-IbrTenantProfileWritable -TenantProfile $script:State.Profile
    if ($notWritable) { [void](Show-IbrGuiMessage -Text $notWritable -Icon Warning); return $false }
    if ($Demo) { return $true }
    $needed = @(Get-IbrRequiredWritePermission -Types @($script:State.Catalog.types) | Where-Object { $_ -like '*.ReadWrite.All' })
    $missing = @($needed | Where-Object { $_ -notin @($connection.Scopes) })
    if ($missing.Count -gt 0) {
        $answer = Show-IbrGuiMessage -Text ("The current sign-in did not grant the write permissions:`n{0}`n`nSign in again with write permissions?" -f ($missing -join ', ')) -Icon Question -Buttons YesNo
        if ($answer -eq 'Yes') { Invoke-IbrGuiDisconnect -Then { Invoke-IbrGuiConnect -Write } }
        return $false
    }
    return $true
}

#endregion

#region Backup tab

function Initialize-IbrGuiTypeTable {
    $table = [Data.DataTable]::new('Types')
    [void]$table.Columns.Add('Selected', [bool])
    [void]$table.Columns.Add('MatrixId', [int])
    foreach ($name in @('Domain', 'Key', 'Name', 'Target', 'Validated', 'Api')) { [void]$table.Columns.Add($name, [string]) }
    foreach ($type in @($script:State.Catalog.types | Sort-Object matrixId)) {
        $row = $table.NewRow()
        $row['Selected'] = $true
        $row['MatrixId'] = [int]$type.matrixId
        $row['Domain'] = [string]$type.domain
        $row['Key'] = [string]$type.key
        $row['Name'] = [string]$type.displayName
        $row['Target'] = [string]$type.supportTarget
        $row['Validated'] = [string]$type.supportValidated
        $row['Api'] = [string]$type.api
        $table.Rows.Add($row)
    }
    $script:TypeTable = $table
    $script:Ui.TypesGrid.ItemsSource = $table.DefaultView
    $script:Ui.DomainFilterCombo.ItemsSource = @('All domains') + @($script:State.Catalog.types | ForEach-Object domain | Sort-Object -Unique)
    $script:Ui.DomainFilterCombo.SelectedIndex = 0
}

function Set-IbrGuiTypeSelection {
    param([bool]$Selected, [string]$Domain = '')
    foreach ($row in $script:TypeTable.Rows) {
        if (-not $Domain -or [string]$row['Domain'] -eq $Domain) { $row['Selected'] = $Selected }
    }
}

function Get-IbrGuiSelectedTypeKey {
    [void]$script:Ui.TypesGrid.CommitEdit()
    return @($script:TypeTable.Rows | Where-Object { [bool]$_['Selected'] } | ForEach-Object { [string]$_['Key'] })
}

function Update-IbrGuiTenantSelection {
    <#
    .SYNOPSIS
        Shows what the selected tenant profile is for and allows write permissions only for
        profiles that can be restored to. SignInOnly: the sign-in choice changed, the other fields
        that the user filled in stay as they are.
    #>
    param([switch]$SignInOnly)
    $u = $script:Ui
    $name = [string]$u.TenantCombo.SelectedItem
    if (-not $name) { return }
    try {
        $configured = Get-IbrTenantProfile -Config $script:State.Config -Tenant $name
        # Offered only when the profile has an app registration: without one the sign-in is already interactive.
        $hasApp = [bool]$configured.ClientId
        $u.InteractiveCheck.Visibility = $(if ($hasApp) { 'Visible' } else { 'Collapsed' })
        if (-not $hasApp) { $u.InteractiveCheck.IsChecked = $false }
        $tenantProfile = Get-IbrGuiSelectedProfile
    }
    catch { $u.InteractiveCheck.Visibility = 'Collapsed'; $u.TenantCombo.ToolTip = $_.Exception.Message; return }
    $writable = -not (Test-IbrTenantProfileWritable -TenantProfile $tenantProfile)
    $u.RequestWriteCheck.IsEnabled = $writable
    if (-not $writable) { $u.RequestWriteCheck.IsChecked = $false }
    $role = if ($tenantProfile.Usage -eq 'BackupOnly') { 'backup source only (read only, never restored to)' } elseif ($writable) { 'backup source and restore target' } else { 'backup source (certificate sign-in, read only)' }
    $text = '{0}: {1}, {2}, {3} sign-in{4}' -f $name, $tenantProfile.Environment, $role, $tenantProfile.AuthMode, $(if ($tenantProfile.RequireEncryption) { ', encrypted backups only' } else { '' })
    if ($tenantProfile.Description) { $text += ". " + $tenantProfile.Description }
    $u.TenantCombo.ToolTip = $text
    if ($SignInOnly) { return }
    # Default encryption of the profile: None for a Production profile only when its BackupEncryption says so.
    try { $u.EncryptionCombo.SelectedItem = (Resolve-IbrBackupEncryption -Config $script:State.Config -TenantProfile $tenantProfile).Kind } catch { $u.EncryptionCombo.SelectedItem = 'Password' }
    # Intune service release of the profile (entered by hand from the Tenant status page): a default, editable.
    $u.IntuneReleaseBox.Text = [string]$tenantProfile.IntuneServiceRelease
    $u.TargetIntuneReleaseBox.Text = [string]$tenantProfile.IntuneServiceRelease
}

function Get-IbrGuiIntuneRelease {
    <#
    .SYNOPSIS
        Intune service release typed in a GUI box ('' = the profile value, else Unknown). Throws
        on a value that is not 4 digits, before any job starts.
    #>
    param([string]$Text)
    $typed = ([string]$Text).Trim()
    $profileValue = if ($null -ne $script:State.Profile) { [string]$script:State.Profile.IntuneServiceRelease } else { '' }
    # The profile value keeps its checked date; a different typed value is dated now.
    if ($typed -and $typed -ne $profileValue) { return (Resolve-IbrIntuneServiceRelease -Release $typed) }
    if (-not $typed) { return (New-IbrIntuneServiceRelease -Release '') }
    return (Resolve-IbrIntuneServiceRelease -TenantProfile $script:State.Profile)
}

function Update-IbrGuiEncryptionState {
    $u = $script:Ui
    $kind = [string]$u.EncryptionCombo.SelectedItem
    $u.PasswordPanel.Visibility = $(if ($kind -eq 'Password') { 'Visible' } else { 'Collapsed' })
    $u.CertificatePanel.Visibility = $(if ($kind -eq 'Certificate') { 'Visible' } else { 'Collapsed' })
    $u.UnencryptedText.Visibility = $(if ($kind -eq 'None') { 'Visible' } else { 'Collapsed' })
    $u.IncludeSecretsCheck.IsEnabled = $kind -in @('Password', 'Certificate')
    if (-not $u.IncludeSecretsCheck.IsEnabled) { $u.IncludeSecretsCheck.IsChecked = $false }
    # A package holds its own key: it is saved with an encrypted backup only.
    $u.IncludePackagesCheck.IsEnabled = $kind -in @('Password', 'Certificate')
    # Unchecked while there is no encryption, then put back as it was.
    if (-not $u.IncludePackagesCheck.IsEnabled) { if ([bool]$u.IncludePackagesCheck.IsChecked) { $script:State.PackagesUnchecked = $true; $u.IncludePackagesCheck.IsChecked = $false } }
    elseif ($script:State.PackagesUnchecked) { $script:State.PackagesUnchecked = $false; $u.IncludePackagesCheck.IsChecked = $true }
    $u.PackagePanel.Visibility = $(if ([bool]$u.IncludePackagesCheck.IsChecked) { 'Visible' } else { 'Collapsed' })
}

function Get-IbrGuiBackupProtection {
    <#
    .SYNOPSIS
        Protection of a new backup from the Backup tab. The password is read from the password
        boxes as a SecureString and never kept in the window state.
    #>
    $u = $script:Ui
    switch ([string]$u.EncryptionCombo.SelectedItem) {
        'Password' {
            $first = $u.BackupPasswordBox.SecurePassword
            $second = $u.BackupPasswordConfirmBox.SecurePassword
            if ($first.Length -eq 0) { throw 'Type the archive password twice.' }
            if (-not (Test-IbrSecureStringEqual -First $first -Second $second)) { throw 'The two passwords are different.' }
            $protection = New-IbrPasswordProtection -Password $first
            # The window keeps no copy of the password once the backup has its own.
            $u.BackupPasswordBox.Clear()
            $u.BackupPasswordConfirmBox.Clear()
            return $protection
        }
        'Certificate' {
            $thumbprint = ([string]$u.EncryptionThumbprintBox.Text).Trim()
            if (-not $thumbprint) { throw 'Type the thumbprint of the encryption certificate.' }
            return (New-IbrCertificateProtection -Thumbprint $thumbprint)
        }
        default { return $null }
    }
}

function Read-IbrGuiArchiveProtection {
    <#
    .SYNOPSIS
        Key to open an archive: nothing for a folder or a certificate archive (the certificate is
        found in the store), the password asked in a dialog for a password archive.
    #>
    param([string]$Path)
    if (-not (Test-IbrArchivePath -Path $Path)) { return $null }
    $header = Read-IbrArchiveHeader -Path $Path
    if ([string]$header.protection.kind -ne 'Password') { return $null }
    if ($SmokeTest -and $null -ne $script:State.SmokePassword) { return [pscustomobject]@{ Kind = 'Password'; Password = $script:State.SmokePassword; Iterations = 0 } }
    $dialog = New-IbrGuiPasswordWindow -FileName (Split-Path -Path $Path -Leaf) -Owner $script:Ui.Window
    $box = $dialog.FindName('PasswordInput')
    if (-not $dialog.ShowDialog()) { throw 'Opening the encrypted backup was canceled.' }
    return [pscustomobject]@{ Kind = 'Password'; Password = $box.SecurePassword.Copy(); Iterations = 0 }
}

function Confirm-IbrGuiUnencryptedBackup {
    <#
    .SYNOPSIS
        Shows the risks of a backup without encryption, for each backup and every tenant. True: accepted.
    #>
    param([Parameter(Mandatory = $true)][string]$Folder)
    if ($SmokeTest) { Write-IbrLog '[Smoke test] Backup without encryption: risks accepted.'; return $true }
    $tenantProfile = $script:State.Profile
    $window = New-IbrGuiUnencryptedWindow -Tenant ([string]$tenantProfile.Name) -Environment ([string]$tenantProfile.Environment) -Folder $Folder -Risk @(Get-IbrUnencryptedBackupRisk) -Owner $script:Ui.Window
    if ($window.ShowDialog()) { return $true }
    Write-IbrLog 'Backup without encryption: risks not accepted, nothing was started.'
    return $false
}

function Invoke-IbrGuiBackup {
    param([scriptblock]$Then)
    if ($null -eq $script:State.Connection) { [void](Show-IbrGuiMessage -Text 'Connect to the tenant to back up first.' -Icon Warning); return }
    $keys = @(Get-IbrGuiSelectedTypeKey)
    if ($keys.Count -eq 0) { [void](Show-IbrGuiMessage -Text 'Select at least one type.' -Icon Warning); return }
    $root = if ($script:Ui.BackupRootBox.Text) { $script:Ui.BackupRootBox.Text } else { Get-IbrGuiRoot -Name BackupRoot }
    if (Test-IbrPathInside -Path $root -Parent $script:AppRoot) { [void](Show-IbrGuiMessage -Text 'The backup folder must be outside the application folder.' -Icon Warning); return }
    $config = $script:State.Config
    # Checked before the password boxes are read and cleared.
    $packageStore = ''; $packageSource = ''
    if ([bool]$script:Ui.IncludePackagesCheck.IsChecked) {
        $packageStore = Get-IbrGuiRoot -Name PackageStore
        $packageSource = ([string]$script:Ui.PackageSourceBox.Text).Trim()
        if ($packageSource -and -not (Test-Path -LiteralPath $packageSource -PathType Container)) { [void](Show-IbrGuiMessage -Text ("The folder with the package files does not exist:`n{0}" -f $packageSource) -Icon Warning); return }
    }
    $protection = Get-IbrGuiBackupProtection
    if ((Test-IbrTenantProfileEncryptionRequired -TenantProfile $script:State.Profile) -and $null -eq $protection) { [void](Show-IbrGuiMessage -Text ("Tenant profile '{0}' requires encrypted backups (RequireEncryption is true in the configuration): choose Password or Certificate encryption." -f $script:State.Profile.Name) -Icon Warning); return }
    $includeSecrets = [bool]$script:Ui.IncludeSecretsCheck.IsChecked -and $null -ne $protection
    try { $release = Get-IbrGuiIntuneRelease -Text $script:Ui.IntuneReleaseBox.Text } catch { [void](Show-IbrGuiMessage -Text $_.Exception.Message -Icon Warning); return }
    $registryRuns = Get-IbrGuiRoot -Name RunRoot
    if ($null -eq $protection) {
        if (-not (Confirm-IbrGuiUnencryptedBackup -Folder $root)) { return }
        Assert-IbrUnencryptedBackup -TenantProfile $script:State.Profile -Accepted
    }
    $script:BackupProgress.Current = $null
    $started = Start-IbrGuiJob -Title 'Backup' -Context @{ Then = $Then } -Arguments @($keys, $root, $script:State.Connection, [int]$config.Backup.MaxFileNameLength, [bool]$config.Backup.WriteContentFiles, $protection, $includeSecrets, $registryRuns, $release, $packageStore, $packageSource) -Script {
            param($Keys, $Root, $Connection, $MaxFileNameLength, $WriteContentFiles, $Protection, $IncludeSecrets, $RegistryRuns, $Release, $PackageStore, $PackageSource)
            $types = @(Select-IbrCatalogType -Catalog $IbrGuiWorker.Catalog -Key $Keys)
            $registry = Get-IbrRegistryExpectedObject -RunRoot ([string]$RegistryRuns) -TenantId ([string]$Connection.TenantId)
            $result = Invoke-IbrBackup -Catalog $IbrGuiWorker.Catalog -Types $types -BackupRoot $Root -TenantId $Connection.TenantId -TenantDisplayName ([string]$Connection.DisplayName) -Identity ([string]$Connection.Identity) -MaxFileNameLength $MaxFileNameLength -WriteContentFiles $WriteContentFiles -Protection $Protection -IncludeSecrets:$IncludeSecrets -Registry $registry -IntuneServiceRelease $Release -PackageStore $PackageStore -PackageSource $PackageSource -Progress {
                param($Steps, $Index, $Detail, $Objects)
                $IbrGuiBackupProgress.Current = @{ Steps = [string[]](@($Steps) + 'Checking the backup'); Index = [int]$Index; Detail = [string]$Detail; Objects = [int]$Objects }
            }
            $last = $IbrGuiBackupProgress.Current
            $IbrGuiBackupProgress.Current = @{ Steps = $last.Steps; Index = $last.Steps.Count - 1; Detail = ''; Objects = $last.Objects }
            $check = Test-IbrBackupPathIntegrity -Path $result.Path -Protection $Protection
            return [pscustomobject]@{ Path = $result.Path; Status = $result.Status; Valid = $check.Valid; Errors = @($check.Errors); Warnings = @($check.Warnings); Manifest = $result.Manifest; Encrypted = [bool]$result.Encrypted; Packages = @($result.Packages) }
        } -OnSuccess {
            param($Result, $Context)
            $objects = 0
            foreach ($type in @($Result.Manifest.types)) { $objects += [int]$type.count }
            $failedTypes = @($Result.Manifest.types | Where-Object { $_.status -eq 'Failed' } | ForEach-Object key)
            $limitedTypes = @($Result.Manifest.types | Where-Object { [int](Get-IbrObjectPropertyOrDefault $_ 'limitedItems' 0) -gt 0 })
            $limitationText = if ($limitedTypes.Count) { "`nKnown limitations (content not in the backup, keep the original files): " + (($limitedTypes | ForEach-Object { '{0} ({1})' -f $_.key, $_.limitedItems }) -join ', ') } else { '' }
            $encryptionText = if ($Result.Encrypted) { '   Encrypted: {0}, secret values: {1}' -f $Result.Manifest.encryption.protection, $Result.Manifest.secretValues } else { '   Not encrypted' }
            $script:Ui.BackupResultText.Text = ("Status: {0}   Integrity: {1}   Objects: {2}   Types: {3}{4}{5}`n{6}{7}" -f $Result.Status, $(if ($Result.Valid) { 'valid' } else { 'INVALID' }), $objects, @($Result.Manifest.types).Count, $(if ($failedTypes.Count) { '   Failed types: ' + ($failedTypes -join ', ') } else { '' }), $encryptionText, $Result.Path, $limitationText)
            $packageText = Get-IbrGuiPackageText -Package $Result.Packages
            if ($packageText) { $script:Ui.BackupResultText.Text += "`n" + $packageText }
            foreach ($type in $limitedTypes) { foreach ($limitation in @($type.limitations)) { Write-IbrLog ('{0}: known limitation for {1} object(s): {2}' -f $type.key, $type.limitedItems, $limitation) -Level WARN } }
            $script:State.LastBackupPath = $Result.Path
            foreach ($message in $Result.Warnings) { Write-IbrLog $message -Level WARN }
            if (-not $Result.Valid) { foreach ($message in $Result.Errors) { Write-IbrGuiError $message } }
            Update-IbrGuiBackupList
            if ($Context.Then) { & $Context.Then }
        }
    if ($started) {
        $script:State.BackupView = @{ Window = (New-IbrGuiProgressWindow -Owner $script:Ui.Window); Started = [datetime]::UtcNow; Seen = $false }
        $script:State.BackupView.Window.Show()
    }
}

#endregion

#region Backups tab

function Update-IbrGuiBackupList {
    $root = if ($script:Ui.BackupRootBox.Text) { $script:Ui.BackupRootBox.Text } else { Get-IbrGuiRoot -Name BackupRoot }
    $script:State.Backups = @(Get-IbrBackupList -BackupRoot $root)
    $script:Ui.BackupsGrid.ItemsSource = ConvertTo-IbrGuiItems $script:State.Backups
    $script:Ui.BackupsCountText.Text = '{0} backup(s) in {1}' -f $script:State.Backups.Count, $root
}

function Invoke-IbrGuiLoadBackup {
    param([string]$Path = '', [scriptblock]$Then)
    if (-not $Path) {
        $selected = $script:Ui.BackupsGrid.SelectedItem
        if ($null -eq $selected) { [void](Show-IbrGuiMessage -Text 'Select a backup in the list.' -Icon Warning); return }
        $Path = [string]$selected.Path
    }
    $protection = Read-IbrGuiArchiveProtection -Path $Path
    [void](Start-IbrGuiJob -Title 'Open backup' -Context @{ Path = $Path; Then = $Then } -Arguments @($Path, $protection) -Script {
            param($Path, $Protection)
            $IbrGuiWorker.Source = Open-IbrBackupSource -Path $Path -Catalog $IbrGuiWorker.Catalog -Protection $Protection
            # Needed again by a plan with the app packages: the key of the packages, and the types as opened.
            $IbrGuiWorker.SourceProtection = $Protection
            $IbrGuiWorker.SourceTypes = @{}
            foreach ($item in @($IbrGuiWorker.Source.Items)) { $IbrGuiWorker.SourceTypes[[string]$item.Key] = $item.Type }
            $packages = @{}
            foreach ($entry in @($IbrGuiWorker.Source.Integrity.Packages | Where-Object { $null -ne $_ })) { $packages[[string]$entry.appId] = $entry }
            # Explorer detail: object, notes and assignments only. Secret values stay in the worker.
            $details = @{}
            foreach ($item in @($IbrGuiWorker.Source.Items)) { $details[[string]$item.Key] = [pscustomobject]@{ File = [string]$item.File; Envelope = $item.Envelope; Assignments = $item.Assignments; Package = $(if ([string]$item.TypeKey -eq 'AppWithContent') { $packages[[string]$item.SourceId] }) } }
            $rows = foreach ($item in @($IbrGuiWorker.Source.Items)) {
                $type = @($IbrGuiWorker.Catalog.types | Where-Object { $_.key -eq $item.TypeKey })[0]
                # A refused file has no content: the object is listed with its problem.
                $info = if ($null -ne $item.Envelope) { $item.Envelope.ibr } else { [pscustomobject]@{ references = @(); warnings = @(); secretsNotExported = @() } }
                [pscustomobject][ordered]@{
                    Domain      = $(if ($type) { [string]$type.domain } else { '' })
                    Type        = [string]$item.TypeKey
                    Name        = [string]$item.DisplayName
                    Id          = [string]$item.SourceId
                    Assignments = @($item.Assignments).Count
                    References  = @($info.references).Count
                    Package     = $(if ([string]$item.TypeKey -eq 'AppWithContent' -and $packages.ContainsKey([string]$item.SourceId)) { [string]$packages[[string]$item.SourceId].status } else { '' })
                    Warnings    = @(@(Get-IbrObjectPropertyOrDefault $info 'warnings' @()) + @($info.secretsNotExported) + @(Get-IbrObjectPropertyOrDefault $info 'limitations' @()) | Where-Object { $_ }).Count
                    Limited     = @(Get-IbrObjectPropertyOrDefault $info 'limitations' @() | Where-Object { $_ }).Count -gt 0
                    Problems    = (@($item.Problems) -join ' | ')
                    Key         = [string]$item.Key
                }
            }
            return [pscustomobject]@{ Path = $IbrGuiWorker.Source.Path; TenantId = [string]$IbrGuiWorker.Source.Manifest.tenantId; Rows = @($rows); Integrity = $IbrGuiWorker.Source.Integrity; Details = $details; Encrypted = [bool]$IbrGuiWorker.Source.Encrypted; SecretValues = [int](Get-IbrObjectPropertyOrDefault $IbrGuiWorker.Source.Manifest 'secretValues' 0) }
        } -OnSuccess {
            param($Result, $Context)
            $script:State.SourcePath = $Result.Path
            $script:State.SourceRows = @($Result.Rows)
            $script:State.SourceItems = $Result.Details
            $script:Ui.ExplorerTypeCombo.ItemsSource = @('All types') + @($Result.Rows | ForEach-Object Type | Sort-Object -Unique)
            $script:Ui.ExplorerTypeCombo.SelectedIndex = 0
            Update-IbrGuiExplorerFilter
            $problems = @($Result.Rows | Where-Object { $_.Problems }).Count
            $limited = @($Result.Rows | Where-Object { $_.Limited }).Count
            # Each finding of the integrity check is in the log; the summary never says that the check passed when it did not.
            $integrityText = if (-not $Result.Integrity.Valid) { 'Integrity check FAILED: {0} finding(s), see the Log.' -f @($Result.Integrity.Errors).Count } elseif (@($Result.Integrity.Warnings).Count) { 'Integrity check passed with {0} warning(s), see the Log.' -f @($Result.Integrity.Warnings).Count } else { 'Integrity check passed (hashes only, the manifest is not signed).' }
            if ($problems) { $integrityText += " $problems object(s) do not pass the checks and cannot be restored." }
            $script:Ui.SourceSummaryText.ToolTip = (@(@($Result.Integrity.Errors) + @($Result.Integrity.Warnings) | Select-Object -First 15) + @([string]$Result.Integrity.Note)) -join "`n"
            $script:Ui.SourceSummaryText.Text = ("{0} object(s) from tenant {1}. {2}{3}" -f @($Result.Rows).Count, $Result.TenantId, ($integrityText + $(if ($limited) { " $limited object(s) saved without their content (known limitation): never restored automatically, keep the original files." } else { '' })), $(if ($Result.Encrypted) { ' Encrypted backup (authenticated); secret values included: {0}.' -f $Result.SecretValues } else { '' }))
            $script:Ui.RestoreSourceText.Text = $Result.Path
            $script:State.Plan = $null
            Set-IbrGuiPlan $null
            $packageText = Get-IbrGuiPackageText -Package $Result.Integrity.Packages
            if ($packageText) { $script:Ui.SourceSummaryText.Text += ' ' + $packageText + '.' }
            Write-IbrLog ("Backup opened: {0}" -f $Result.Path)
            if ($Context.Then) { & $Context.Then }
        })
}

function Update-IbrGuiExplorerFilter {
    if ($script:State.SearchTimer) { $script:State.SearchTimer.Stop() }
    $text = [string]$script:Ui.ExplorerSearchBox.Text
    $type = [string]$script:Ui.ExplorerTypeCombo.SelectedItem
    $rows = @($script:State.SourceRows | Where-Object {
            (-not $type -or $type -eq 'All types' -or $_.Type -eq $type) -and (-not $text -or $_.Name -like "*$text*" -or $_.Id -like "*$text*" -or $_.Type -like "*$text*")
        })
    $script:Ui.ExplorerGrid.ItemsSource = ConvertTo-IbrGuiItems $rows
    $script:Ui.ExplorerCountText.Text = '{0} / {1} object(s)' -f $rows.Count, @($script:State.SourceRows).Count
}

function Show-IbrGuiExplorerDetail {
    $row = $script:Ui.ExplorerGrid.SelectedItem
    $script:Ui.ContentWarningText.Visibility = 'Collapsed'
    if ($null -eq $row -or -not $script:State.SourcePath) { $script:Ui.ObjectDetailBox.Text = ''; return }
    $detail = $script:State.SourceItems[[string]$row.Key]
    if ($null -eq $detail -or $null -eq $detail.Envelope) { $script:Ui.ObjectDetailBox.Text = '(object file not readable)'; return }
    $envelope = $detail.Envelope
    $text = [Text.StringBuilder]::new()
    [void]$text.AppendLine(('File: {0}' -f $detail.File))
    if ($null -ne $detail.Package) { [void]$text.AppendLine(('App package: {0}{1}{2}' -f $detail.Package.status, $(if ([int64]$detail.Package.sizeEncrypted -gt 0) { ' ({0:N1} MB)' -f ([int64]$detail.Package.sizeEncrypted / 1MB) } else { '' }), $(if ($detail.Package.message) { ' - ' + $detail.Package.message } else { '' }))) }
    foreach ($note in @(Get-IbrObjectPropertyOrDefault $envelope.ibr 'limitations' @())) { if ($note) { [void]$text.AppendLine('Known limitation (not restored automatically): ' + $note) } }
    foreach ($note in @($envelope.ibr.warnings) + @($envelope.ibr.secretsNotExported)) { if ($note) { [void]$text.AppendLine('Note: ' + $note) } }
    foreach ($note in @(Get-IbrObjectPropertyOrDefault $envelope.ibr 'secretsIncluded' @())) { if ($note) { [void]$text.AppendLine('Secret value in the encrypted backup (not shown): ' + $note) } }
    foreach ($reference in @($envelope.ibr.references)) { [void]$text.AppendLine(('Reference: {0} {1} at {2}' -f $reference.kind, $reference.id, $reference.path)) }
    [void]$text.AppendLine()
    # Display only: the opened backup keeps its values, the text shown never has a secret one.
    $showContent = [bool]$script:Ui.ShowContentCheck.IsChecked
    $display = Get-IbrGuiDisplayObject -Envelope $envelope -ShowContent:$showContent
    if ($showContent) { $script:Ui.ContentWarningText.Visibility = 'Visible' }
    [void]$text.AppendLine((ConvertTo-IbrJson -InputObject $display.Object))
    if ($null -ne $detail.Assignments) {
        [void]$text.AppendLine()
        [void]$text.AppendLine('Assignments:')
        [void]$text.AppendLine((ConvertTo-IbrJson -InputObject @($detail.Assignments)))
    }
    $script:Ui.ObjectDetailBox.Text = $text.ToString()
}

function Invoke-IbrGuiVerifyBackup {
    param([scriptblock]$Then)
    $selected = $script:Ui.BackupsGrid.SelectedItem
    if ($null -eq $selected) { [void](Show-IbrGuiMessage -Text 'Select a backup in the list.' -Icon Warning); return }
    $path = [string]$selected.Path
    $protection = Read-IbrGuiArchiveProtection -Path $path
    [void](Start-IbrGuiJob -Title 'Verify backup' -Context @{ Then = $Then } -Arguments @($path, $protection, (Get-IbrGuiPackageStore)) -Script {
            param($Path, $Protection, $PackageStore)
            $check = Test-IbrBackupPathIntegrity -Path $Path -Protection $Protection
            # The packages are in the library, not in the backup: every one it says it saved is read completely.
            $needed = $check.Valid -and @($check.Packages | Where-Object { $null -ne $_ -and [string]$_.status -eq 'Saved' }).Count -gt 0
            if ($needed -and $PackageStore.Problem) { throw ('The packages of the backup cannot be checked. ' + $PackageStore.Problem) }
            $lines = @(if ($needed) { Test-IbrPackageLibrary -Entry @($check.Packages) -StoreRoot $PackageStore.Path -TenantId ([string]$check.Manifest.tenantId) -Protection $Protection })
            return [pscustomobject]@{ Valid = [bool]$check.Valid; Errors = @($check.Errors); Warnings = @($check.Warnings); Note = [string]$check.Note; Encrypted = (Test-IbrArchivePath -Path $Path); Packages = $check.Packages; PackageLines = $lines }
        } -OnSuccess {
            param($Check, $Context)
            foreach ($message in $Check.Warnings) { Write-IbrLog $message -Level WARN }
            foreach ($message in $Check.Errors) { Write-IbrLog $message -Level ERROR }
            $prefix = if ($Check.Encrypted) { 'Every chunk of the archive was authenticated (AES-256-GCM). ' } else { '' }
            $text = if ($Check.Valid) { $prefix + 'The backup is valid: every file is in the manifest and matches its SHA256 hash.' } else { "The backup is NOT valid:`n`n" + (@($Check.Errors | Select-Object -First 10) -join "`n") }
            if (@($Check.Warnings).Count) { $text += "`n`nWarnings:`n" + (@($Check.Warnings | Select-Object -First 10) -join "`n") }
            $badPackages = @($Check.PackageLines | Where-Object { -not $_.Valid })
            foreach ($line in $badPackages) { Write-IbrLog ('Package NOT valid: {0} ({1}): {2}' -f ($line.Apps -join ', '), $line.PackageId, $line.Error) -Level ERROR }
            $packageText = Get-IbrGuiPackageText -Package $Check.Packages
            if ($packageText) {
                $text += "`n`n{0}.`nPackage library: {1} package(s) read completely and valid, {2} not valid." -f $packageText, @($Check.PackageLines | Where-Object Valid).Count, $badPackages.Count
                if ($badPackages.Count) { $text += "`n" + (@($badPackages | Select-Object -First 10 | ForEach-Object { '{0}: {1}' -f ($_.Apps -join ', '), $_.Error }) -join "`n") }
            }
            $text += "`n`n" + $Check.Note
            Write-IbrLog $text
            $script:State.LastVerify = $Check
            [void](Show-IbrGuiMessage -Text $text -Icon $(if ($Check.Valid -and $badPackages.Count -eq 0) { 'Information' } else { 'Error' }))
            if ($Context.Then) { & $Context.Then }
        })
}

function Invoke-IbrGuiCompare {
    <#
    .SYNOPSIS
        Two backups selected: compares them (older one as reference). One backup selected and a
        connected tenant: compares the backup with the tenant (read through a temporary,
        unencrypted backup removed afterwards). Writes compare.json and compare.html.
    #>
    param([scriptblock]$Then)
    $selected = @($script:Ui.BackupsGrid.SelectedItems | Sort-Object CreatedUtc)
    if ($selected.Count -eq 0 -or $selected.Count -gt 2) { [void](Show-IbrGuiMessage -Text 'Select two backups to compare them, or one backup to compare it with the connected tenant.' -Icon Warning); return }
    if ($selected.Count -eq 1 -and $null -eq $script:State.Connection) { [void](Show-IbrGuiMessage -Text 'Connect to a tenant to compare the backup with it, or select a second backup.' -Icon Warning); return }
    $reference = [string]$selected[0].Path
    $difference = if ($selected.Count -eq 2) { [string]$selected[1].Path } else { '' }
    $referenceProtection = Read-IbrGuiArchiveProtection -Path $reference
    $differenceProtection = if ($difference) { Read-IbrGuiArchiveProtection -Path $difference } else { $null }
    $runRoot = Get-IbrGuiRoot -Name RunRoot
    $connection = $script:State.Connection
    [void](Start-IbrGuiJob -Title 'Compare' -Context @{ Then = $Then } -Arguments @($reference, $referenceProtection, $difference, $differenceProtection, $runRoot, $connection) -Script {
            param($Reference, $ReferenceProtection, $Difference, $DifferenceProtection, $RunRoot, $Connection)
            $catalog = $IbrGuiWorker.Catalog
            $left = Open-IbrBackupSource -Path $Reference -Catalog $catalog -Protection $ReferenceProtection
            if ($Difference) {
                $right = Open-IbrBackupSource -Path $Difference -Catalog $catalog -Protection $DifferenceProtection
                $labels = @('Older backup', 'Newer backup')
            }
            else {
                $types = @($catalog.types | Where-Object { $_.key -in @($left.Items.TypeKey) })
                $temp = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IBR-Compare-' + [guid]::NewGuid().ToString('N'))
                try {
                    $live = Invoke-IbrBackup -Catalog $catalog -Types $types -BackupRoot $temp -TenantId $Connection.TenantId -Identity ([string]$Connection.Identity) -WriteContentFiles $false -Registry (Get-IbrRegistryExpectedObject -RunRoot ([string]$RunRoot) -TenantId ([string]$Connection.TenantId))
                    $right = Open-IbrBackupSource -Path $live.Path -Catalog $catalog
                    $right.Path = 'tenant ' + $Connection.TenantId
                }
                finally { if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force } }
                $labels = @('Backup', 'Tenant')
            }
            $comparison = Compare-IbrBackupSource -Reference $left -Difference $right -Catalog $catalog -ReferenceLabel $labels[0] -DifferenceLabel $labels[1]
            $folder = Join-Path (Join-Path (Join-Path $RunRoot (Get-IbrSafeFileName -Name ([string]$left.Manifest.tenantId) -MaxLength 120)) 'compare') ([datetime]::UtcNow.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture))
            $report = Save-IbrCompareReport -Comparison $comparison -Folder $folder -Confirm:$false
            foreach ($item in @($comparison.items | Where-Object { $_.status -ne 'Same' })) { Write-IbrLog ("Compare: {0} {1} {2} {3}" -f $item.status, $item.typeKey, $item.displayName, ((@($item.differences) | Select-Object -First 3) -join '; ')) }
            return [pscustomobject]@{ Summary = $comparison.summary; Html = $report.Html; Labels = $labels; Notes = @($comparison.notes) }
        } -OnSuccess {
            param($Result, $Context)
            $script:State.LastCompare = $Result.Html
            $script:State.LastCompareSummary = $Result.Summary
            $script:Ui.OpenCompareButton.IsEnabled = $true
            $summary = $Result.Summary
            $text = "Same: {0}`nChanged: {1}`nOnly in {2}: {3}`nOnly in {4}: {5}`nNot compared: {6}{7}`n`nReport: {8}" -f $summary.Same, $summary.Changed, $Result.Labels[0], $summary.OnlyInReference, $Result.Labels[1], $summary.OnlyInDifference, $summary.NotCompared, $(if ($Result.Notes.Count) { "`n`n" + ($Result.Notes -join "`n") } else { '' }), $Result.Html
            Write-IbrLog ('Comparison: ' + ($text -replace "`n", '; '))
            [void](Show-IbrGuiMessage -Text $text -Icon $(if ([int]$summary.NotCompared -gt 0) { 'Warning' } else { 'Information' }))
            if ($Context.Then) { & $Context.Then }
        })
}

#endregion

#region Restore tab

function Set-IbrGuiPlan {
    param($Result)
    $u = $script:Ui
    if ($null -eq $Result) {
        $script:State.Plan = $null
        $u.PlanGrid.ItemsSource = $null
        $u.MappingGrid.ItemsSource = $null
        $u.PlanSummaryText.Text = 'No plan. Open a backup, connect to the target tenant and build a plan.'
        $u.RestoreResultGrid.ItemsSource = $null
        Update-IbrGuiCommandState
        return
    }
    $script:State.Plan = $Result.Plan
    $planRows = foreach ($item in @($Result.Plan.items)) {
        [pscustomobject][ordered]@{
            Order = $item.order; Action = $item.action; Type = $item.typeKey; Name = $item.displayName; Match = $item.match
            Assign = $(if ($item.assign) { 'Yes' } else { '' }); Notes = (@(@($item.reasons) + @($Result.AssignmentNotes[[string]$item.key]) + @($item.limitations) | Where-Object { $_ }) -join ' | ')
        }
    }
    $u.PlanGrid.ItemsSource = ConvertTo-IbrGuiItems @($planRows | Sort-Object { if ($null -ne $_.Order -and [int]$_.Order -ge 0) { [int]$_.Order } else { 100000 } }, Type, Name)
    $u.MappingGrid.ItemsSource = ConvertTo-IbrGuiItems @($Result.Mapping | Where-Object { $_.kind -in @('Group', 'AssignmentFilter', 'ScopeTag', 'App') -or $_.status -ne 'Mapped' })
    $summary = $Result.Plan.summary
    $u.PlanSummaryText.Text = ("Target {0}   Mode {1}   Create {2}   Update {3}   Assign {4}   Skip {5}   Blocked {6}" -f $Result.Plan.targetTenantId, $Result.Plan.mode, $summary.Create, $summary.Update, $summary.Assign, $summary.Skip, $summary.Blocked)
    $packageText = Get-IbrGuiPlanPackageText -Plan $Result.Plan
    if ($packageText) { $u.PlanSummaryText.Text += '   ' + $packageText }
    $releaseCheck = $Result.Plan.intuneServiceRelease
    if ($null -ne $releaseCheck) { $u.PlanSummaryText.Text += ('   Intune release: {0}' -f $(if ($releaseCheck.comparison -eq 'Different') { 'DIFFERENT (' + $releaseCheck.source.release + ' / ' + $releaseCheck.target.release + '), not blocking' } else { $releaseCheck.comparison })) }
    $u.RestoreResultGrid.ItemsSource = $null
    Update-IbrGuiCommandState
}

function Get-IbrGuiPlanPackageText {
    # Packages a plan sends to Intune; empty when it sends none.
    param([Parameter(Mandatory = $true)]$Plan)
    $sent = @($Plan.items | Where-Object { $_.action -eq 'Create' -and $_.PSObject.Properties['package'] })
    if ($sent.Count -eq 0) { return '' }
    $bytes = [int64]0
    foreach ($item in $sent) { $bytes += [int64]$item.package.sizeEncrypted }
    return ('App packages to send {0} ({1:N1} MB)' -f $sent.Count, ($bytes / 1MB))
}

function Get-IbrGuiRestoreOption {
    $u = $script:Ui
    return @{
        Mode                      = [string]$u.ModeCombo.SelectedItem
        AssignmentMode            = [string]$u.AssignmentModeCombo.SelectedItem
        CopySuffix                = [string]$u.CopySuffixBox.Text
        AllowUnvalidatedTypes     = [bool]$u.ValidationModeCheck.IsChecked
        SkipUnresolvedAssignments = [bool]$u.SkipUnresolvedCheck.IsChecked
        MappingFile               = [string]$u.MappingFileBox.Text
        PackageStore              = $(if ([bool]$u.RestorePackagesCheck.IsChecked) { Get-IbrGuiRoot -Name PackageStore } else { '' })
        IncludeType               = @(if ([bool]$u.OnlySelectedTypesCheck.IsChecked) { Get-IbrGuiSelectedTypeKey })
        TargetIntuneServiceRelease = (Get-IbrGuiIntuneRelease -Text $u.TargetIntuneReleaseBox.Text)
    }
}

function Invoke-IbrGuiBuildPlan {
    param([scriptblock]$Then)
    if ($null -eq $script:State.Connection) { [void](Show-IbrGuiMessage -Text 'Connect to the target tenant first.' -Icon Warning); return }
    if (-not $script:State.SourcePath) { [void](Show-IbrGuiMessage -Text 'Open a backup first (Backups tab).' -Icon Warning); return }
    if ((Get-IbrTenantProfileUsage -TenantProfile $script:State.Profile) -eq 'BackupOnly') { [void](Show-IbrGuiMessage -Text (Test-IbrTenantProfileWritable -TenantProfile $script:State.Profile) -Icon Warning); return }
    try { $options = Get-IbrGuiRestoreOption } catch { [void](Show-IbrGuiMessage -Text $_.Exception.Message -Icon Warning); return }
    $planRunRoot = Get-IbrGuiRoot -Name RunRoot
    [void](Start-IbrGuiJob -Title 'Build restore plan' -Context @{ Then = $Then } -Arguments @($options, $script:State.Profile.Environment, $script:State.Connection.TenantId, $planRunRoot) -Script {
            param($Options, $Environment, $TargetTenantId, $RunRoot)
            $source = $IbrGuiWorker.Source
            $catalog = $IbrGuiWorker.Catalog
            # Each plan starts from the backup as opened: a plan without the packages never creates an app with content.
            foreach ($item in @($source.Items)) {
                $item.Type = $IbrGuiWorker.SourceTypes[[string]$item.Key]
                if ($null -ne $item.PSObject.Properties['Package']) { $item.PSObject.Properties.Remove('Package') }
            }
            if ($Options.PackageStore) { Write-IbrLog ('Package library={0}; apps with a saved package: {1}' -f $Options.PackageStore, (Enable-IbrPackageRestore -Source $source -StoreRoot $Options.PackageStore -Protection $IbrGuiWorker.SourceProtection)) }
            $mapping = if ($Options.MappingFile) { Import-IbrMappingFile -Path $Options.MappingFile -SourceTenantId ([string]$source.Manifest.tenantId) -TargetTenantId $TargetTenantId } else { $null }
            $kinds = @($source.Items | Where-Object { $null -ne $_.Envelope } | ForEach-Object { @($_.Envelope.ibr.references) } | ForEach-Object kind)
            $types = @($catalog.types | Where-Object { $_.key -in @($source.Items.TypeKey) -or $_.referenceKind -in $kinds })
            $inventory = Get-IbrTargetInventory -Catalog $catalog -Types $types
            foreach ($key in $inventory.Errors.Keys) { Write-IbrLog ("Target inventory of {0} failed: {1}" -f $key, $inventory.Errors[$key]) -Level WARN }
            $IbrGuiWorker.Map = New-IbrReferenceMap -Source $source -Catalog $catalog -Inventory $inventory -TargetTenantId $TargetTenantId -MappingFile $mapping -RunRoot $RunRoot
            $arguments = @{
                Source = $source; Catalog = $catalog; Map = $IbrGuiWorker.Map; Mode = $Options.Mode; AssignmentMode = $Options.AssignmentMode; CopySuffix = $Options.CopySuffix
                TargetEnvironment = $Environment; AllowUnvalidatedTypes = $Options.AllowUnvalidatedTypes; SkipUnresolvedAssignments = $Options.SkipUnresolvedAssignments
                TargetIntuneServiceRelease = $Options.TargetIntuneServiceRelease
            }
            if (@($Options.IncludeType).Count -gt 0) { $arguments['IncludeType'] = @($Options.IncludeType) }
            $IbrGuiWorker.Plan = New-IbrRestorePlan @arguments
            $releaseCheck = $IbrGuiWorker.Plan.intuneServiceRelease
            Write-IbrLog ([string]$releaseCheck.message) -Level $(if ($releaseCheck.comparison -eq 'Different') { 'WARN' } else { 'INFO' })
            $assignmentNotes = Get-IbrPlanAssignmentNote -Plan $IbrGuiWorker.Plan -Source $source -Map $IbrGuiWorker.Map
            foreach ($text in @($assignmentNotes.Values | ForEach-Object { $_ })) { Write-IbrLog $text -Level WARN }
            $mappingRows = foreach ($entry in @($IbrGuiWorker.Map.Entries.Values)) {
                [pscustomobject][ordered]@{ kind = $entry.kind; sourceName = $entry.sourceName; status = $entry.status; targetName = $entry.targetName; method = $entry.method; reason = $entry.reason; sourceId = $entry.sourceId; targetId = $entry.targetId }
            }
            return [pscustomobject]@{ Plan = $IbrGuiWorker.Plan; AssignmentNotes = $assignmentNotes; Mapping = @($mappingRows | Sort-Object kind, sourceName) }
        } -OnSuccess {
            param($Result, $Context)
            Set-IbrGuiPlan $Result
            $script:Ui.TermsCheck.IsChecked = $false
            $script:Ui.RestoreTabs.SelectedIndex = 0
            if ($Context.Then) { & $Context.Then }
        })
}

function Confirm-IbrGuiTermsOfUse {
    <#
    .SYNOPSIS
        Asks the terms of use once for each Windows user and version. False: the window does not open.
    #>
    if (Test-IbrTermsAccepted) { return $true }
    $window = New-IbrGuiTermsWindow -Text (Get-IbrTermsText -AppRoot $script:AppRoot)
    if (-not $window.ShowDialog()) { Write-IbrLog 'Terms of use not accepted: the application is closed.'; return $false }
    Write-IbrLog ('Terms of use {0} accepted.' -f (Get-IbrTermsVersion))
    # Accepted all the same when it cannot be recorded: it is asked again next time.
    try { Save-IbrTermsAcceptance -Confirm:$false } catch { Write-IbrLog ('The acceptance could not be recorded and will be asked again: {0}' -f $_.Exception.Message) -Level WARN }
    return $true
}

function Show-IbrGuiTermsOfUse {
    $window = New-IbrGuiTermsWindow -Text (Get-IbrTermsText -AppRoot $script:AppRoot) -ReadOnly -Owner $script:Ui.Window
    [void]$window.ShowDialog()
}

function Test-IbrGuiTermsCheck {
    # Asked before each write, in addition to the typed tenant id and the Production box.
    param([Parameter(Mandatory = $true)][ValidateSet('TermsCheck', 'ResumeTermsCheck', 'RollbackTermsCheck')][string]$Name, [Parameter(Mandatory = $true)][string]$Operation)
    if (-not [bool]$script:Ui[$Name].IsChecked) {
        [void](Show-IbrGuiMessage -Text ("Tick 'I accept the terms of use' before a {0}. It writes to the tenant: you are responsible for its result." -f $Operation) -Icon Warning)
        return $false
    }
    Write-IbrLog ('Terms of use accepted for this {0}.' -f $Operation)
    return $true
}

function Confirm-IbrGuiRestore {
    $u = $script:Ui
    $connection = $script:State.Connection
    $plan = $script:State.Plan
    if ([string]$plan.targetTenantId -ne [string]$connection.TenantId) { [void](Show-IbrGuiMessage -Text 'The plan was built for another tenant. Build it again.' -Icon Warning); return $false }
    $typed = ([string]$u.ConfirmTenantBox.Text).Trim()
    if ($typed -ne [string]$connection.TenantId) {
        [void](Show-IbrGuiMessage -Text ("To confirm, type the id of the target tenant in 'Confirm target tenant id':`n{0}" -f $connection.TenantId) -Icon Warning)
        return $false
    }
    if ($script:State.Profile.Environment -eq 'Production' -and -not [bool]$u.ProductionConfirmCheck.IsChecked) {
        [void](Show-IbrGuiMessage -Text 'The target is a Production tenant: tick the production confirmation first.' -Icon Warning)
        return $false
    }
    if (-not (Test-IbrGuiTermsCheck -Name TermsCheck -Operation restore)) { return $false }
    $summary = $plan.summary
    $text = "Restore to tenant {0} ({1})?`n`nCreate: {2}`nUpdate: {3}`nAssign: {4}`nBlocked or skipped (not written): {5}`n`nEvery write is journaled; a rollback is available from the Runs tab." -f $connection.TenantId, $script:State.Profile.Environment, $summary.Create, $summary.Update, $summary.Assign, ([int]$summary.Skip + [int]$summary.Blocked)
    $packageText = Get-IbrGuiPlanPackageText -Plan $plan
    if ($packageText) { $text += "`n`n{0}." -f $packageText }
    return ((Show-IbrGuiMessage -Text $text -Icon Question -Buttons YesNo) -eq 'Yes')
}

function Invoke-IbrGuiRestore {
    param([scriptblock]$Then)
    if (-not (Test-IbrGuiWriteReady)) { return }
    if ($null -eq $script:State.Plan) { [void](Show-IbrGuiMessage -Text 'Build a plan first.' -Icon Warning); return }
    if (-not (Confirm-IbrGuiRestore)) { Write-IbrLog 'Restore not confirmed: nothing was written.'; return }
    $runRoot = Get-IbrGuiRoot -Name RunRoot
    [void](Start-IbrGuiJob -Title 'Restore' -Context @{ Then = $Then } -Arguments @($runRoot) -Script {
            param($RunRoot)
            $plan = $IbrGuiWorker.Plan
            $source = $IbrGuiWorker.Source
            # Same protections as the command line, before any write: the change preview (GET only) must succeed for
            # every object, every Settings Catalog setting must be known by the target tenant, and only the writes of
            # the plan can be sent (the first other write stops every later one).
            $preview = @(Get-IbrPlanChangePreview -Plan $plan -Source $source -Map $IbrGuiWorker.Map)
            $failed = @($preview | Where-Object { $_.status -in @('Error', 'TargetMissing') })
            foreach ($item in $failed) { Write-IbrLog ('Change preview {0} {1} {2}: {3} - {4}' -f $item.action, $item.typeKey, $item.displayName, $item.status, $item.message) -Level ERROR }
            if ($failed.Count -gt 0) { throw ('The change preview failed for {0} object(s): the restore is stopped and nothing was written. The log gives each object.' -f $failed.Count) }
            Assert-IbrSettingDefinition -Plan $plan -Source $source
            $writes = if ($preview.Count -gt 0) { Get-IbrPlanWritePattern -Plan $plan -Source $source -Preview $preview } else { Get-IbrPlanWritePattern -Plan $plan -Source $source }
            $patterns = @($writes.Allowed)
            if ($patterns.Count -eq 0) { $patterns = @('^$') }
            Set-IbrGraphWritePolicy -AllowedPattern $patterns -CreatePattern $writes.Create -Confirm:$false
            Write-IbrLog ('Write policy: only the writes of the plan are allowed ({0}), and writes under the objects this run creates.' -f ($patterns -join ' ; '))
            try {
                $run = Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $IbrGuiWorker.Catalog -Map $IbrGuiWorker.Map -RunRoot $RunRoot -PackageProgress { param($Name, $Sent, $Total) $IbrGuiUpload.Name = $Name; $IbrGuiUpload.Sent = $Sent; $IbrGuiUpload.Total = $(if ($Sent -lt $Total) { $Total } else { 0 }) } -Confirm:$false
                $policy = Get-IbrGraphWritePolicyState
                return [pscustomobject]@{ Run = $run; Refused = @(if ($null -ne $policy) { $policy.Refused }) }
            }
            finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
        } -OnSuccess {
            param($Result, $Context)
            foreach ($refused in @($Result.Refused)) { Write-IbrGuiError ("Unexpected write refused, the restore was stopped: {0}" -f $refused) }
            Set-IbrGuiRunResult $Result.Run
            $script:Ui.ConfirmTenantBox.Text = ''
            $script:Ui.ProductionConfirmCheck.IsChecked = $false
            $script:Ui.TermsCheck.IsChecked = $false
            $script:State.Plan = $null
            Update-IbrGuiRunList
            Update-IbrGuiCommandState
            if ($Context.Then) { & $Context.Then }
        })
}

function Set-IbrGuiRunResult {
    param($Run)
    $script:State.LastRun = $Run
    $rows = foreach ($item in @($Run.Items)) {
        [pscustomobject][ordered]@{
            Type = $item.typeKey; Name = $item.displayName; Action = $item.action; Status = $item.status
            Validation = $(if ($item.validation) { [string]$item.validation.status } else { '' })
            Operations = (@($item.operations) -join ', ')
            Notes = (@(@($item.limitations) + @($(if ($item.error) { $item.error })) + @($(if ($item.validation) { @($item.validation.undocumented) })) | Where-Object { $_ }) -join ' | ')
        }
    }
    $script:Ui.RestoreResultGrid.ItemsSource = ConvertTo-IbrGuiItems $rows
    $report = $Run.Report
    $script:Ui.PlanSummaryText.Text = ("Restore {0}: {1}. Succeeded {2}, failed {3}, skipped {4}. Validation: verified {5}, partial {6}, failed {7}. Folder: {8}" -f $Run.RunId, $Run.Status, $report.counts.Succeeded, $report.counts.Failed, $report.counts.Skipped, $report.validation.Verified, $report.validation.Partial, $report.validation.Failed, $Run.RunFolder)
    $script:Ui.RestoreTabs.SelectedIndex = 2
}

function Export-IbrGuiMapping {
    if ($null -eq $script:State.Plan) { [void](Show-IbrGuiMessage -Text 'Build a plan first.' -Icon Warning); return }
    $path = Select-IbrGuiFile -Title 'Save the mapping file' -Filter 'Mapping file (*.json)|*.json' -Save -FileName ('mapping-{0}.json' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    if (-not $path) { return }
    [void](Start-IbrGuiJob -Title 'Save mapping file' -Arguments @($path) -Script {
            param($Path)
            Export-IbrReferenceMap -Map $IbrGuiWorker.Map -Path $Path -Confirm:$false
            return $Path
        } -OnSuccess {
            param($Path)
            $script:Ui.MappingFileBox.Text = $Path
            Write-IbrLog ("Mapping file saved: {0}. Set targetId on the entries to choose, then build the plan again." -f $Path)
        })
}

#endregion

#region Runs tab

function Update-IbrGuiRunList {
    $root = Get-IbrGuiRoot -Name RunRoot
    $script:State.Runs = @(Get-IbrRestoreRunList -RunRoot $root)
    $script:Ui.RunsGrid.ItemsSource = ConvertTo-IbrGuiItems $script:State.Runs
    $script:Ui.RunsCountText.Text = '{0} restore run(s) in {1}' -f $script:State.Runs.Count, $root
    $script:Ui.RollbackGrid.ItemsSource = $null
}

function Read-IbrGuiPassword {
    # Password asked in a dialog, or $null when it is canceled.
    param([Parameter(Mandatory = $true)][string]$Label)
    if ($SmokeTest) { return $script:State.SmokePassword }
    $dialog = New-IbrGuiPasswordWindow -FileName $Label -Owner $script:Ui.Window
    $box = $dialog.FindName('PasswordInput')
    if (-not $dialog.ShowDialog()) { return $null }
    return $box.SecurePassword.Copy()
}

function Invoke-IbrGuiRegisterExport {
    <#
    .SYNOPSIS
        Writes the restore register of the connected tenant to a new file, with a password typed twice.
    #>
    param([string]$Path = '')
    if ($null -eq $script:State.Connection) { [void](Show-IbrGuiMessage -Text 'Connect to the tenant of the register first.' -Icon Warning); return }
    $tenantId = [string]$script:State.Connection.TenantId
    if (-not $Path) { $Path = Select-IbrGuiFile -Title 'Export the restore register' -Filter 'Restore register (*.ibrreg)|*.ibrreg' -Save -FileName ('restore-register-{0}-{1}.ibrreg' -f $tenantId, (Get-Date -Format 'yyyyMMdd-HHmmss')) }
    if (-not $Path) { return }
    $first = Read-IbrGuiPassword -Label 'the new register (12 characters or more)'
    if ($null -eq $first) { return }
    $second = Read-IbrGuiPassword -Label 'the new register, a second time'
    if ($null -eq $second) { return }
    if (-not (Test-IbrSecureStringEqual -First $first -Second $second)) { throw 'The two passwords are different.' }
    [void](Start-IbrGuiJob -Title 'Export register' -Arguments @((Get-IbrGuiRoot -Name RunRoot), $tenantId, $Path, (New-IbrPasswordProtection -Password $first)) -Script {
            param($RunRoot, $TenantId, $Path, $Protection)
            return (Export-IbrRestoreRegister -RunRoot $RunRoot -TenantId $TenantId -Path $Path -Protection $Protection -Confirm:$false)
        } -OnSuccess { param($Result) Show-IbrGuiRegisterResult -Result $Result -Done exported })
}

function Invoke-IbrGuiRegisterImport {
    <#
    .SYNOPSIS
        Imports a restore register for the connected tenant. A plan built before is dropped: it did not know
        the objects of the register.
    #>
    param([string]$Path = '')
    if ($null -eq $script:State.Connection) { [void](Show-IbrGuiMessage -Text 'Connect to the tenant of the register first.' -Icon Warning); return }
    if (-not $Path) { $Path = Select-IbrGuiFile -Title 'Import a restore register' -Filter 'Restore register (*.ibrreg)|*.ibrreg' }
    if (-not $Path) { return }
    $password = Read-IbrGuiPassword -Label (Split-Path -Path $Path -Leaf)
    if ($null -eq $password) { return }
    [void](Start-IbrGuiJob -Title 'Import register' -Arguments @($Path, (Get-IbrGuiRoot -Name RunRoot), [string]$script:State.Connection.TenantId, ([pscustomobject]@{ Kind = 'Password'; Password = $password; Iterations = 0 })) -Script {
            param($Path, $RunRoot, $TenantId, $Protection)
            return (Import-IbrRestoreRegister -Path $Path -RunRoot $RunRoot -TenantId $TenantId -Catalog $IbrGuiWorker.Catalog -Protection $Protection -Confirm:$false)
        } -OnSuccess {
            param($Result)
            $dropped = $null -ne $script:State.Plan
            $script:State.Plan = $null
            Clear-IbrGuiResumePreview
            Update-IbrGuiCommandState
            Show-IbrGuiRegisterResult -Result $Result -Done imported -Note $(if ($dropped) { ' Build the restore plan again.' } else { '' })
        })
}

function Show-IbrGuiRegisterResult {
    param([Parameter(Mandatory = $true)]$Result, [Parameter(Mandatory = $true)][string]$Done, [string]$Note = '')
    $script:State['LastRegister'] = $Result
    $text = 'Restore register {0}: {1} run(s), {2} object(s) created, {3} creation(s) to check.{4}' -f $Done, $Result.Runs, $Result.Objects, $Result.Problems, $Note
    Write-IbrLog ('{0} File: {1}' -f $text, $Result.Path)
    if (-not $SmokeTest) { [void](Show-IbrGuiMessage -Text ("{0}`n`n{1}" -f $text, $Result.Path) -Icon $(if ($Result.Problems -gt 0) { 'Warning' } else { 'Information' })) }
}

function Show-IbrGuiRunSeal {
    <#
    .SYNOPSIS
        Shows the seal of the selected run. A run whose seal cannot be checked also says it in the last
        question of its resume and rollback; a changed run is refused by the engine.
    #>
    param($Run)
    $script:State['RunSealNote'] = ''
    $script:Ui.RunSealText.Text = ''
    if ($null -eq $Run) { return }
    $seal = Test-IbrRunSeal -RunFolder ([string]$Run.Folder)
    $label = switch ($seal.State) { 'Valid' { 'Seal valid' } 'Altered' { 'RUN CHANGED - resume and rollback refused' } default { 'Seal not checked' } }
    $script:Ui.RunSealText.Text = '{0}: {1}' -f $label, $seal.Message
    $script:Ui.RunSealText.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $(switch ($seal.State) { 'Valid' { 'Ibr.SuccessText' } 'Altered' { 'Ibr.Danger' } default { 'Ibr.WarningText' } }))
    if ($seal.State -notin @('Valid', 'Altered')) { $script:State['RunSealNote'] = "`n`nNo seal could be checked for this run: {0} Continue only if you know that nobody changed its folder." -f $seal.Message }
}

function Show-IbrGuiRunDetail {
    <#
    .SYNOPSIS
        Lists the operations of the selected run that a rollback can handle, newest first, with
        their dependencies (Get-IbrRollbackSelectionModel). Operations that cannot be rolled back
        cannot be ticked; ticking a CREATE unticks and locks the changes its deletion undoes.
    #>
    param($RollbackResult)
    $run = $script:Ui.RunsGrid.SelectedItem
    Clear-IbrGuiRollbackPreview
    $script:State.RollbackCheck = $null
    Clear-IbrGuiResumePreview
    Show-IbrGuiRunSeal -Run $run
    if ($null -eq $run) { $script:Ui.RollbackGrid.ItemsSource = $null; $script:RollbackTable = $null; $script:Ui.RollbackSelectionText.Text = ''; Update-IbrGuiCommandState; return }
    $table = [Data.DataTable]::new('Rollback')
    [void]$table.Columns.Add('Selected', [bool])
    [void]$table.Columns.Add('Selectable', [bool])
    [void]$table.Columns.Add('Seq', [int])
    [void]$table.Columns.Add('CoveredBy', [int])
    foreach ($name in @('Operation', 'Type', 'Name', 'RealName', 'Rollback', 'Depends', 'State', 'Preview', 'Writes', 'Result', 'Verification')) { [void]$table.Columns.Add($name, [string]) }
    $model = @(Get-IbrRollbackSelectionModel -RunFolder ([string]$run.Folder))
    foreach ($item in $model) {
        $row = $table.NewRow()
        $row['Selectable'] = [bool]$item.selectable
        $row['Selected'] = [bool]$item.selectable
        $row['Seq'] = [int]$item.seq
        $row['CoveredBy'] = [int]$item.coveredBySeq
        $row['Operation'] = [string]$item.operation
        $row['Type'] = [string]$item.typeKey
        $row['Name'] = [string]$item.displayName
        $row['Rollback'] = [string]$item.rollback
        $row['Depends'] = Get-IbrGuiRollbackDependencyText -Item $item
        $row['State'] = [string]$item.state
        foreach ($name in @('Preview', 'Writes', 'Result', 'Verification')) { $row[$name] = '' }
        $table.Rows.Add($row)
    }
    $script:RollbackModel = $model
    $script:RollbackTable = $table
    Update-IbrGuiRollbackSelection
    $table.add_ColumnChanged({ param($changedTable, $change) [void]$changedTable; if ($change.Column.ColumnName -eq 'Selected' -and -not $script:RollbackUpdating) { Update-IbrGuiRollbackSelection } })
    $script:Ui.RollbackGrid.ItemsSource = $table.DefaultView
    if ($null -ne $RollbackResult) { Set-IbrGuiRollbackResult -Result $RollbackResult }
}

function Get-IbrGuiRollbackDependencyText {
    param([Parameter(Mandatory = $true)]$Item)
    $parts = @()
    if ([int]$Item.coveredBySeq -gt 0) { $parts += ('undone by deleting #{0}' -f $Item.coveredBySeq) }
    if (@($Item.covers).Count -gt 0) { $parts += ('its deletion undoes {0}' -f ((@($Item.covers) | ForEach-Object { '#' + $_ }) -join ', ')) }
    if (@($Item.requiresSeq).Count -gt 0) { $parts += ('needs {0} first' -f ((@($Item.requiresSeq) | ForEach-Object { '#' + $_ }) -join ', ')) }
    return ($parts -join '; ')
}

function Update-IbrGuiRollbackSelection {
    <#
    .SYNOPSIS
        After a tick: locks the changes undone by a ticked CREATE, checks the selection
        (Test-IbrRollbackSelection), shows the problems and notes, and drops the dry run: the
        rollback needs a new dry run of the selection as it is now.
    #>
    $table = $script:RollbackTable
    if ($null -eq $table) { return }
    $script:RollbackUpdating = $true
    try {
        $ticked = @($table.Rows | Where-Object { [bool]$_['Selected'] } | ForEach-Object { [int]$_['Seq'] })
        foreach ($row in $table.Rows) {
            $item = @($script:RollbackModel | Where-Object { [int]$_.seq -eq [int]$row['Seq'] })[0]
            $locked = [int]$row['CoveredBy'] -gt 0 -and [int]$row['CoveredBy'] -in $ticked
            $row['Selectable'] = [bool]$item.selectable -and -not $locked
            if ($locked -and [bool]$row['Selected']) { $row['Selected'] = $false }
            $row['Preview'] = ''
            $row['Writes'] = ''
        }
    }
    finally { $script:RollbackUpdating = $false }
    Clear-IbrGuiRollbackPreview
    $check = Test-IbrRollbackSelection -Model $script:RollbackModel -Seq ([int[]]@($table.Rows | Where-Object { [bool]$_['Selected'] } | ForEach-Object { [int]$_['Seq'] }))
    $covered = @($table.Rows | Where-Object { -not [bool]$_['Selectable'] -and [int]$_['CoveredBy'] -gt 0 -and [string]$_['State'] -eq '' } | ForEach-Object { '#' + $_['Seq'] })
    $script:State.RollbackCheck = $check
    $lines = @(@($check.Problems) + @($check.Notes) + @($(if ($covered.Count) { 'Undone by a ticked deletion (no write): {0}.' -f ($covered -join ', ') })))
    $script:Ui.RollbackSelectionText.Text = $(if ($check.Valid) { (@(('{0} operation(s) selected. Run the dry run before the rollback.' -f @($check.Seq).Count)) + $lines) -join ' ' } else { $lines -join ' ' })
    Update-IbrGuiCommandState
}

function Clear-IbrGuiRollbackPreview {
    # The confirmations go with the dry run they were given for.
    $script:State.RollbackPreview = $null
    $script:Ui.RollbackConfirmPanel.Visibility = 'Collapsed'
    $script:Ui.RollbackConfirmTenantBox.Text = ''
    $script:Ui.RollbackProductionCheck.IsChecked = $false
    $script:Ui.RollbackTermsCheck.IsChecked = $false
}

function Invoke-IbrGuiRollbackPreview {
    <#
    .SYNOPSIS
        Dry run of the rollback of the ticked operations (GET only): what each operation would
        change and the Graph writes the rollback would send. The rollback runs only after it.
    #>
    param([scriptblock]$Then)
    $run = $script:Ui.RunsGrid.SelectedItem
    if ($null -eq $run -or $null -eq $script:RollbackTable) { [void](Show-IbrGuiMessage -Text 'Select a restore run.' -Icon Warning); return }
    if ($null -eq $script:State.Connection) { [void](Show-IbrGuiMessage -Text 'Connect to the tenant of the run first.' -Icon Warning); return }
    if ([string]$run.TargetTenantId -ne [string]$script:State.Connection.TenantId) { [void](Show-IbrGuiMessage -Text ("This run wrote to tenant {0}; you are connected to {1}." -f $run.TargetTenantId, $script:State.Connection.TenantId) -Icon Warning); return }
    [void]$script:Ui.RollbackGrid.CommitEdit()
    Update-IbrGuiRollbackSelection
    $check = $script:State.RollbackCheck
    if (-not $check.Valid) { [void](Show-IbrGuiMessage -Text ("The selection cannot be rolled back:`n`n{0}" -f ($check.Problems -join "`n")) -Icon Warning); return }
    $seqs = [int[]]@($check.Seq)
    Start-IbrGuiRollbackPreviewJob -Title 'Rollback dry run' -Context @{ Then = $Then; Folder = [string]$run.Folder; Seq = $seqs; TenantId = [string]$script:State.Connection.TenantId; Profile = [string]$script:State.Profile.Name } -OnSuccess {
        param($Result, $Context)
        Set-IbrGuiRollbackPreview -Context $Context -Preview $Result
        if ($Context.Then) { & $Context.Then }
    }
}

function Start-IbrGuiRollbackPreviewJob {
    # Reads the tenant for a rollback of Context.Seq; no write is allowed while it runs.
    param([Parameter(Mandatory = $true)][string]$Title, [Parameter(Mandatory = $true)][hashtable]$Context, [Parameter(Mandatory = $true)][scriptblock]$OnSuccess)
    [void](Start-IbrGuiJob -Title $Title -Context $Context -Arguments @([string]$Context.Folder, [int[]]@($Context.Seq)) -Script {
            param($Folder, $Seqs)
            Set-IbrGraphWritePolicy -AllowedPattern @('^$') -Confirm:$false
            try { $preview = @(Get-IbrRollbackPreview -RunFolder $Folder -Catalog $IbrGuiWorker.Catalog -Seq $Seqs) }
            finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
            return [pscustomobject]@{ Items = $preview; Writes = @(Get-IbrRollbackWritePattern -Preview $preview); Fingerprint = (Get-IbrRollbackFingerprint -Preview $preview) }
        } -OnSuccess $OnSuccess -OnFailure {
            param($Message, $Context)
            [void]$Context
            Clear-IbrGuiRollbackPreview
            Update-IbrGuiCommandState
            [void](Show-IbrGuiMessage -Text $Message -Icon Error)
        })
}

function Set-IbrGuiRollbackPreview {
    param([Parameter(Mandatory = $true)][hashtable]$Context, [Parameter(Mandatory = $true)]$Preview)
    $items = @($Preview.Items)
    $script:RollbackUpdating = $true
    try {
        foreach ($row in $script:RollbackTable.Rows) {
            $item = @($items | Where-Object { [int]$_.seq -eq [int]$row['Seq'] })[0]
            if ($null -eq $item) { continue }
            $row['RealName'] = [string]$item.targetName
            $row['Preview'] = (@([string]$item.status) + @($item.changes) + @($(if ($item.message) { [string]$item.message })) | Where-Object { $_ }) -join ': '
            $row['Writes'] = (@($item.writes) -join ' ; ')
        }
    }
    finally { $script:RollbackUpdating = $false }
    $errors = @($items | Where-Object { [string]$_.status -eq 'Error' })
    $writes = @($items | ForEach-Object { @($_.writes) })
    $script:State.RollbackPreview = $(if ($errors.Count -eq 0) { @{ Folder = $Context.Folder; Seq = @($Context.Seq); TenantId = $Context.TenantId; Profile = $Context.Profile; Items = $items; Patterns = @($Preview.Writes); Writes = $writes; Fingerprint = [string]$Preview.Fingerprint } } else { $null })
    $script:Ui.RollbackConfirmPanel.Visibility = $(if ($errors.Count -eq 0) { 'Visible' } else { 'Collapsed' })
    $script:Ui.RollbackSelectionText.Text = $(if ($errors.Count) { 'The dry run refused or failed for {0} operation(s): the rollback is not available. Untick them or check them by hand. {1}' -f $errors.Count, $errors[0].message } else { 'Dry run: {0} operation(s) to undo, {1} Graph write(s), {2} not needed. Nothing was written.' -f @($items | Where-Object status -eq 'WillWrite').Count, $writes.Count, @($items | Where-Object status -eq 'NotNeeded').Count })
    Write-IbrLog $script:Ui.RollbackSelectionText.Text
    Update-IbrGuiCommandState
}

function Test-IbrGuiRollbackPreviewCurrent {
    <#
    .SYNOPSIS
        True when the dry run shown is the dry run of the run and selection as they are now, for
        the tenant and the profile connected now.
    #>
    $preview = $script:State.RollbackPreview
    $run = $script:Ui.RunsGrid.SelectedItem
    if ($null -eq $preview -or $null -eq $run -or $null -eq $script:State.RollbackCheck -or -not $script:State.RollbackCheck.Valid -or $null -eq $script:State.Connection) { return $false }
    if ([string]$preview.TenantId -ne [string]$script:State.Connection.TenantId -or [string]$preview.Profile -ne [string]$script:State.Profile.Name) { return $false }
    return ([string]$preview.Folder -eq [string]$run.Folder -and ((@($preview.Seq) -join ',') -eq (@($script:State.RollbackCheck.Seq) -join ',')))
}

function Confirm-IbrGuiRollbackTarget {
    # Same confirmations as a restore and a resume: typed tenant id, Production box.
    $connection = $script:State.Connection
    if (([string]$script:Ui.RollbackConfirmTenantBox.Text).Trim() -ne [string]$connection.TenantId) {
        [void](Show-IbrGuiMessage -Text ("To confirm, type the id of the target tenant in 'Confirm target tenant id':`n{0}" -f $connection.TenantId) -Icon Warning)
        return $false
    }
    if ($script:State.Profile.Environment -eq 'Production' -and -not [bool]$script:Ui.RollbackProductionCheck.IsChecked) {
        [void](Show-IbrGuiMessage -Text 'The target is a Production tenant: tick the production confirmation first.' -Icon Warning)
        return $false
    }
    return (Test-IbrGuiTermsCheck -Name RollbackTermsCheck -Operation rollback)
}

function Test-IbrGuiRollbackReady {
    # A run selected, a profile and a sign-in that can write, the tenant of the run, a current dry run, the confirmations.
    $run = $script:Ui.RunsGrid.SelectedItem
    if ($null -eq $run) { [void](Show-IbrGuiMessage -Text 'Select a restore run.' -Icon Warning); return $false }
    if (-not (Test-IbrGuiWriteReady)) { return $false }
    if ([string]$run.TargetTenantId -ne [string]$script:State.Connection.TenantId) { [void](Show-IbrGuiMessage -Text ("This run wrote to tenant {0}; you are connected to {1}." -f $run.TargetTenantId, $script:State.Connection.TenantId) -Icon Warning); return $false }
    if (-not (Test-IbrGuiRollbackPreviewCurrent)) { [void](Show-IbrGuiMessage -Text 'Run the dry run of this selection first: the rollback sends only the writes it lists.' -Icon Warning); return $false }
    if (-not (Confirm-IbrGuiRollbackTarget)) { Write-IbrLog 'Rollback not confirmed: nothing was written.'; return $false }
    return $true
}

function Invoke-IbrGuiRollback {
    <#
    .SYNOPSIS
        Rolls back the ticked operations after their dry run and the typed confirmations. The dry
        run is made again and shown first: when it is not the one that was confirmed, the
        rollback stops there and the new one has to be confirmed.
    #>
    param([scriptblock]$Then)
    if (-not (Test-IbrGuiRollbackReady)) { return }
    $shown = $script:State.RollbackPreview
    Start-IbrGuiRollbackPreviewJob -Title 'Rollback check' -Context @{ Then = $Then; Folder = $shown.Folder; Seq = $shown.Seq; TenantId = $shown.TenantId; Profile = $shown.Profile; Fingerprint = $shown.Fingerprint } -OnSuccess {
        param($Result, $Context)
        Set-IbrGuiRollbackPreview -Context $Context -Preview $Result
        if ([string]$Result.Fingerprint -ne [string]$Context.Fingerprint) {
            $script:Ui.RollbackConfirmTenantBox.Text = ''
            $script:Ui.RollbackProductionCheck.IsChecked = $false
            $script:Ui.RollbackTermsCheck.IsChecked = $false
            Write-IbrLog 'Rollback stopped: the run or the tenant changed since the dry run. Nothing was written.' -Level WARN
            [void](Show-IbrGuiMessage -Text 'The run or the tenant changed since the dry run: the rollback is stopped and nothing was written. The new dry run is shown: check it, then confirm again.' -Icon Warning)
            return
        }
        Invoke-IbrGuiRollbackWrite -Then $Context.Then
    }
}

function Invoke-IbrGuiRollbackWrite {
    <#
    .SYNOPSIS
        Last question, with the real names, then the rollback: the dry run is made once more just
        before the first write and must be the one shown; the Graph write policy allows only its
        writes, then is removed.
    #>
    param([scriptblock]$Then)
    if (-not (Test-IbrGuiRollbackReady)) { return }
    $run = $script:Ui.RunsGrid.SelectedItem
    $preview = $script:State.RollbackPreview
    $lines = @($preview.Items | Where-Object status -eq 'WillWrite' | ForEach-Object { "{0} {1} '{2}': {3}" -f $(switch ($_.operation) { 'CREATE' { 'Delete' } 'UPDATE' { 'Put back' } default { 'Put back the assignments of' } }), $_.typeKey, $_.targetName, (@($_.writes) -join ' ; ') })
    $deletes = @($preview.Items | Where-Object { $_.status -eq 'WillWrite' -and $_.operation -eq 'CREATE' }).Count
    $text = "Roll back {0} operation(s) of run {1} on tenant {2} ({3})?`n`nGraph writes from the dry run: {4} (objects deleted: {5})`nNot needed (undone by a deletion): {6}`n`n{7}" -f @($preview.Seq).Count, $run.RunId, $run.TargetTenantId, $script:State.Profile.Environment, @($preview.Writes).Count, $deletes, @($preview.Items | Where-Object status -eq 'NotNeeded').Count, ((@($lines | Select-Object -First 20) -join "`n") + $(if ($lines.Count -gt 20) { "`n... ({0} more in the list)" -f ($lines.Count - 20) } else { '' }))
    $text += [string]$script:State['RunSealNote']
    if ((Show-IbrGuiMessage -Text $text -Icon Warning -Buttons YesNo) -ne 'Yes') { Write-IbrLog 'Rollback not confirmed: nothing was written.'; return }
    [void](Start-IbrGuiJob -Title 'Rollback' -Context @{ Then = $Then } -Arguments @([string]$run.Folder, [int[]]@($preview.Seq), [string]$preview.Fingerprint, [bool]$script:State['RunSealNote']) -Script {
            param($Folder, $Seqs, $Fingerprint, $UnsealedAccepted)
            if ($UnsealedAccepted) { Approve-IbrUnsealedRun -RunFolder $Folder }
            Set-IbrGraphWritePolicy -AllowedPattern @('^$') -Confirm:$false
            try {
                $current = @(Get-IbrRollbackPreview -RunFolder $Folder -Catalog $IbrGuiWorker.Catalog -Seq $Seqs)
                if ((Get-IbrRollbackFingerprint -Preview $current) -ne $Fingerprint) { throw 'The run or the tenant changed since the dry run: the rollback is stopped and nothing was written. Run the dry run again.' }
                $Patterns = @(Get-IbrRollbackWritePattern -Preview $current)
                if ($Patterns.Count -eq 0) { $Patterns = @('^$') }
                Set-IbrGraphWritePolicy -AllowedPattern $Patterns -Confirm:$false
                Write-IbrLog ('Write policy: only the writes of the rollback dry run are allowed ({0}).' -f ($Patterns -join ' ; '))
                $result = Invoke-IbrRestoreRollback -RunFolder $Folder -Catalog $IbrGuiWorker.Catalog -Seq $Seqs -Confirm:$false
                $policy = Get-IbrGraphWritePolicyState
                return [pscustomobject]@{ Rollback = $result; Refused = @(if ($null -ne $policy) { $policy.Refused }) }
            }
            finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
        } -OnSuccess {
            param($Result, $Context)
            $rollback = $Result.Rollback
            foreach ($item in @($rollback.Items | Where-Object { $_.status -eq 'Failed' -or $_.verification -eq 'Failed' })) { Write-IbrGuiError ("Rollback of {0} {1} failed: {2} {3}" -f $item.typeKey, $item.displayName, $item.message, (@($item.verificationDetails) -join ' ; ')) }
            foreach ($refused in @($Result.Refused)) { Write-IbrGuiError ("Unexpected write refused: {0}" -f $refused) }
            Write-IbrLog ("Rollback status: {0}" -f $rollback.Status)
            $script:State.LastRollback = $rollback
            $selectedRun = [string]$script:Ui.RunsGrid.SelectedItem.Folder
            Update-IbrGuiRunList
            $script:Ui.RunsGrid.SelectedItem = @($script:State.Runs | Where-Object { $_.Folder -eq $selectedRun })[0]
            Show-IbrGuiRunDetail -RollbackResult $rollback
            if ($Context.Then) { & $Context.Then }
        } -OnFailure {
            param($Message, $Context)
            [void]$Context
            Clear-IbrGuiRollbackPreview
            Update-IbrGuiCommandState
            [void](Show-IbrGuiMessage -Text $Message -Icon Error)
        })
}

function Set-IbrGuiRollbackResult {
    <#
    .SYNOPSIS
        Shows the outcome of each operation of the last rollback: RolledBack, NotNeeded,
        NotSelected, AlreadyRolledBack, Failed..., and the verification after it.
    #>
    param([Parameter(Mandatory = $true)]$Result)
    $script:RollbackUpdating = $true
    try {
        foreach ($row in $script:RollbackTable.Rows) {
            $item = @($Result.Items | Where-Object { [int]$_.seq -eq [int]$row['Seq'] })[0]
            if ($null -eq $item) { continue }
            $row['Result'] = (@([string]$item.status) + @($(if ($item.message) { [string]$item.message })) | Where-Object { $_ }) -join ': '
            $row['Verification'] = (@([string]$item.verification) + @($item.verificationDetails) | Where-Object { $_ }) -join ': '
        }
    }
    finally { $script:RollbackUpdating = $false }
    $script:Ui.RollbackSelectionText.Text = 'Last rollback: {0}. Rolled back {1}, verified {2}, not needed {3}, not selected {4}, failed {5}.' -f $Result.Status, @($Result.Items | Where-Object status -eq 'RolledBack').Count, @($Result.Items | Where-Object verification -eq 'Verified').Count, @($Result.Items | Where-Object status -eq 'NotNeeded').Count, @($Result.Items | Where-Object status -eq 'NotSelected').Count, @($Result.Items | Where-Object { $_.status -eq 'Failed' -or $_.verification -eq 'Failed' }).Count
}

function Clear-IbrGuiResumePreview {
    $script:State.ResumePreview = $null
    $script:Ui.ResumePanel.Visibility = 'Collapsed'
    $script:Ui.ResumePreviewBox.Text = ''
    $script:Ui.ResumeConfirmTenantBox.Text = ''
    $script:Ui.ResumeProductionCheck.IsChecked = $false
    $script:Ui.ResumeTermsCheck.IsChecked = $false
}

function Test-IbrGuiResumePreviewCurrent {
    <#
    .SYNOPSIS
        True when the resume preview shown is the one of the selected run, for the tenant and the
        profile connected now.
    #>
    $preview = $script:State.ResumePreview
    $run = $script:Ui.RunsGrid.SelectedItem
    if ($null -eq $preview -or $null -eq $run -or $null -eq $script:State.Connection) { return $false }
    return ([string]$preview.Folder -eq [string]$run.Folder -and [string]$preview.TenantId -eq [string]$script:State.Connection.TenantId -and [string]$preview.Profile -eq [string]$script:State.Profile.Name)
}

function Test-IbrGuiResumeReady {
    # Same first checks as a restore: a run selected, a profile and a sign-in that can write, the tenant of the run.
    $run = $script:Ui.RunsGrid.SelectedItem
    if ($null -eq $run) { [void](Show-IbrGuiMessage -Text 'Select a restore run.' -Icon Warning); return $false }
    if (-not (Test-IbrGuiWriteReady)) { return $false }
    if ([string]$run.TargetTenantId -ne [string]$script:State.Connection.TenantId) { [void](Show-IbrGuiMessage -Text ("This run wrote to tenant {0}; you are connected to {1}." -f $run.TargetTenantId, $script:State.Connection.TenantId) -Icon Warning); return $false }
    return $true
}

function Invoke-IbrGuiResumePreview {
    <#
    .SYNOPSIS
        Dry run of the resume of the selected run (GET only): the checks of the saved plan, what
        is left to write and the Graph writes of the resume. The resume runs only after it.
    #>
    param([scriptblock]$Then)
    Clear-IbrGuiResumePreview
    if (-not (Test-IbrGuiResumeReady)) { return }
    $run = $script:Ui.RunsGrid.SelectedItem
    $backupPath = [string](Read-IbrJsonFile -Path (Join-Path ([string]$run.Folder) 'plan.json')).backupPath
    $protection = Read-IbrGuiArchiveProtection -Path $backupPath
    $connection = $script:State.Connection
    [void](Start-IbrGuiJob -Title 'Resume preview' -Context @{ Then = $Then; Folder = [string]$run.Folder; TenantId = [string]$connection.TenantId; Profile = [string]$script:State.Profile.Name } -Arguments @([string]$run.Folder, (Get-IbrGuiRoot -Name RunRoot), [string]$connection.TenantId, [string]$script:State.Profile.Environment, $protection, (Get-IbrGuiPackageStore)) -Script {
            param($Folder, $RunRoot, $TenantId, $Environment, $Protection, $PackageStore)
            $IbrGuiWorker.Resume = $null
            # The preview only reads: no write is allowed while it runs.
            Set-IbrGraphWritePolicy -AllowedPattern @('^$') -Confirm:$false
            try {
                [void](Assert-IbrRunSeal -RunFolder $Folder)
                $plan = Read-IbrJsonFile -Path (Join-Path $Folder 'plan.json')
                if ([string]$plan.targetTenantId -ne $TenantId) { throw 'The saved plan is for another target tenant. Nothing was written.' }
                $source = Open-IbrBackupSource -Path ([string]$plan.backupPath) -Catalog $IbrGuiWorker.Catalog -Protection $Protection
                # A resume of a plan with packages needs them again.
                if (@($plan.items | Where-Object { $_.PSObject.Properties['package'] }).Count -gt 0) {
                    if ($PackageStore.Problem) { throw ('The packages of the plan cannot be read. ' + $PackageStore.Problem) }
                    Write-IbrLog ('Package library={0}; apps with a saved package: {1}' -f $PackageStore.Path, (Enable-IbrPackageRestore -Source $source -StoreRoot $PackageStore.Path -Protection $Protection))
                }
                $mappingPath = Join-Path $Folder 'mapping.json'
                $mapping = if (Test-Path -LiteralPath $mappingPath -PathType Leaf) { Import-IbrMappingFile -Path $mappingPath -SourceTenantId ([string]$source.Manifest.tenantId) -TargetTenantId $TenantId } else { $null }
                $kinds = @($source.Items | Where-Object { $null -ne $_.Envelope } | ForEach-Object { @($_.Envelope.ibr.references) } | ForEach-Object kind)
                $types = @($IbrGuiWorker.Catalog.types | Where-Object { $_.key -in @($source.Items.TypeKey) -or $_.referenceKind -in $kinds })
                $map = New-IbrReferenceMap -Source $source -Catalog $IbrGuiWorker.Catalog -Inventory (Get-IbrTargetInventory -Catalog $IbrGuiWorker.Catalog -Types $types) -TargetTenantId $TenantId -MappingFile $mapping -RunRoot $RunRoot
                $preview = Get-IbrResumePreview -Plan $plan -Source $source -Catalog $IbrGuiWorker.Catalog -Map $map -RunFolder $Folder -TargetEnvironment $Environment
            }
            finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
            $IbrGuiWorker.Resume = @{ Folder = $Folder; TenantId = $TenantId; Environment = $Environment; Source = $source; Mapping = $mapping; Types = $types; Fingerprint = $preview.Fingerprint }
            return $preview
        } -OnSuccess {
            param($Result, $Context)
            Set-IbrGuiResumePreview -Preview $Result -Context $Context
            if ($Context.Then) { & $Context.Then }
        })
}

function Set-IbrGuiResumePreview {
    param([Parameter(Mandatory = $true)]$Preview, [Parameter(Mandatory = $true)][hashtable]$Context)
    $items = @($Preview.Items)
    $writes = @($items | ForEach-Object { @($_.writes) } | Where-Object { $_ })
    $failed = @($Preview.Failed)
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add(('Resume preview: {0} object(s) to write, {1} Graph write(s), {2} not resumed, {3} error(s). Operations already done are not repeated. Nothing was written.' -f @($items | Where-Object status -eq 'WillWrite').Count, $writes.Count, @($items | Where-Object { $_.status -in @('Unresolved', 'Skipped') }).Count, $failed.Count))
    foreach ($item in $items) {
        $lines.Add(('{0} {1} {2}: {3}{4}' -f $item.action, $item.typeKey, $item.displayName, $item.status, $(if ($item.message) { ' - ' + $item.message } else { '' })))
        foreach ($change in @($item.objectChanges)) { $lines.Add('    property: ' + $change) }
        foreach ($label in @($item.assignmentsAdded)) { $lines.Add('    assignment added: ' + $label) }
        foreach ($label in @($item.assignmentsChanged)) { $lines.Add('    assignment changed: ' + $label) }
        foreach ($label in @($item.assignmentsRemoved)) { $lines.Add('    assignment removed: ' + $label) }
        foreach ($label in @($item.assignmentsKept)) { $lines.Add('    assignment kept: ' + $label) }
        foreach ($limitation in @($item.limitations)) { $lines.Add('    limitation: ' + $limitation) }
        foreach ($write in @($item.writes)) { $lines.Add('    Graph write: ' + $write) }
    }
    if ($failed.Count -gt 0) { $lines.Add('The preview failed for some objects: the resume is not available.') }
    $script:Ui.ResumePreviewBox.Text = $lines -join "`n"
    $script:Ui.ResumePanel.Visibility = 'Visible'
    $script:State.ResumePreview = $(if ($failed.Count -eq 0) { @{ Folder = $Context.Folder; TenantId = $Context.TenantId; Profile = $Context.Profile; Writes = $writes; Items = $items } } else { $null })
    foreach ($line in $lines) { Write-IbrLog $line }
    Update-IbrGuiCommandState
}

function Confirm-IbrGuiResume {
    # Same confirmations as Confirm-IbrGuiRestore: typed tenant id, Production box, then the list of the writes.
    $run = $script:Ui.RunsGrid.SelectedItem
    $connection = $script:State.Connection
    if (([string]$script:Ui.ResumeConfirmTenantBox.Text).Trim() -ne [string]$connection.TenantId) {
        [void](Show-IbrGuiMessage -Text ("To confirm, type the id of the target tenant in 'Confirm target tenant id':`n{0}" -f $connection.TenantId) -Icon Warning)
        return $false
    }
    if ($script:State.Profile.Environment -eq 'Production' -and -not [bool]$script:Ui.ResumeProductionCheck.IsChecked) {
        [void](Show-IbrGuiMessage -Text 'The target is a Production tenant: tick the production confirmation first.' -Icon Warning)
        return $false
    }
    if (-not (Test-IbrGuiTermsCheck -Name ResumeTermsCheck -Operation resume)) { return $false }
    $writes = @($script:State.ResumePreview.Writes)
    $shown = (@($writes | Select-Object -First 20) -join "`n") + $(if ($writes.Count -gt 20) { "`n..." } else { '' })
    $text = "Resume run {0} on tenant {1} ({2})?`n`nGraph writes from the preview: {3}`n{4}`n`nOperations already done are not repeated." -f $run.RunId, $connection.TenantId, $script:State.Profile.Environment, $writes.Count, $shown
    $text += [string]$script:State['RunSealNote']
    return ((Show-IbrGuiMessage -Text $text -Icon Question -Buttons YesNo) -eq 'Yes')
}

function Invoke-IbrGuiResume {
    <#
    .SYNOPSIS
        Resumes the selected run after its preview: the target is read again, the resume stops
        when the changes are not the ones shown, and the Graph write policy allows only them.
    #>
    param([scriptblock]$Then)
    if (-not (Test-IbrGuiResumeReady)) { return }
    if (-not (Test-IbrGuiResumePreviewCurrent)) { [void](Show-IbrGuiMessage -Text 'Run the preview of this resume first: the resume sends only the writes it lists.' -Icon Warning); return }
    if (-not (Confirm-IbrGuiResume)) { Write-IbrLog 'Resume not confirmed: nothing was written.'; return }
    $run = $script:Ui.RunsGrid.SelectedItem
    [void](Start-IbrGuiJob -Title 'Resume restore' -Context @{ Then = $Then } -Arguments @([string]$run.Folder, (Get-IbrGuiRoot -Name RunRoot), [string]$script:State.Connection.TenantId, [string]$script:State.Profile.Environment, [bool]$script:State['RunSealNote']) -Script {
            param($Folder, $RunRoot, $TenantId, $Environment, $UnsealedAccepted)
            if ($UnsealedAccepted) { Approve-IbrUnsealedRun -RunFolder $Folder }
            $shown = $IbrGuiWorker.Resume
            $IbrGuiWorker.Resume = $null
            if ($null -eq $shown -or $shown.Folder -ne $Folder -or $shown.TenantId -ne $TenantId -or $shown.Environment -ne $Environment) { throw 'Run the preview of this resume first. Nothing was written.' }
            $refused = @()
            Set-IbrGraphWritePolicy -AllowedPattern @('^$') -Confirm:$false
            try {
                $source = $shown.Source
                $plan = Read-IbrJsonFile -Path (Join-Path $Folder 'plan.json')
                $map = New-IbrReferenceMap -Source $source -Catalog $IbrGuiWorker.Catalog -Inventory (Get-IbrTargetInventory -Catalog $IbrGuiWorker.Catalog -Types $shown.Types) -TargetTenantId $TenantId -MappingFile $shown.Mapping -RunRoot $RunRoot
                $preview = Get-IbrResumePreview -Plan $plan -Source $source -Catalog $IbrGuiWorker.Catalog -Map $map -RunFolder $Folder -TargetEnvironment $Environment
                if (@($preview.Failed).Count -gt 0) { throw ('The preview failed for {0} object(s): the resume is stopped and nothing was written.' -f @($preview.Failed).Count) }
                if ($preview.Fingerprint -ne $shown.Fingerprint) { throw 'The run or the target changed since the preview: the resume is stopped and nothing was written. Run the preview again.' }
                $patterns = @($preview.Writes.Allowed)
                if ($patterns.Count -eq 0) { $patterns = @('^$') }
                Set-IbrGraphWritePolicy -AllowedPattern $patterns -CreatePattern $preview.Writes.Create -Confirm:$false
                Write-IbrLog ('Write policy: only the writes of the resume preview are allowed ({0}), and writes under the objects this run creates.' -f ($patterns -join ' ; '))
                $run = Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $IbrGuiWorker.Catalog -Map $map -RunRoot $RunRoot -ResumeRunFolder $Folder -PackageProgress { param($Name, $Sent, $Total) $IbrGuiUpload.Name = $Name; $IbrGuiUpload.Sent = $Sent; $IbrGuiUpload.Total = $(if ($Sent -lt $Total) { $Total } else { 0 }) } -Confirm:$false
                $policy = Get-IbrGraphWritePolicyState
                $refused = @(if ($null -ne $policy) { $policy.Refused })
            }
            finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
            return [pscustomobject]@{ Run = $run; Refused = $refused }
        } -OnSuccess {
            param($Result, $Context)
            foreach ($entry in @($Result.Refused)) { Write-IbrGuiError ("Unexpected write refused, the resume was stopped: {0}" -f $entry) }
            Clear-IbrGuiResumePreview
            $script:Ui.MainTabs.SelectedIndex = 2
            Set-IbrGuiRunResult $Result.Run
            Update-IbrGuiRunList
            Update-IbrGuiCommandState
            if ($Context.Then) { & $Context.Then }
        } -OnFailure {
            param($Message, $Context)
            [void]$Message, $Context
            Clear-IbrGuiResumePreview
            Update-IbrGuiCommandState
        })
}

#endregion

#region Window

$script:Xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Smart Intune Backup &amp; Recovery" Width="1360" Height="900" MinWidth="880" MinHeight="540"
        WindowStartupLocation="CenterScreen" Background="#F5F8FB" Foreground="#1F2937" FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
    <Window.Resources>
        <!--IBR-THEME-->
    </Window.Resources>
    <DockPanel Background="{StaticResource Ibr.Page}">
        <Border DockPanel.Dock="Top" Style="{StaticResource Card}" Margin="12,12,12,8" Padding="14,8">
            <DockPanel>
                <Border DockPanel.Dock="Right" Background="{StaticResource Ibr.SurfaceAlt}" BorderBrush="{StaticResource Ibr.Border}" BorderThickness="1" CornerRadius="8" Padding="10,4" VerticalAlignment="Center">
                    <Image x:Name="HeaderLogo" Height="44" RenderOptions.BitmapScalingMode="HighQuality" ToolTip="Open WorkplaceCloudHub.com" Cursor="Hand"/>
                </Border>
                <StackPanel VerticalAlignment="Center" Margin="0,0,12,0">
                    <WrapPanel>
                        <Border Style="{StaticResource Pill}" Margin="0,0,10,0"><TextBlock Text="Backup and restore"/></Border>
                        <TextBlock x:Name="AppTitleText" Text="Smart Intune Backup &amp; Recovery" Style="{StaticResource AppTitle}" FontSize="20" Margin="0,0,10,0"/>
                        <TextBlock x:Name="VersionText" Foreground="{StaticResource Ibr.Muted}" VerticalAlignment="Center"/>
                    </WrapPanel>
                    <TextBlock x:Name="AppSubtitleText" Text="Back up, explore, restore and roll back the Intune configuration" Foreground="{StaticResource Ibr.Muted}" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
                </StackPanel>
            </DockPanel>
        </Border>
        <Border KeyboardNavigation.TabIndex="1" KeyboardNavigation.TabNavigation="Local" DockPanel.Dock="Top" Style="{StaticResource Card}" Margin="12,0,12,8" Padding="14,8">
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
                <Border x:Name="EnvironmentBadge" CornerRadius="11" Padding="12,3" Margin="0,0,10,0" VerticalAlignment="Center" Visibility="Collapsed" Background="#107C10">
                    <TextBlock x:Name="EnvironmentText" Text="Test" Foreground="#FFFFFF" FontWeight="SemiBold"/>
                </Border>
                <TextBlock x:Name="ConnectionStatusText" Grid.Column="1" Text="Not connected" FontSize="14" FontWeight="SemiBold" TextWrapping="Wrap" VerticalAlignment="Center" Margin="0,0,12,0"/>
                <StackPanel x:Name="ConnectionPanel" Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Center">
                    <TextBlock Text="Tenant" Style="{StaticResource FieldLabel}"/>
                    <ComboBox x:Name="TenantCombo" Width="170" Margin="0,0,12,0" AutomationProperties.Name="Tenant"/>
                    <CheckBox x:Name="InteractiveCheck" Content="Interactive sign-in" Visibility="Collapsed" ToolTip="Sign in with your account instead of the app registration of this tenant profile. The other rules of the profile stay the same: a backup-only tenant is never written."/>
                    <CheckBox x:Name="RequestWriteCheck" Content="Write permissions" ToolTip="Sign in with the ReadWrite permissions needed to restore and roll back (delegated profiles only)."/>
                    <Button x:Name="ConnectButton" Content="Connect" Style="{StaticResource PrimaryButton}"/>
                    <Button x:Name="DisconnectButton" Content="Disconnect" Margin="0"/>
                </StackPanel>
            </Grid>
        </Border>
        <Border x:Name="DemoBanner" DockPanel.Dock="Top" Background="{StaticResource Ibr.AccentSoft}" BorderBrush="{StaticResource Ibr.AccentSoftBorder}" BorderThickness="1" CornerRadius="8" Margin="12,0,12,8" Padding="14,6" Visibility="Collapsed">
            <TextBlock TextWrapping="Wrap" Foreground="{StaticResource Ibr.AccentText}" Text="Demonstration mode: two simulated tenants (Demo-Contoso and Demo-Fabrikam) built from fictional data. No request leaves this computer."/>
        </Border>
        <Border x:Name="SignInBanner" KeyboardNavigation.TabIndex="1" KeyboardNavigation.TabNavigation="Local" DockPanel.Dock="Top" Background="{StaticResource Ibr.WarningSoft}" BorderBrush="{StaticResource Ibr.WarningText}" BorderThickness="1" CornerRadius="8" Margin="12,0,12,8" Padding="14,8" Visibility="Collapsed">
            <TextBlock x:Name="SignInBannerText" TextWrapping="Wrap" Foreground="{StaticResource Ibr.WarningText}" FontWeight="SemiBold" Text="Sign-in window opened."/>
        </Border>
        <Border DockPanel.Dock="Bottom" Style="{StaticResource Card}" Margin="12,0,12,12" Padding="14,8">
            <DockPanel>
                <DockPanel DockPanel.Dock="Top">
                    <StackPanel Orientation="Horizontal" DockPanel.Dock="Right">
                        <Button x:Name="ToggleLogButton" Content="Show log"/>
                        <Button x:Name="ExportLogButton" Content="Export log..."/>
                        <Button x:Name="OpenLogFolderButton" Content="Log folder"/>
                        <Button x:Name="ClearLogButton" Content="Clear log" Margin="0"/>
                    </StackPanel>
                    <ProgressBar x:Name="OperationProgress" AutomationProperties.Name="Progress of the operation" DockPanel.Dock="Right" Width="140" Margin="10,0,14,0" VerticalAlignment="Center" Visibility="Hidden"/>
                    <TextBlock x:Name="StatusText" Text="Ready" VerticalAlignment="Center" TextTrimming="CharacterEllipsis" Foreground="{StaticResource Ibr.Muted}"/>
                </DockPanel>
                <TextBox x:Name="LogTextBox" Height="130" Margin="0,8,0,0" Visibility="Collapsed" IsReadOnly="True" FontFamily="Consolas" FontSize="12" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" TextWrapping="NoWrap" VerticalContentAlignment="Top" AutomationProperties.Name="Log"/>
            </DockPanel>
        </Border>
        <!-- The order is set on a container: on the TabControl itself, Shift+Tab would skip the content of the tab. -->
        <Grid KeyboardNavigation.TabIndex="2" KeyboardNavigation.TabNavigation="Local" Margin="12,0,12,8">
        <TabControl x:Name="MainTabs" AutomationProperties.Name="Main tabs">
            <TabItem Header="Backup">
                <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False">
                <Grid MinHeight="380" Height="{Binding ViewportHeight, RelativeSource={RelativeSource AncestorType=ScrollViewer}}">
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="3*"/>
                        <ColumnDefinition Width="2*"/>
                    </Grid.ColumnDefinitions>
                    <Border Style="{StaticResource Card}" Margin="0,0,10,10">
                        <DockPanel>
                            <TextBlock DockPanel.Dock="Top" Text="Object types" Style="{StaticResource SectionTitle}"/>
                            <TextBlock DockPanel.Dock="Top" Style="{StaticResource Hint}" Text="Target is the support level the design aims for; Validated is what live tests proved. Types not validated on a real tenant are never written by a restore, except in validation mode on a Test tenant."/>
                            <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="0,0,0,8">
                                <Button x:Name="SelectAllTypesButton" Content="Select all"/>
                                <Button x:Name="SelectNoTypesButton" Content="Select none"/>
                                <ComboBox x:Name="DomainFilterCombo" AutomationProperties.Name="Domain to add" Width="160" Margin="8,0,8,0"/>
                                <Button x:Name="SelectDomainButton" Content="Add domain"/>
                            </StackPanel>
                            <DataGrid x:Name="TypesGrid" AutomationProperties.Name="Object types to back up">
                                <DataGrid.Columns>
                                    <DataGridCheckBoxColumn Header="" Binding="{Binding Selected, UpdateSourceTrigger=PropertyChanged}" Width="38" ElementStyle="{StaticResource GridCheckBox}" EditingElementStyle="{StaticResource GridCheckBoxEdit}"/>
                                    <DataGridTextColumn Header="#" Binding="{Binding MatrixId}" IsReadOnly="True" Width="36"/>
                                    <DataGridTextColumn Header="Domain" Binding="{Binding Domain}" IsReadOnly="True" Width="120"/>
                                    <DataGridTextColumn Header="Type" Binding="{Binding Name}" IsReadOnly="True" Width="*" MinWidth="160"/>
                                    <DataGridTextColumn Header="Target" Binding="{Binding Target}" IsReadOnly="True" Width="90"/>
                                    <DataGridTextColumn Header="Validated" Binding="{Binding Validated}" IsReadOnly="True" Width="88"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </DockPanel>
                    </Border>
                    <ScrollViewer Grid.Column="1" VerticalScrollBarVisibility="Auto" Focusable="False">
                    <StackPanel>
                        <Border Style="{StaticResource Card}">
                            <StackPanel>
                                <TextBlock Text="Backup" Style="{StaticResource SectionTitle}"/>
                                <TextBlock Style="{StaticResource Hint}" Text="Reads the selected types from the connected tenant (read only). Secret values hidden by Graph are not exported and are listed as missing secrets."/>
                                <WrapPanel Margin="0,0,0,6">
                                    <StackPanel Margin="0,0,16,4">
                                        <TextBlock Text="Encryption" Style="{StaticResource FieldLabel}" Margin="0,0,0,4"/>
                                        <StackPanel Orientation="Horizontal">
                                            <ComboBox x:Name="EncryptionCombo" Width="130" Margin="0,0,10,0" AutomationProperties.Name="Encryption"/>
                                            <CheckBox x:Name="IncludeSecretsCheck" Content="Include secrets" VerticalAlignment="Center"/>
                                        </StackPanel>
                                    </StackPanel>
                                    <StackPanel Margin="0,0,0,4">
                                        <TextBlock Text="Intune service release" Style="{StaticResource FieldLabel}" Margin="0,0,0,4"/>
                                        <TextBox x:Name="IntuneReleaseBox" Width="80" HorizontalAlignment="Left" MaxLength="4" AutomationProperties.Name="Intune service release" ToolTip="Optional. Intune admin center, Tenant administration, Tenant status (for example 2611). Empty = Unknown. No Graph API returns it."/>
                                    </StackPanel>
                                </WrapPanel>
                                <TextBlock x:Name="UnencryptedText" Visibility="Collapsed" TextWrapping="Wrap" Margin="0,0,0,8" Foreground="{StaticResource Ibr.WarningText}" Text="Without encryption, anyone who can open the backup folder can read the backup. The risks are shown, and you accept them, before the backup starts. Secrets and app packages need an encrypted backup."/>
                                <StackPanel x:Name="PasswordPanel" Margin="0,0,0,8">
                                    <TextBlock Style="{StaticResource Hint}" Margin="0,0,0,4" Text="Password (12 characters or more), typed twice. It is never stored: without it the backup cannot be opened."/>
                                    <Grid>
                                        <Grid.ColumnDefinitions>
                                            <ColumnDefinition/>
                                            <ColumnDefinition/>
                                        </Grid.ColumnDefinitions>
                                        <PasswordBox x:Name="BackupPasswordBox" AutomationProperties.Name="Backup password" Margin="0,0,8,0"/>
                                        <PasswordBox x:Name="BackupPasswordConfirmBox" AutomationProperties.Name="Confirm the backup password" Grid.Column="1"/>
                                    </Grid>
                                </StackPanel>
                                <DockPanel x:Name="CertificatePanel" Margin="0,0,0,6">
                                    <TextBlock Text="Certificate thumbprint" Style="{StaticResource FieldLabel}" DockPanel.Dock="Left" VerticalAlignment="Center"/>
                                    <TextBox x:Name="EncryptionThumbprintBox" AutomationProperties.Name="Certificate thumbprint"/>
                                </DockPanel>
                                <TextBlock Style="{StaticResource Hint}" Text="Include secrets stores the secret values Graph gives back (encrypted OMA-URI values), only in an encrypted backup. Wi-Fi keys, certificate passwords and other hidden values are never returned by Graph."/>
                                <CheckBox x:Name="IncludePackagesCheck" Content="Save the packages of the apps" Margin="0,0,0,6" ToolTip="Needs an encrypted backup. Intune never gives back the key of a package: the original files are needed. An .intunewin file is compared with the content published in Intune; an MSI, MSIX, macOS, iOS or Android file is recognized by its identity, its version and its exact size, a DMG only by its name and its exact size."/>
                                <StackPanel x:Name="PackagePanel" Visibility="Collapsed">
                                    <TextBlock Text="Folder with the original app files" Style="{StaticResource FieldLabel}" Margin="0,0,0,4"/>
                                    <DockPanel KeyboardNavigation.TabNavigation="Local" Margin="0,0,0,6">
                                        <Button x:Name="BrowsePackageSourceButton" TabIndex="2" Content="Browse..." DockPanel.Dock="Right" Margin="8,0,0,0"/>
                                        <TextBox x:Name="PackageSourceBox" AutomationProperties.Name="Folder with the original app files" TabIndex="1"/>
                                    </DockPanel>
                                    <TextBlock x:Name="PackageStoreText" Style="{StaticResource Hint}"/>
                                </StackPanel>
                                <TextBlock Text="Backup folder" Style="{StaticResource FieldLabel}" Margin="0,0,0,4"/>
                                <DockPanel KeyboardNavigation.TabNavigation="Local" Margin="0,0,0,10">
                                    <Button x:Name="BrowseBackupRootButton" TabIndex="2" Content="Browse..." DockPanel.Dock="Right" Margin="8,0,0,0"/>
                                    <TextBox x:Name="BackupRootBox" AutomationProperties.Name="Backup folder" TabIndex="1"/>
                                </DockPanel>
                                <StackPanel Orientation="Horizontal">
                                    <Button x:Name="StartBackupButton" Content="Start backup" Style="{StaticResource PrimaryButton}"/>
                                    <Button x:Name="OpenBackupFolderButton" Content="Open folder"/>
                                </StackPanel>
                            </StackPanel>
                        </Border>
                        <Border Style="{StaticResource Card}">
                            <StackPanel>
                                <TextBlock Text="Last backup" Style="{StaticResource SectionTitle}"/>
                                <TextBlock x:Name="BackupResultText" Text="No backup in this session." TextWrapping="Wrap"/>
                            </StackPanel>
                        </Border>
                    </StackPanel>
                    </ScrollViewer>
                </Grid>
                </ScrollViewer>
            </TabItem>
            <TabItem Header="Backups">
                <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False">
                <Grid MinHeight="540" Height="{Binding ViewportHeight, RelativeSource={RelativeSource AncestorType=ScrollViewer}}">
                    <Grid.RowDefinitions>
                        <RowDefinition Height="2*"/>
                        <RowDefinition Height="3*"/>
                    </Grid.RowDefinitions>
                    <Border Style="{StaticResource Card}">
                        <DockPanel>
                            <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                                <StackPanel Orientation="Horizontal" DockPanel.Dock="Right">
                                    <Button x:Name="RefreshBackupsButton" Content="Refresh"/>
                                    <Button x:Name="VerifyBackupButton" Content="Verify integrity"/>
                                    <Button x:Name="CompareBackupButton" Content="Compare" ToolTip="Two backups selected: compares them. One backup selected: compares it with the connected tenant (read only)."/>
                                    <Button x:Name="OpenCompareButton" Content="Open comparison" IsEnabled="False"/>
                                    <Button x:Name="LoadBackupButton" Content="Open" Style="{StaticResource PrimaryButton}" Margin="0"/>
                                </StackPanel>
                                <TextBlock Text="Backups" Style="{StaticResource SectionTitle}" VerticalAlignment="Center" Margin="0,0,12,0"/>
                                <TextBlock x:Name="BackupsCountText" Style="{StaticResource Hint}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" Margin="0,0,12,0"/>
                            </DockPanel>
                            <DataGrid x:Name="BackupsGrid" AutomationProperties.Name="Backups" IsReadOnly="True" SelectionMode="Extended">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="Backup" Binding="{Binding Name}" Width="140"/>
                                    <DataGridTextColumn Header="Tenant" Binding="{Binding TenantName}" Width="180"/>
                                    <DataGridTextColumn Header="Tenant id" Binding="{Binding TenantId}" Width="270"/>
                                    <DataGridTextColumn Header="Created (UTC)" Binding="{Binding CreatedUtc}" Width="150"/>
                                    <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="160"/>
                                    <DataGridTextColumn Header="Objects" Binding="{Binding Objects}" Width="75"/>
                                    <DataGridTextColumn Header="Types" Binding="{Binding Types}" Width="64"/>
                                    <DataGridTextColumn Header="Intune release" Binding="{Binding IntuneRelease}" Width="115"/>
                                    <DataGridCheckBoxColumn Header="Encrypted" Binding="{Binding Encrypted}" Width="90" ElementStyle="{StaticResource GridCheckBox}"/>
                                    <DataGridCheckBoxColumn Header="Secrets" Binding="{Binding Secrets}" Width="75" ElementStyle="{StaticResource GridCheckBox}"/>
                                    <DataGridTextColumn Header="Tool" Binding="{Binding ToolVersion}" Width="*" MinWidth="160"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </DockPanel>
                    </Border>
                    <Grid Grid.Row="1">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="3*"/>
                            <ColumnDefinition Width="2*"/>
                        </Grid.ColumnDefinitions>
                        <Border Style="{StaticResource Card}" Margin="0,0,10,10">
                            <DockPanel>
                                <TextBlock DockPanel.Dock="Top" x:Name="SourceSummaryText" Text="Open a backup to explore its objects." Style="{StaticResource Hint}"/>
                                <Grid DockPanel.Dock="Top" Margin="0,0,0,8">
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="Auto"/>
                                        <ColumnDefinition Width="*" MaxWidth="280"/>
                                        <ColumnDefinition Width="*" MaxWidth="280"/>
                                        <ColumnDefinition Width="Auto"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBlock Text="Search" Style="{StaticResource FieldLabel}"/>
                                    <TextBox Grid.Column="1" x:Name="ExplorerSearchBox" Margin="0,0,10,0" AutomationProperties.Name="Search objects"/>
                                    <ComboBox Grid.Column="2" x:Name="ExplorerTypeCombo" Margin="0,0,10,0" AutomationProperties.Name="Object type"/>
                                    <TextBlock Grid.Column="3" x:Name="ExplorerCountText" Style="{StaticResource FieldLabel}" Margin="0"/>
                                </Grid>
                                <DataGrid x:Name="ExplorerGrid" AutomationProperties.Name="Objects of the backup" IsReadOnly="True">
                                    <DataGrid.Columns>
                                        <DataGridTextColumn Header="Domain" Binding="{Binding Domain}" Width="100"/>
                                        <DataGridTextColumn Header="Type" Binding="{Binding Type}" Width="140"/>
                                        <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="*" MinWidth="140"/>
                                        <DataGridTextColumn Header="Assign." Binding="{Binding Assignments}" Width="68"/>
                                        <DataGridTextColumn Header="Refs" Binding="{Binding References}" Width="54"/>
                                        <DataGridTextColumn Header="Notes" Binding="{Binding Warnings}" Width="62"/>
                                        <DataGridTextColumn Header="Package" Binding="{Binding Package}" Width="86"/>
                                        <DataGridTextColumn Header="Problems" Binding="{Binding Problems}" Width="76"/>
                                    </DataGrid.Columns>
                                </DataGrid>
                            </DockPanel>
                        </Border>
                        <Border Grid.Column="1" Style="{StaticResource Card}">
                            <DockPanel>
                                <WrapPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                                    <TextBlock Text="Object" Style="{StaticResource SectionTitle}" Margin="0,4,16,4"/>
                                    <CheckBox x:Name="ShowContentCheck" Content="Show scripts and custom values" ToolTip="Scripts, OMA-URI values, app configuration values and command lines are hidden by default. Recognized secret values always stay hidden."/>
                                </WrapPanel>
                                <TextBlock x:Name="ContentWarningText" DockPanel.Dock="Top" Text="Check who can see your screen: scripts and custom values can contain passwords." Foreground="{StaticResource Ibr.WarningText}" TextWrapping="Wrap" Margin="0,0,0,8" Visibility="Collapsed"/>
                                <TextBox x:Name="ObjectDetailBox" AutomationProperties.Name="Details of the object" IsReadOnly="True" FontFamily="Consolas" FontSize="12" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" TextWrapping="NoWrap" VerticalContentAlignment="Top"/>
                            </DockPanel>
                        </Border>
                    </Grid>
                </Grid>
                </ScrollViewer>
            </TabItem>
            <TabItem Header="Restore">
                <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False">
                <DockPanel MinHeight="500" Height="{Binding ViewportHeight, RelativeSource={RelativeSource AncestorType=ScrollViewer}}">
                    <Border DockPanel.Dock="Top" Style="{StaticResource Card}">
                        <Grid>
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="Auto"/>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="Auto"/>
                                <ColumnDefinition Width="*"/>
                            </Grid.ColumnDefinitions>
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                            </Grid.RowDefinitions>
                            <TextBlock Text="Backup" Style="{StaticResource FieldLabel}"/>
                            <TextBlock Grid.Column="1" Grid.ColumnSpan="3" x:Name="RestoreSourceText" Text="No backup opened (Backups tab)." VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
                            <TextBlock Grid.Row="1" Text="Mode" Style="{StaticResource FieldLabel}" Margin="0,6,8,0"/>
                            <ComboBox Grid.Row="1" Grid.Column="1" x:Name="ModeCombo" AutomationProperties.Name="Restore mode" Margin="0,6,20,0"/>
                            <TextBlock Grid.Row="1" Grid.Column="2" Text="Assignments" Style="{StaticResource FieldLabel}" Margin="0,6,8,0"/>
                            <ComboBox Grid.Row="1" Grid.Column="3" x:Name="AssignmentModeCombo" AutomationProperties.Name="Assignments mode" Margin="0,6,0,0"/>
                            <TextBlock Grid.Row="2" Text="Copy suffix" Style="{StaticResource FieldLabel}" Margin="0,6,8,0"/>
                            <TextBox Grid.Row="2" Grid.Column="1" x:Name="CopySuffixBox" AutomationProperties.Name="Copy suffix" Margin="0,6,20,0"/>
                            <TextBlock Grid.Row="2" Grid.Column="2" Text="Mapping file" Style="{StaticResource FieldLabel}" Margin="0,6,8,0"/>
                            <DockPanel KeyboardNavigation.TabNavigation="Local" Grid.Row="2" Grid.Column="3" Margin="0,6,0,0">
                                <Button x:Name="BrowseMappingButton" TabIndex="3" Content="Browse..." DockPanel.Dock="Right" Margin="8,0,0,0"/>
                                <Button x:Name="ClearMappingButton" TabIndex="2" Content="Clear" DockPanel.Dock="Right" Margin="8,0,0,0" MinWidth="50"/>
                                <TextBox x:Name="MappingFileBox" AutomationProperties.Name="Mapping file" TabIndex="1"/>
                            </DockPanel>
                            <WrapPanel Grid.Row="3" Grid.ColumnSpan="4" Margin="0,8,0,0">
                                <CheckBox x:Name="OnlySelectedTypesCheck" Content="Only the types selected on the Backup tab"/>
                                <CheckBox x:Name="SkipUnresolvedCheck" Content="Skip assignments to unresolved groups"/>
                                <CheckBox x:Name="RestorePackagesCheck" Content="Create missing apps with their saved package" ToolTip="Uses the package library of this computer. An app that already exists is never changed: only its assignments are applied."/>
                                <CheckBox x:Name="ValidationModeCheck" Content="Validation mode: also write types not validated yet (Test tenants only)"/>
                                <StackPanel Orientation="Horizontal" Margin="0,4,0,0">
                                    <TextBlock Text="Target Intune service release" VerticalAlignment="Center" Margin="0,0,10,0"/>
                                    <TextBox x:Name="TargetIntuneReleaseBox" AutomationProperties.Name="Target Intune service release" Width="60" MaxLength="4" ToolTip="Optional. Tenant status page of the target tenant (for example 2611). Compared with the backup; a difference is a warning, never a block."/>
                                </StackPanel>
                            </WrapPanel>
                            <DockPanel Grid.Row="4" Grid.ColumnSpan="4" Margin="0,8,0,0">
                                <StackPanel Orientation="Horizontal" DockPanel.Dock="Left">
                                    <Button x:Name="BuildPlanButton" Content="Build plan" Style="{StaticResource PrimaryButton}"/>
                                    <Button x:Name="ExportMappingButton" Content="Save mapping file..."/>
                                </StackPanel>
                                <WrapPanel HorizontalAlignment="Right">
                                    <TextBlock Text="Confirm target tenant id" Style="{StaticResource FieldLabel}"/>
                                    <TextBox x:Name="ConfirmTenantBox" Width="290" Margin="0,2,10,2" AutomationProperties.Name="Confirm target tenant id"/>
                                    <StackPanel x:Name="ProductionConfirmPanel" Orientation="Horizontal" Visibility="Collapsed">
                                        <CheckBox x:Name="ProductionConfirmCheck" Content="I confirm a restore to this PRODUCTION tenant" Foreground="{StaticResource Ibr.Danger}" FontWeight="SemiBold"/>
                                    </StackPanel>
                                    <CheckBox x:Name="TermsCheck" Content="I accept the terms of use" VerticalAlignment="Center" Margin="0,2,6,2"/>
                                    <TextBlock VerticalAlignment="Center" Margin="0,2,14,2"><Hyperlink x:Name="TermsLink" Foreground="{StaticResource Ibr.AccentText}" AutomationProperties.Name="Read the terms of use">Read</Hyperlink></TextBlock>
                                    <Button x:Name="RunRestoreButton" Content="Run restore" Style="{StaticResource DangerButton}" Margin="0,2"/>
                                </WrapPanel>
                            </DockPanel>
                        </Grid>
                    </Border>
                    <Border Style="{StaticResource Card}">
                        <DockPanel>
                            <TextBlock DockPanel.Dock="Top" x:Name="PlanSummaryText" TextWrapping="Wrap" FontWeight="SemiBold" Margin="0,0,0,8"/>
                            <TabControl x:Name="RestoreTabs" AutomationProperties.Name="Plan, mapping and results">
                                <TabItem Header="Plan">
                                    <DataGrid x:Name="PlanGrid" AutomationProperties.Name="Restore plan" IsReadOnly="True">
                                        <DataGrid.Columns>
                                            <DataGridTextColumn Header="#" Binding="{Binding Order}" Width="40"/>
                                            <DataGridTextColumn Header="Action" Binding="{Binding Action}" Width="70"/>
                                            <DataGridTextColumn Header="Type" Binding="{Binding Type}" Width="180"/>
                                            <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="230"/>
                                            <DataGridTextColumn Header="Match" Binding="{Binding Match}" Width="110"/>
                                            <DataGridTextColumn Header="Assign" Binding="{Binding Assign}" Width="66"/>
                                            <DataGridTextColumn Header="Reasons and limitations" Binding="{Binding Notes}" Width="*" MinWidth="160"/>
                                        </DataGrid.Columns>
                                    </DataGrid>
                                </TabItem>
                                <TabItem Header="Mapping">
                                    <DataGrid x:Name="MappingGrid" AutomationProperties.Name="Mapping" IsReadOnly="True">
                                        <DataGrid.Columns>
                                            <DataGridTextColumn Header="Kind" Binding="{Binding kind}" Width="130"/>
                                            <DataGridTextColumn Header="Source" Binding="{Binding sourceName}" Width="220"/>
                                            <DataGridTextColumn Header="Status" Binding="{Binding status}" Width="100"/>
                                            <DataGridTextColumn Header="Target" Binding="{Binding targetName}" Width="220"/>
                                            <DataGridTextColumn Header="Method" Binding="{Binding method}" Width="130"/>
                                            <DataGridTextColumn Header="Reason" Binding="{Binding reason}" Width="*" MinWidth="160"/>
                                        </DataGrid.Columns>
                                    </DataGrid>
                                </TabItem>
                                <TabItem Header="Result">
                                    <DockPanel>
                                        <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="0,6,0,6">
                                            <Button x:Name="OpenReportButton" Content="Open report"/>
                                            <Button x:Name="OpenRunFolderButton" Content="Open run folder"/>
                                        </StackPanel>
                                        <DataGrid x:Name="RestoreResultGrid" AutomationProperties.Name="Restore results" IsReadOnly="True">
                                            <DataGrid.Columns>
                                                <DataGridTextColumn Header="Type" Binding="{Binding Type}" Width="180"/>
                                                <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="230"/>
                                                <DataGridTextColumn Header="Action" Binding="{Binding Action}" Width="70"/>
                                                <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="85"/>
                                                <DataGridTextColumn Header="Validation" Binding="{Binding Validation}" Width="92"/>
                                                <DataGridTextColumn Header="Operations" Binding="{Binding Operations}" Width="150"/>
                                                <DataGridTextColumn Header="Notes" Binding="{Binding Notes}" Width="*" MinWidth="160"/>
                                            </DataGrid.Columns>
                                        </DataGrid>
                                    </DockPanel>
                                </TabItem>
                            </TabControl>
                        </DockPanel>
                    </Border>
                </DockPanel>
                </ScrollViewer>
            </TabItem>
            <TabItem Header="Runs">
                <ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False">
                <Grid MinHeight="540" Height="{Binding ViewportHeight, RelativeSource={RelativeSource AncestorType=ScrollViewer}}">
                    <Grid.RowDefinitions>
                        <RowDefinition>
                            <RowDefinition.Style>
                                <Style TargetType="RowDefinition">
                                    <Setter Property="Height" Value="2*"/>
                                    <Style.Triggers>
                                        <DataTrigger Binding="{Binding Visibility, ElementName=ResumePanel}" Value="Visible">
                                            <Setter Property="Height" Value="5*"/>
                                        </DataTrigger>
                                    </Style.Triggers>
                                </Style>
                            </RowDefinition.Style>
                        </RowDefinition>
                        <RowDefinition Height="3*"/>
                    </Grid.RowDefinitions>
                    <Border Style="{StaticResource Card}">
                        <DockPanel>
                            <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                                <StackPanel Orientation="Horizontal" DockPanel.Dock="Right">
                                    <Button x:Name="RefreshRunsButton" Content="Refresh"/>
                                    <Button x:Name="ExportRegisterButton" Content="Export register..." ToolTip="Writes what the restores of this computer created in the connected tenant to a file with a password, for another computer. Writes nothing to the tenant."/>
                                    <Button x:Name="ImportRegisterButton" Content="Import register..." ToolTip="Reads the register of another computer for the connected tenant, so that the restores made here do not create the same objects again. Writes nothing to the tenant."/>
                                    <Button x:Name="OpenRunReportButton" Content="Open report"/>
                                    <Button x:Name="PreviewResumeButton" Content="Preview resume" ToolTip="Reads only: shows what a resume of this run would still write."/>
                                    <Button x:Name="ResumeRunButton" Content="Resume" Margin="0"/>
                                </StackPanel>
                                <TextBlock Text="Restore runs" Style="{StaticResource SectionTitle}" VerticalAlignment="Center" Margin="0,0,12,0"/>
                                <TextBlock x:Name="RunsCountText" Style="{StaticResource Hint}" VerticalAlignment="Center" Margin="0"/>
                            </DockPanel>
                            <StackPanel x:Name="ResumePanel" DockPanel.Dock="Bottom" Margin="0,8,0,0" Visibility="Collapsed">
                                <TextBox x:Name="ResumePreviewBox" AutomationProperties.Name="Preview of the resume" IsReadOnly="True" Height="105" VerticalContentAlignment="Top" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" FontFamily="Consolas" FontSize="12"/>
                                <WrapPanel Margin="0,6,0,0">
                                    <TextBlock Text="Confirm target tenant id" VerticalAlignment="Center" Margin="0,0,8,0"/>
                                    <TextBox x:Name="ResumeConfirmTenantBox" AutomationProperties.Name="Confirm target tenant id for the resume" Width="290" Margin="0,0,10,0"/>
                                    <CheckBox x:Name="ResumeProductionCheck" Content="I confirm the resume on a Production tenant" VerticalAlignment="Center" Margin="0,2,14,2" Visibility="Collapsed"/>
                                    <CheckBox x:Name="ResumeTermsCheck" Content="I accept the terms of use" VerticalAlignment="Center" Margin="0,2,6,2"/>
                                    <TextBlock VerticalAlignment="Center" Margin="0,2,14,2"><Hyperlink x:Name="ResumeTermsLink" Foreground="{StaticResource Ibr.AccentText}" AutomationProperties.Name="Read the terms of use">Read</Hyperlink></TextBlock>
                                </WrapPanel>
                            </StackPanel>
                            <DataGrid x:Name="RunsGrid" AutomationProperties.Name="Restore runs" IsReadOnly="True">
                                <DataGrid.Columns>
                                    <DataGridTextColumn Header="Run" Binding="{Binding RunId}" Width="190"/>
                                    <DataGridTextColumn Header="Target tenant" Binding="{Binding TargetTenantId}" Width="270"/>
                                    <DataGridTextColumn Header="Mode" Binding="{Binding Mode}" Width="130"/>
                                    <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="170"/>
                                    <DataGridTextColumn Header="Succeeded" Binding="{Binding Succeeded}" Width="95"/>
                                    <DataGridTextColumn Header="Failed" Binding="{Binding Failed}" Width="66"/>
                                    <DataGridTextColumn Header="Verified" Binding="{Binding Verified}" Width="78"/>
                                    <DataGridTextColumn Header="Partial" Binding="{Binding Partial}" Width="68"/>
                                    <DataGridTextColumn Header="Backup" Binding="{Binding BackupPath}" Width="*" MinWidth="160"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </DockPanel>
                    </Border>
                    <Border Grid.Row="1" Style="{StaticResource Card}">
                        <DockPanel>
                            <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8">
                                <Button x:Name="RollbackButton" Content="Roll back selected" Style="{StaticResource DangerButton}" DockPanel.Dock="Right" Margin="0"/>
                                <Button x:Name="PreviewRollbackButton" Content="Dry run of the rollback" DockPanel.Dock="Right" Margin="0,0,8,0"/>
                                <TextBlock Text="Rollback" Style="{StaticResource SectionTitle}" VerticalAlignment="Center" Margin="0,0,12,0"/>
                                <TextBlock Style="{StaticResource Hint}" VerticalAlignment="Center" Margin="0" Text="Newest operation first. Created objects are deleted (with the changes made to them by the run); updated objects and assignments are put back from their snapshots. Relationships are listed for a manual check. A dry run of the selection comes before the rollback."/>
                            </DockPanel>
                            <TextBlock x:Name="RunSealText" AutomationProperties.LiveSetting="Polite" DockPanel.Dock="Top" TextWrapping="Wrap" Margin="0,0,0,6"/>
                            <TextBlock x:Name="RollbackSelectionText" DockPanel.Dock="Top" Style="{StaticResource Hint}" TextWrapping="Wrap" Margin="0,0,0,8"/>
                            <WrapPanel x:Name="RollbackConfirmPanel" DockPanel.Dock="Bottom" Margin="0,8,0,0" Visibility="Collapsed">
                                <TextBlock Text="Confirm target tenant id" VerticalAlignment="Center" Margin="0,0,8,0"/>
                                <TextBox x:Name="RollbackConfirmTenantBox" AutomationProperties.Name="Confirm target tenant id for the rollback" Width="290" Margin="0,0,10,0"/>
                                <CheckBox x:Name="RollbackProductionCheck" Content="I confirm the rollback on a Production tenant" VerticalAlignment="Center" Margin="0,2,14,2" Visibility="Collapsed"/>
                                <CheckBox x:Name="RollbackTermsCheck" Content="I accept the terms of use" VerticalAlignment="Center" Margin="0,2,6,2"/>
                                <TextBlock VerticalAlignment="Center" Margin="0,2,14,2"><Hyperlink x:Name="RollbackTermsLink" Foreground="{StaticResource Ibr.AccentText}" AutomationProperties.Name="Read the terms of use">Read</Hyperlink></TextBlock>
                            </WrapPanel>
                            <DataGrid x:Name="RollbackGrid" AutomationProperties.Name="Operations to roll back">
                                <DataGrid.Columns>
                                    <DataGridCheckBoxColumn Header="" Binding="{Binding Selected, UpdateSourceTrigger=PropertyChanged}" Width="38" ElementStyle="{StaticResource GridCheckBox}" EditingElementStyle="{StaticResource GridCheckBoxEdit}">
                                        <DataGridCheckBoxColumn.CellStyle>
                                            <Style TargetType="DataGridCell" BasedOn="{StaticResource {x:Type DataGridCell}}">
                                                <Setter Property="IsEnabled" Value="{Binding Selectable}"/>
                                            </Style>
                                        </DataGridCheckBoxColumn.CellStyle>
                                    </DataGridCheckBoxColumn>
                                    <DataGridTextColumn Header="#" Binding="{Binding Seq}" IsReadOnly="True" Width="45"/>
                                    <DataGridTextColumn Header="Operation" Binding="{Binding Operation}" IsReadOnly="True" Width="100"/>
                                    <DataGridTextColumn Header="Type" Binding="{Binding Type}" IsReadOnly="True" Width="180"/>
                                    <DataGridTextColumn Header="Name" Binding="{Binding Name}" IsReadOnly="True" Width="230"/>
                                    <DataGridTextColumn Header="Name in the tenant" Binding="{Binding RealName}" IsReadOnly="True" Width="200"/>
                                    <DataGridTextColumn Header="Rollback" Binding="{Binding Rollback}" IsReadOnly="True" Width="200"/>
                                    <DataGridTextColumn Header="Dependencies" Binding="{Binding Depends}" IsReadOnly="True" Width="190"/>
                                    <DataGridTextColumn Header="State" Binding="{Binding State}" IsReadOnly="True" Width="150"/>
                                    <DataGridTextColumn Header="Dry run" Binding="{Binding Preview}" IsReadOnly="True" Width="220"/>
                                    <DataGridTextColumn Header="Graph writes" Binding="{Binding Writes}" IsReadOnly="True" Width="220"/>
                                    <DataGridTextColumn Header="Result" Binding="{Binding Result}" IsReadOnly="True" Width="200"/>
                                    <DataGridTextColumn Header="Verification" Binding="{Binding Verification}" IsReadOnly="True" Width="*" MinWidth="160"/>
                                </DataGrid.Columns>
                            </DataGrid>
                        </DockPanel>
                    </Border>
                </Grid>
                </ScrollViewer>
            </TabItem>
        </TabControl>
        </Grid>
    </DockPanel>
</Window>
'@

function Initialize-IbrGuiWindow {
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    $window = New-IbrGuiThemedWindow -Xaml $script:Xaml
    # Never larger than the screen (small screens, 125 % and 150 % scaling).
    $window.Width = [math]::Max($window.MinWidth, [math]::Min($window.Width, [Windows.SystemParameters]::WorkArea.Width))
    $window.Height = [math]::Max($window.MinHeight, [math]::Min($window.Height, [Windows.SystemParameters]::WorkArea.Height))
    if ($SmokeTest -and $CaptureWidth -gt 0) { $window.Width = $CaptureWidth }
    if ($SmokeTest -and $CaptureHeight -gt 0) { $window.Height = $CaptureHeight }
    $script:Ui.Window = $window
    foreach ($match in [regex]::Matches($script:Xaml, 'x:Name="(?<Name>[A-Za-z][A-Za-z0-9_]*)"')) {
        $script:Ui[$match.Groups['Name'].Value] = $window.FindName($match.Groups['Name'].Value)
    }
    $window.Title = '{0} {1}{2}' -f $script:Tool.ToolName, $script:Tool.ToolVersion, $(if ($Demo) { ' - Demonstration' } else { '' })
    $icon = Join-Path $script:AppRoot 'UI\WorkplaceCloudHub.ico'
    if (Test-Path -LiteralPath $icon) { $window.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri]$icon) }
    $logo = Join-Path $script:AppRoot 'UI\WorkplaceCloudHub-lockup-WPF.png'
    $script:Ui.VersionText.Text = 'Version ' + (Get-IbrToolInfo).ToolVersion
    if (Test-Path -LiteralPath $logo) { $script:Ui.HeaderLogo.Source = [Windows.Media.Imaging.BitmapFrame]::Create([Uri]$logo) }

    $u = $script:Ui
    foreach ($control in @($u.Values)) { if ($control -is [Windows.Controls.DataGrid]) { Initialize-IbrGuiGrid -Grid $control } }
    if ($Demo) { $u.DemoBanner.Visibility = 'Visible' }
    # Configuration default first; the selected tenant profile then applies its own default.
    $u.EncryptionCombo.ItemsSource = @('None', 'Password', 'Certificate')
    $encryption = [string](Get-IbrObjectPropertyOrDefault $script:State.Config.Backup 'Encryption' 'None')
    $u.EncryptionCombo.SelectedItem = $(if ($encryption -in @('None', 'Password', 'Certificate')) { $encryption } else { 'None' })
    $names = @($script:State.Config.Tenants.PSObject.Properties.Name)
    $u.TenantCombo.ItemsSource = $names
    $initial = if ($Tenant -and $Tenant -in $names) { $Tenant } elseif ($names.Count -gt 0) { $names[0] } else { '' }
    if ($initial) { $u.TenantCombo.SelectedItem = $initial }
    Update-IbrGuiTenantSelection
    $u.ModeCombo.ItemsSource = @('MissingOnly', 'MissingAndUpdate', 'Copy', 'AssignmentsOnly')
    $u.ModeCombo.SelectedItem = $(if ([string]$script:State.Config.Restore.Mode) { [string]$script:State.Config.Restore.Mode } else { 'MissingOnly' })
    $u.AssignmentModeCombo.ItemsSource = @('Merge', 'Replace')
    $u.AssignmentModeCombo.SelectedItem = $(if ([string]$script:State.Config.Restore.AssignmentMode) { [string]$script:State.Config.Restore.AssignmentMode } else { 'Merge' })
    $u.CopySuffixBox.Text = [string]$script:State.Config.Restore.CopySuffix
    $u.BackupRootBox.Text = Get-IbrGuiRoot -Name BackupRoot
    $u.EncryptionThumbprintBox.Text = [string](Get-IbrObjectPropertyOrDefault $script:State.Config.Backup 'EncryptionCertificateThumbprint' '')
    $u.IncludeSecretsCheck.IsChecked = [bool](Get-IbrObjectPropertyOrDefault $script:State.Config.Backup 'IncludeSecrets' $false)
    # The demonstration shows its own fictional file.
    $u.IncludePackagesCheck.IsChecked = [bool](Get-IbrObjectPropertyOrDefault $script:State.Config.Backup 'IncludePackages' $false)
    $u.PackageSourceBox.Text = $(if ($Demo) { Join-Path $script:State.DemoRoot 'Package files' } else { Resolve-IbrPath -Path ([string](Get-IbrObjectPropertyOrDefault $script:State.Config.Backup 'PackageSource' '')) -BaseDirectory $script:AppRoot })
    # A wrong path is reported when a package is needed, never when the window opens.
    $u.PackageStoreText.Text = $(try { 'Encrypted with the key of the backup and kept in the package library: ' + (Get-IbrGuiRoot -Name PackageStore) } catch { $_.Exception.Message })
    Update-IbrGuiEncryptionState
    Initialize-IbrGuiTypeTable
    Set-IbrGuiPlan $null
    Register-IbrGuiEventHandler
    Update-IbrGuiConnectionStatus
    Update-IbrGuiBackupList
    Update-IbrGuiRunList
    return $window
}

function Register-IbrGuiEventHandler {
    $u = $script:Ui
    $u.HeaderLogo.Add_MouseLeftButtonUp({ if (-not $SmokeTest) { Start-Process 'https://workplacecloudhub.com' } })
    $u.ConnectButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Connect' -ScriptBlock { Invoke-IbrGuiConnect } })
    $u.DisconnectButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Disconnect' -ScriptBlock { Invoke-IbrGuiDisconnect } })
    $u.SelectAllTypesButton.Add_Click({ Set-IbrGuiTypeSelection -Selected $true })
    $u.SelectNoTypesButton.Add_Click({ Set-IbrGuiTypeSelection -Selected $false })
    $u.SelectDomainButton.Add_Click({
            $domain = [string]$script:Ui.DomainFilterCombo.SelectedItem
            if ($domain -and $domain -ne 'All domains') { Set-IbrGuiTypeSelection -Selected $true -Domain $domain } else { Set-IbrGuiTypeSelection -Selected $true }
        })
    $u.BrowseBackupRootButton.Add_Click({
            $path = Select-IbrGuiFolder -Title 'Backup folder' -Initial $script:Ui.BackupRootBox.Text
            if ($path) { $script:Ui.BackupRootBox.Text = $path; Invoke-IbrGuiGuarded -Context 'Backups' -ScriptBlock { Update-IbrGuiBackupList } }
        })
    $u.IncludePackagesCheck.Add_Click({ Update-IbrGuiEncryptionState })
    $u.BrowsePackageSourceButton.Add_Click({
            $path = Select-IbrGuiFolder -Title 'Folder with the original app files' -Initial $script:Ui.PackageSourceBox.Text
            if ($path) { $script:Ui.PackageSourceBox.Text = $path }
        })
    $u.StartBackupButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Backup' -ScriptBlock { Invoke-IbrGuiBackup } })
    $u.OpenBackupFolderButton.Add_Click({ Open-IbrGuiPath $(if ($script:State.ContainsKey('LastBackupPath')) { $script:State.LastBackupPath } else { $script:Ui.BackupRootBox.Text }) })
    $u.RefreshBackupsButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Backups' -ScriptBlock { Update-IbrGuiBackupList } })
    $u.VerifyBackupButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Verify' -ScriptBlock { Invoke-IbrGuiVerifyBackup } })
    $u.CompareBackupButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Compare' -ScriptBlock { Invoke-IbrGuiCompare } })
    $u.OpenCompareButton.Add_Click({ if ($script:State.LastCompare) { Open-IbrGuiPath $script:State.LastCompare } })
    $u.EncryptionCombo.Add_SelectionChanged({ Update-IbrGuiEncryptionState })
    $u.TenantCombo.Add_SelectionChanged({ $script:Ui.InteractiveCheck.IsChecked = $false; Update-IbrGuiTenantSelection })
    foreach ($name in 'Checked', 'Unchecked') { $u.InteractiveCheck."Add_$name"({ Update-IbrGuiTenantSelection -SignInOnly }) }
    $u.LoadBackupButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Open backup' -ScriptBlock { Invoke-IbrGuiLoadBackup } })
    $u.BackupsGrid.Add_MouseDoubleClick({ Invoke-IbrGuiGuarded -Context 'Open backup' -ScriptBlock { Invoke-IbrGuiLoadBackup } })
    # The filter runs once the typing pauses, not at each key.
    $script:State.SearchTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:State.SearchTimer.Interval = [TimeSpan]::FromMilliseconds(250)
    $script:State.SearchTimer.Add_Tick({ Invoke-IbrGuiGuarded -Context 'Search' -ScriptBlock { Update-IbrGuiExplorerFilter } })
    $u.ExplorerSearchBox.Add_TextChanged({ $script:State.SearchTimer.Stop(); $script:State.SearchTimer.Start() })
    $u.ExplorerTypeCombo.Add_SelectionChanged({ Invoke-IbrGuiGuarded -Context 'Filter' -ScriptBlock { Update-IbrGuiExplorerFilter } })
    # Each object starts with its content hidden.
    $u.ExplorerGrid.Add_SelectionChanged({ Invoke-IbrGuiGuarded -Context 'Object' -ScriptBlock { $script:Ui.ShowContentCheck.IsChecked = $false; Show-IbrGuiExplorerDetail } })
    $u.ShowContentCheck.Add_Click({ Invoke-IbrGuiGuarded -Context 'Object' -ScriptBlock { Show-IbrGuiExplorerDetail } })
    foreach ($name in 'TermsLink', 'ResumeTermsLink', 'RollbackTermsLink') { $u[$name].Add_Click({ Invoke-IbrGuiGuarded -Context 'Terms of use' -ScriptBlock { Show-IbrGuiTermsOfUse } }) }
    foreach ($name in 'ConfirmTenantBox', 'ResumeConfirmTenantBox', 'RollbackConfirmTenantBox') { $u[$name].Add_TextChanged({ Update-IbrGuiConfirmState }) }
    $u.ToggleLogButton.Add_Click({ Set-IbrGuiLogVisible ($script:Ui.LogTextBox.Visibility -ne 'Visible') })
    $u.BrowseMappingButton.Add_Click({
            $path = Select-IbrGuiFile -Title 'Mapping file' -Filter 'Mapping file (*.json)|*.json'
            if ($path) { $script:Ui.MappingFileBox.Text = $path }
        })
    $u.ClearMappingButton.Add_Click({ $script:Ui.MappingFileBox.Text = '' })
    $u.BuildPlanButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Plan' -ScriptBlock { Invoke-IbrGuiBuildPlan } })
    $u.ExportMappingButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Mapping file' -ScriptBlock { Export-IbrGuiMapping } })
    $u.RunRestoreButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Restore' -ScriptBlock { Invoke-IbrGuiRestore } })
    $u.OpenReportButton.Add_Click({ if ($script:State.LastRun) { Open-IbrGuiPath (Join-Path $script:State.LastRun.RunFolder 'report.html') } })
    $u.OpenRunFolderButton.Add_Click({ if ($script:State.LastRun) { Open-IbrGuiPath $script:State.LastRun.RunFolder } })
    $u.RefreshRunsButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Runs' -ScriptBlock { Update-IbrGuiRunList } })
    $u.RunsGrid.Add_SelectionChanged({ Invoke-IbrGuiGuarded -Context 'Run' -ScriptBlock { Show-IbrGuiRunDetail } })
    $u.OpenRunReportButton.Add_Click({ $run = $script:Ui.RunsGrid.SelectedItem; if ($run) { Open-IbrGuiPath (Join-Path $run.Folder 'report.html') } })
    $u.ExportRegisterButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Export register' -ScriptBlock { Invoke-IbrGuiRegisterExport } })
    $u.ImportRegisterButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Import register' -ScriptBlock { Invoke-IbrGuiRegisterImport } })
    $u.PreviewResumeButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Resume preview' -ScriptBlock { Invoke-IbrGuiResumePreview } })
    $u.ResumeRunButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Resume' -ScriptBlock { Invoke-IbrGuiResume } })
    $u.PreviewRollbackButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Rollback dry run' -ScriptBlock { Invoke-IbrGuiRollbackPreview } })
    $u.RollbackButton.Add_Click({ Invoke-IbrGuiGuarded -Context 'Rollback' -ScriptBlock { Invoke-IbrGuiRollback } })
    $u.ExportLogButton.Add_Click({
            $path = Select-IbrGuiFile -Title 'Export log' -Filter 'Text file (*.txt)|*.txt' -Save -FileName ('SmartM365-IntuneBackupRecovery-Log-{0}.txt' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            if ($path) { [IO.File]::WriteAllText($path, $script:Ui.LogTextBox.Text, [Text.UTF8Encoding]::new($false)); Write-IbrLog "Log exported: $path" }
        })
    $u.OpenLogFolderButton.Add_Click({ $folder = Split-Path (Get-IbrLogPath) -Parent; Open-IbrGuiPath $folder })
    $u.ClearLogButton.Add_Click({ $script:Ui.LogTextBox.Clear() })
    $u.Window.Add_SizeChanged({ Update-IbrGuiConnectionLayout })
    $u.Window.Add_Closing({
            param($eventSource, $closeArgs)
            [void]$eventSource
            if ($script:State.Job -and -not $SmokeTest) {
                $answer = Show-IbrGuiMessage -Text ("'{0}' is still running. Close anyway? A restore stopped in the middle can be resumed from the Runs tab." -f $script:State.Job.Title) -Icon Warning -Buttons YesNo
                if ($answer -ne 'Yes') { $closeArgs.Cancel = $true }
            }
            if (-not $closeArgs.Cancel) { Set-IbrGuiSignInOwner }
        })
}

function Register-IbrGuiDispatcherExceptionHandler {
    param([Parameter(Mandatory = $true)][Windows.Threading.Dispatcher]$Dispatcher)
    $Dispatcher.Add_UnhandledException({
            param($eventSource, $closeArgs)
            [void]$eventSource
            $closeArgs.Handled = $true
            try {
                $exception = $closeArgs.Exception
                while (($exception -is [Management.Automation.MethodInvocationException] -or $exception -is [Reflection.TargetInvocationException]) -and $exception.InnerException) { $exception = $exception.InnerException }
                Write-IbrGuiError ("Unexpected UI error, the window stays open: {0}: {1}" -f $exception.GetType().Name, $exception.Message)
                Write-IbrLog ("UI error detail: {0}" -f $closeArgs.Exception.ToString()) -Level ERROR -FileOnly
            }
            catch { Write-Verbose 'The UI error could not be logged.' }
        })
}

#endregion

#region Smoke test

function Initialize-IbrGuiSmokeTest {
    <#
    .SYNOPSIS
        Scripted scenario run by the timer during -SmokeTest. With -Demo: back up Contoso,
        restore it to Fabrikam in validation mode, then roll the restore back. Each step starts
        when no operation is running and checks the result of the previous one.
    #>
    $steps = [Collections.Generic.List[object]]::new()
    if ($Demo) {
        $steps.Add(@{ Name = 'Connect to Demo-Contoso'; Run = { $script:Ui.TenantCombo.SelectedItem = 'Demo-Contoso'; Invoke-IbrGuiConnect } })
        $steps.Add(@{ Name = 'Back up every type, encrypted with a password, with secrets'; Check = { $null -ne $script:State.Connection }; Run = {
                Set-IbrGuiTypeSelection -Selected $true
                $demoPassword = 'Demo-Smoke-Password-2026' # secret-scan:allow
                $script:Ui.EncryptionCombo.SelectedItem = 'Password'
                $script:Ui.BackupPasswordBox.Password = $demoPassword
                $script:Ui.BackupPasswordConfirmBox.Password = $demoPassword
                $script:Ui.IncludeSecretsCheck.IsChecked = $true
                $script:Ui.IncludePackagesCheck.IsChecked = $true
                Update-IbrGuiEncryptionState
                $script:State.SmokePassword = $script:Ui.BackupPasswordBox.SecurePassword.Copy()
                Invoke-IbrGuiBackup
            }; Capture = '01-backup-encrypted'
            })
        $steps.Add(@{ Name = 'Open the encrypted backup'; Check = { $script:State.Smoke.ProgressSeen -and $null -eq $script:State.BackupView -and $script:BackupProgress.Current.Index -eq $script:BackupProgress.Current.Steps.Count - 1 -and $script:State.ContainsKey('LastBackupPath') -and $script:State.LastBackupPath -like '*.ibrenc' -and @($script:State.Backups).Count -ge 1 }; Run = { $script:Ui.MainTabs.SelectedIndex = 1; Invoke-IbrGuiLoadBackup -Path $script:State.LastBackupPath } })
        $steps.Add(@{ Name = 'Explore the backup'; Check = { @($script:State.SourceRows).Count -gt 20 }; Run = { $script:Ui.ExplorerSearchBox.Text = 'Contoso'; Update-IbrGuiExplorerFilter; $script:Ui.ExplorerGrid.SelectedIndex = 0; Show-IbrGuiExplorerDetail; if (-not $script:Ui.ObjectDetailBox.Text -or $script:Ui.ObjectDetailBox.Text -like '*not readable*') { throw 'Object detail is empty.' }; if ($script:Ui.ObjectDetailBox.Text -like '*FakeOmaSecret*') { throw 'A secret value is shown.' }; if ($script:Ui.SourceSummaryText.Text -notlike '*known limitation*') { throw 'The known limitation of the imported ADMX is not shown.' } }; Capture = '02-backup-explorer' })
        $steps.Add(@{ Name = 'Verify the encrypted backup'; Run = { $script:Ui.BackupsGrid.SelectedItem = @($script:Ui.BackupsGrid.ItemsSource | Where-Object { $_.Path -eq $script:State.LastBackupPath })[0]; Invoke-IbrGuiVerifyBackup } })
        $steps.Add(@{ Name = 'Compare the backup with the tenant'; Check = { $script:State.LastVerify.Valid -and @($script:State.LastVerify.PackageLines | Where-Object Valid).Count -eq 1 }; Run = { $script:Ui.BackupsGrid.SelectedItem = @($script:Ui.BackupsGrid.ItemsSource | Where-Object { $_.Path -eq $script:State.LastBackupPath })[0]; Invoke-IbrGuiCompare }; Capture = '03-compare-with-tenant' })
        $steps.Add(@{ Name = 'Disconnect'; Check = { $null -ne $script:State.LastCompareSummary -and ([int]$script:State.LastCompareSummary.Changed + [int]$script:State.LastCompareSummary.OnlyInReference + [int]$script:State.LastCompareSummary.OnlyInDifference + [int]$script:State.LastCompareSummary.NotCompared) -eq 0 }; Run = { Invoke-IbrGuiDisconnect } })
        $steps.Add(@{ Name = 'Connect to Demo-Fabrikam'; Check = { $null -eq $script:State.Connection }; Run = { $script:Ui.TenantCombo.SelectedItem = 'Demo-Fabrikam'; $script:Ui.RequestWriteCheck.IsChecked = $true; Invoke-IbrGuiConnect -Write } })
        $steps.Add(@{ Name = 'Build a plan without the app packages'; Check = { $script:State.Connection.TenantId -eq '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80' }; Run = { $script:Ui.MainTabs.SelectedIndex = 2; $script:Ui.ValidationModeCheck.IsChecked = $true; Invoke-IbrGuiBuildPlan } })
        $steps.Add(@{ Name = 'Build the plan'; Check = { @($script:State.Plan.items | Where-Object { $_.typeKey -eq 'AppWithContent' -and $_.action -eq 'Create' }).Count -eq 0 }; Run = { $script:Ui.RestorePackagesCheck.IsChecked = $true; Invoke-IbrGuiBuildPlan }; Capture = '04-restore-plan' })
        $steps.Add(@{ Name = 'Run the restore'; Check = { $null -ne $script:State.Plan -and (Get-IbrGuiPlanPackageText -Plan $script:State.Plan) -like 'App packages to send 1 *' -and [int]$script:State.Plan.summary.Create -gt 0 }; Run = { $script:Ui.ConfirmTenantBox.Text = $script:State.Connection.TenantId; $script:Ui.TermsCheck.IsChecked = $true; Invoke-IbrGuiRestore }; Capture = '05-restore-result' })
        $steps.Add(@{ Name = 'Preview the resume of the finished run'; Check = { $null -ne $script:State.LastRun -and [int]$script:State.LastRun.Report.counts.Failed -eq 0 }; Run = { $script:Ui.MainTabs.SelectedIndex = 3; Update-IbrGuiRunList; $script:Ui.RunsGrid.SelectedIndex = 0; if ($script:Ui.ResumeRunButton.IsEnabled) { throw 'The resume is available before its preview.' }; Invoke-IbrGuiResumePreview } })
        $steps.Add(@{ Name = 'Resume the finished run (nothing left to write)'; Check = { (Test-IbrGuiResumePreviewCurrent) -and $script:Ui.ResumeRunButton.IsEnabled -and @($script:State.ResumePreview.Writes).Count -eq 0 }; Run = { $script:State.LastRun = $null; $script:Ui.ResumeConfirmTenantBox.Text = $script:State.Connection.TenantId; $script:Ui.ResumeTermsCheck.IsChecked = $true; Invoke-IbrGuiResume } })
        $steps.Add(@{ Name = 'Dry run of the rollback'; Check = { $null -ne $script:State.LastRun -and [int]$script:State.LastRun.Report.counts.Failed -eq 0 -and [int]$script:State.LastRun.Report.validation.Failed -eq 0 }; Run = { $script:Ui.MainTabs.SelectedIndex = 3; Update-IbrGuiRunList; $script:Ui.RunsGrid.SelectedIndex = 0; Show-IbrGuiRunDetail; if ($script:Ui.RollbackButton.IsEnabled) { throw 'The rollback is available before its dry run.' }; if (@($script:RollbackTable.Rows | Where-Object { [int]$_['CoveredBy'] -gt 0 -and ([bool]$_['Selected'] -or [bool]$_['Selectable']) }).Count -gt 0) { throw 'A change undone by a ticked deletion can still be ticked.' }; Invoke-IbrGuiRollbackPreview } })
        $steps.Add(@{ Name = 'Roll back the restore'; Check = { (Test-IbrGuiRollbackPreviewCurrent) -and $script:Ui.RollbackButton.IsEnabled -and @($script:State.RollbackPreview.Writes).Count -gt 0 }; Run = { $script:Ui.RollbackConfirmTenantBox.Text = $script:State.Connection.TenantId; $script:Ui.RollbackTermsCheck.IsChecked = $true; Invoke-IbrGuiRollback }; Capture = '06-runs-rollback' })
        $steps.Add(@{ Name = 'Check the rollback'; Check = { @($script:RollbackTable.Rows | Where-Object { [string]$_['State'] -eq '' }).Count -eq 0 -and [string]$script:State.LastRollback.Status -eq 'Completed' -and $script:Ui.RunSealText.Text -like 'Seal valid*' -and @($script:RollbackTable.Rows | Where-Object { [string]$_['Result'] -like 'RolledBack*' -and [string]$_['Verification'] -eq 'Verified' }).Count -gt 0 -and @($script:RollbackTable.Rows | Where-Object { [string]$_['Result'] -like 'RolledBack*' -and [string]$_['Verification'] -ne 'Verified' }).Count -eq 0 }; Run = { Write-IbrLog '[Smoke test] Every operation of the restore was rolled back.' } })
        $steps.Add(@{ Name = 'Export the restore register'; Run = { Invoke-IbrGuiRegisterExport -Path (Join-Path $script:State.DemoRoot 'register.ibrreg') } })
        $steps.Add(@{ Name = 'Import the restore register'; Check = { $null -ne $script:State['LastRegister'] -and [int]$script:State['LastRegister'].Objects -gt 0 }; Run = { $exported = [string]$script:State['LastRegister'].Path; $script:State['LastRegister'] = $null; Invoke-IbrGuiRegisterImport -Path $exported } })
        $steps.Add(@{ Name = 'Check the restore register'; Check = { $null -ne $script:State['LastRegister'] -and [int]$script:State['LastRegister'].Objects -gt 0 -and [string]$script:State['LastRegister'].Path -like '*\registers\*' }; Run = { Write-IbrLog '[Smoke test] The restore register was exported and imported.' } })
    }
    $script:State.Smoke = @{ Steps = $steps; Index = 0; Started = [datetime]::UtcNow; Done = $false; Failed = $false; Close = $null; PendingCapture = ''; ProgressSeen = $false }
}

function Save-IbrGuiCapture {
    <#
    .SYNOPSIS
        -CaptureFolder: renders the window (demonstration data only) to <Name>.png.
    #>
    param([Parameter(Mandatory = $true)][string]$Name, [Windows.Window]$Window)
    if (-not $Demo -or -not $CaptureFolder) { return }
    [void][IO.Directory]::CreateDirectory($CaptureFolder)
    if (-not $Window) { $Window = $script:Ui.Window }
    $window.UpdateLayout()
    $window.Dispatcher.Invoke([action] {}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
    $visual = $window.Content
    # The content is drawn at its margin: without it, the right and bottom edges would be cut.
    $width = $visual.ActualWidth + $visual.Margin.Left + $visual.Margin.Right
    $height = $visual.ActualHeight + $visual.Margin.Top + $visual.Margin.Bottom
    $bitmap = [Windows.Media.Imaging.RenderTargetBitmap]::new([int][math]::Ceiling($width * $CaptureScale / 100), [int][math]::Ceiling($height * $CaptureScale / 100), (0.96 * $CaptureScale), (0.96 * $CaptureScale), [Windows.Media.PixelFormats]::Pbgra32)
    $bitmap.Render($visual)
    $encoder = [Windows.Media.Imaging.PngBitmapEncoder]::new()
    $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $path = Join-Path $CaptureFolder ($Name + '.png')
    $stream = [IO.File]::Create($path)
    try { $encoder.Save($stream) } finally { $stream.Dispose() }
    Write-IbrLog ('[Smoke test] Capture saved: {0}.png' -f $Name)
}

function Save-IbrGuiCaptureReport {
    <#
    .SYNOPSIS
        -CaptureFolder: copies the demonstration comparison and restore reports before the
        temporary demonstration folder is removed.
    #>
    if (-not $Demo -or -not $CaptureFolder) { return }
    $reports = Join-Path $CaptureFolder 'Reports'
    [void][IO.Directory]::CreateDirectory($reports)
    if ($script:State.LastCompare) {
        $compareHtml = $script:State.LastCompare
        if (Test-Path -LiteralPath $compareHtml) { Copy-Item -LiteralPath $compareHtml -Destination (Join-Path $reports 'compare-with-tenant.html') -Force }
    }
    $runs = @(Get-ChildItem -LiteralPath (Get-IbrGuiRoot -Name 'RunRoot') -Recurse -Filter 'report.html' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc)
    $index = 0
    foreach ($report in $runs) { $index++; Copy-Item -LiteralPath $report.FullName -Destination (Join-Path $reports ('run-report-{0}.html' -f $index)) -Force }
}

function Invoke-IbrGuiSmokeTick {
    $smoke = $script:State.Smoke
    if ($null -eq $smoke -or $smoke.Done -or $script:State.Job) { return }
    if ($smoke.PendingCapture) {
        $captureName = $smoke.PendingCapture
        $smoke.PendingCapture = ''
        try { Save-IbrGuiCapture -Name $captureName } catch { Write-IbrGuiError ("[Smoke test] Capture {0} failed: {1}" -f $captureName, $_.Exception.Message) }
        return
    }
    if (([datetime]::UtcNow - $smoke.Started).TotalMinutes -gt 10) { Write-IbrGuiError '[Smoke test] Timeout.'; $smoke.Failed = $true; $smoke.Index = $smoke.Steps.Count }
    if ($smoke.Index -ge $smoke.Steps.Count) {
        $smoke.Done = $true
        try { Save-IbrGuiCaptureReport } catch { Write-IbrGuiError ("[Smoke test] Report copy failed: {0}" -f $_.Exception.Message) }
        Write-IbrLog ("[Smoke test] Finished. Errors logged: {0}" -f $script:State.ErrorCount)
        Update-IbrGuiLogPanel
        $closeTimer = [Windows.Threading.DispatcherTimer]::new()
        $closeTimer.Interval = [TimeSpan]::FromMilliseconds(1500)
        $closeTimer.Add_Tick({ param($timerSource) $timerSource.Stop(); $script:Ui.Window.Close() })
        $closeTimer.Start()
        $smoke.Close = $closeTimer
        return
    }
    $step = $smoke.Steps[$smoke.Index]
    $smoke.Index++
    try {
        if ($step.ContainsKey('Check') -and -not (& $step.Check)) { throw 'the previous step did not give the expected result.' }
        Write-IbrLog ('[Smoke test] ' + $step.Name)
        & $step.Run
        if ($step.ContainsKey('Capture')) { $smoke.PendingCapture = [string]$step.Capture }
    }
    catch {
        Write-IbrGuiError ("[Smoke test] {0} failed: {1}" -f $step.Name, $_.Exception.Message)
        $smoke.Failed = $true
        $smoke.Index = $smoke.Steps.Count
    }
}

#endregion

#region Startup

function Remove-IbrGuiDemoFolder {
    if ($Demo -and $script:State.DemoRoot -and (Test-Path -LiteralPath $script:State.DemoRoot)) {
        try { Remove-Item -LiteralPath $script:State.DemoRoot -Recurse -Force } catch { Write-Verbose 'Demo folder not removed.' }
    }
}

function Start-IbrGui {
    if (-not $ConfigPath) { $ConfigPath = Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.config.json' }
    $config = Import-IbrConfiguration -ConfigPath $ConfigPath -TemplatePath (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.config.json.template')
    if ($Demo) {
        . (Join-Path $script:AppRoot 'UI\SmartM365.IntuneBackupRecovery.Demo.ps1')
        $config.Tenants = Get-IbrDemoConfigTenant
        $script:State.DemoRoot = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IBR-Demo-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
        [void][IO.Directory]::CreateDirectory($script:State.DemoRoot)
    }
    $script:State.Config = $config
    $logDirectory = Resolve-IbrPath -Path ([string]$config.Paths.LogDirectory) -BaseDirectory $script:AppRoot
    $logPath = Initialize-IbrLog -Directory $logDirectory -BaseName 'SmartM365-IntuneBackupRecovery-GUI' -MaxFiles ([int]$config.Logging.MaxLogFiles)
    Set-IbrLogSink -Sink { param($line, $level) [void]$level; $script:LogQueue.Enqueue($line) } -Console $false
    Write-IbrLog ("{0} {1} - GUI{2}. Log: {3}" -f $script:Tool.ToolName, $script:Tool.ToolVersion, $(if ($Demo) { ' (demonstration)' } else { '' }), $logPath)
    $script:State.Catalog = Import-IbrCatalog -Path (Join-Path $script:AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)

    # Read even when nothing is asked: an incomplete copy of the application stops here.
    [void](Get-IbrTermsText -AppRoot $script:AppRoot)
    if (-not $Demo -and -not $ValidateOnly -and -not $SmokeTest -and -not (Confirm-IbrGuiTermsOfUse)) { return 0 }
    $window = Initialize-IbrGuiWindow
    Register-IbrGuiDispatcherExceptionHandler -Dispatcher $window.Dispatcher
    Initialize-IbrGuiWorker
    Write-IbrLog ("GUI ready. Catalog {0}: {1} types. No connection is made until you click Connect." -f $script:State.Catalog.catalogVersion, @($script:State.Catalog.types).Count)
    Update-IbrGuiLogPanel

    if ($ValidateOnly) {
        Stop-IbrGuiWorker
        Remove-IbrGuiDemoFolder
        Write-IbrLog 'GUI validation completed: the window was built without being displayed.'
        return 0
    }

    if ($SmokeTest) { Initialize-IbrGuiSmokeTest }
    $timer = [Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(200)
    $timer.Add_Tick({
            Update-IbrGuiLogPanel
            Update-IbrGuiUpload
            Update-IbrGuiBackupProgress
            if ($script:State.Job) { Complete-IbrGuiJob }
            if ($SmokeTest) { Invoke-IbrGuiSmokeTick }
        })
    $timer.Start()
    try { [void]$window.ShowDialog() }
    finally {
        $timer.Stop()
        Stop-IbrGuiWorker
        Set-IbrLogSink -Sink $null -Console $false
        Remove-IbrGuiDemoFolder
    }
    if ($SmokeTest) {
        $failed = $script:State.ErrorCount -gt 0 -or ($null -ne $script:State.Smoke -and $script:State.Smoke.Failed)
        Write-IbrLog ("Smoke test {0}. Errors: {1}" -f $(if ($failed) { 'FAILED' } else { 'passed' }), $script:State.ErrorCount)
        return $(if ($failed) { 1 } else { 0 })
    }
    return 0
}

$exitCode = 0
try { $exitCode = Start-IbrGui }
catch {
    $exitCode = 1
    $message = $_.Exception.Message
    $errorStack = $_.ScriptStackTrace
    Remove-IbrGuiDemoFolder
    try { Write-IbrLog $message -Level ERROR; Write-IbrLog $errorStack -Level ERROR -FileOnly } catch { Write-Verbose 'Log unavailable.' }
    if (-not $ValidateOnly -and -not $SmokeTest) { try { [void][Windows.MessageBox]::Show($message, 'Smart Intune Backup & Recovery', 'OK', 'Error') } catch { Write-Verbose 'Message box unavailable.' } }
    else { Write-Error $message -ErrorAction Continue }
}
exit $exitCode

#endregion

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCApPT+4Rro+4dQN
# 5jaID9nbhVVxfaoC9T7q7oBJC6C3RqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIP0Bz8Ft0GOMzRue9+40Nbl6plqOGJEgnqYd/5WdNtA7MA0GCSqG
# SIb3DQEBAQUABIIBgJ6tBRmLBq2f3mBvJiiOjMuH2613k+jv8Qi4DebyWeck5f8A
# dFa56FO7rLYI3C0eWVauECYgAkOYZty2C51PQcRbYTwm+ZNwOOlj9MQaom5czaHE
# JzhnYCYavIW7rtHl1Tl5kHhJRZ3wmsp8f1IhiXa1pSPUKGfcabnIb03tjLvY32Y9
# qSvndYmnlIFaIzLSquF1/KwvEpzjySgMZ20GrQrdIb+SlUe9GwJKDAhIpnH1Tu05
# sXbRBXgquH+w6moE7mweojuOIaF+mjbOJV9RcegyTSfoN9Ptd52nRSQu335QM9vT
# wLWlNhTdPEyGydT7RApObIOqKflj2/q10bDSL45oJcKmlYbG9F8WMaLSjMB3AuO5
# GaxHvm3NbRmquh/cHla2vQM/rXU1beHxdKuQec/IO1YOIOPqbxHv5SjUGSX+wY0d
# l/hXxvPk8uGw/3HhYXac+oD1eoH9TEARdhAEgzwxl+Pyb3u1BXrygI6jcPfAFaMB
# hJVBYm3wx82w/W1UPKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNjAw
# NDFaMC8GCSqGSIb3DQEJBDEiBCADxYntOZUYoYtp1oesuPfDxoO0daHX/IoV3dfh
# sRTlaTANBgkqhkiG9w0BAQEFAASCAgAPUitpAtOU432Zgrq20EXnI6uNJtmGV/vq
# bQn1j5Fmy1NGY9ToVZedvNxGZ6V6YuN6vG6JjhNxDWnvziBb21pwTPFK/z5ObGhr
# Yt3kksYwHta5/XJKZVMl2zEk1E1ZdVF8lhu0LvrqFPteMCkax+xFZUV0OHReFtST
# AZhqOYZsUaydZjOm4oHQa7UULhjsjPrmY1FXTkmFzhzBhGphr6k5uJ9h3/GPSyUx
# s+LOXU2zw6nGiRqNntzBt/f4P40JuXhO92Vfe05dE8rcZzaWnBbW7lCCYSgJDoHL
# 9MBdhIxU4ZPOD45uPwPCpLysS7J46GHf48fc2qaf73oTtEAqXLZEtF54OVt3aVZ9
# inkK56FFmQzthottOR/+FPAvn3RMW8TDEt1eYUSAOVQT8SJPp8J7nSS+THav94XD
# UB4uBmZrnJR1wrfqowInZNplG3ad0dYBGO++vJy5pzRKC4UB8HQpX2UyQBNVteUg
# OHeTjGuhMPcbbhZu4DEJdwdSMXzWSlPHG8LXeiiwXLtg0GQCFFfmdFB/cv8E5MqI
# 8UKroCN+9xVCoQiNhnL8kNGCny3ysxAFjQtRDAhjfmp+Laxr6N7yYZl4nig5rW7U
# 04WA+z02Fd5m4NyQyx0UENKwc+SUOJBySPrImLZH6emCwHFPQ8FaBGFV8UOlMn0s
# fcH/0SF+Ew==
# SIG # End signature block
