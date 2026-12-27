#Requires -Version 7.5
<#
.SYNOPSIS
    Window of Smart Intune Assessment & Design. Read only: nothing is ever changed in a tenant.

.DESCRIPTION
    Reads a tenant with GET requests only, or opens a collection, shows what was read, the findings and
    the recommendations, records the decisions and writes the documents. It calls the same functions as
    the command line and gives the same result.

    -Demo opens two fictitious tenants in a temporary folder; no sign-in is possible.
    -ValidateOnly builds the window without showing it and exits.
    -SmokeTest (with -Demo) runs a full scenario, then closes. Exit code 0 when no error was found.
    -CaptureFolder (with -Demo -SmokeTest) saves a picture of the window after the main steps;
    -CaptureWidth, -CaptureHeight and -CaptureScale choose its size and scale (percent).

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneAssessmentDesign-GUI.ps1

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneAssessmentDesign-GUI.ps1 -Demo

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    # Folder of the collections, assessments and documents. Default: SmartM365\IntuneAssessmentDesign in your Documents folder.
    [string]$OutputPath = '',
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
$script:Title = 'Smart Intune Assessment & Design'
if ($SmokeTest -and -not $Demo) { Write-Error '-SmokeTest needs -Demo.' -ErrorAction Continue; exit 1 }
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA) { Write-Error 'Start the window with the .cmd file, or with pwsh -STA.' -ErrorAction Continue; exit 1 }

$script:EngineModules = @('Core', 'Catalog', 'Protection', 'Config', 'Collect', 'Recommend', 'Decisions', 'Questions', 'Assessment', 'Document', 'Tenant', 'Workflow' | ForEach-Object { Join-Path $script:AppRoot "Modules\SmartM365.IntuneAssessmentDesign.$_.psm1" })
# Optional: opens backups of Smart Intune Backup & Recovery.
$script:BackupModule = Join-Path $script:AppRoot 'Modules\SmartM365.IntuneAssessmentDesign.IbrSource.psm1'
$script:CanOpenBackup = Test-Path -LiteralPath $script:BackupModule
if ($script:CanOpenBackup) { $script:EngineModules += $script:BackupModule }
try {
    foreach ($file in 'Gui.Theme', 'Gui.Window', 'Gui.SignIn', 'Gui.Data', 'Gui.Smoke') { . (Join-Path $script:AppRoot "Gui\SmartM365.IntuneAssessmentDesign.$file.ps1") }
    foreach ($file in $script:EngineModules) { Import-Module $file }
}
catch {
    $message = "A file of the tool is missing or damaged. Copy the complete folder again.`n`n" + $_.Exception.Message
    if (-not $ValidateOnly -and -not $SmokeTest) { try { [void][Windows.MessageBox]::Show($message, $script:Title, 'OK', 'Error') } catch { Write-Verbose 'Message box unavailable.' } }
    Write-Error $message -ErrorAction Continue
    exit 1
}

$script:LogQueue = [Collections.Concurrent.ConcurrentQueue[string]]::new()
$script:ProgressQueue = [Collections.Concurrent.ConcurrentQueue[object]]::new()
$script:Labels = Get-IadLabelSet -Language en
$script:Ui = @{}
$script:State = @{
    Worker = $null; Job = $null; Progress = $null; DataRoot = ''; DemoRoot = ''
    # Assessment on screen, and what is needed to save it again.
    Opened = $null; Protection = $null
    # Earlier assessment whose decisions are kept by the next one.
    Previous = $null
    Rows = @{ Coverage = @(); Objects = @(); Findings = @(); Recommendations = @() }
    Documents = @{}; Types = $null; Node = $null; Sorts = @{}; Filling = $false; Timer = $null; PendingSearch = ''
    ErrorCount = 0; LastError = ''; LastProgress = $null; Smoke = $null; SmokeAnswer = 'No'; SmokePassword = $null
}

#region Helpers

function Write-IadGuiError { param([Parameter(Mandatory = $true)][string]$Message) $script:State.ErrorCount++; $script:State.LastError = $Message; Write-IadLog $Message -Level ERROR }

function Show-IadGuiMessage {
    # During the automatic test nothing is shown; the test chooses the answer to a question.
    param([Parameter(Mandatory = $true)][string]$Text, [ValidateSet('Information', 'Warning', 'Error', 'Question')][string]$Icon = 'Information', [ValidateSet('OK', 'YesNo')][string]$Buttons = 'OK')
    if ($SmokeTest) { return $(if ($Buttons -eq 'YesNo') { $script:State.SmokeAnswer } else { 'OK' }) }
    $arguments = @{ Text = $Text; Title = $script:Title; Icon = $Icon; Buttons = $Buttons }
    if ($script:Ui['Window'] -and $script:Ui.Window.IsLoaded) { $arguments.Owner = $script:Ui.Window }
    return (Show-IadGuiMessageWindow @arguments)
}

function Invoke-IadGuiGuarded {
    # Runs the code of a control; an error is logged and shown, the window stays open.
    param([Parameter(Mandatory = $true)][string]$Context, [Parameter(Mandatory = $true)][scriptblock]$ScriptBlock, [object[]]$Arguments = @())
    try { & $ScriptBlock @Arguments }
    catch {
        Write-IadGuiError ('{0} failed: {1}' -f $Context, $_.Exception.Message)
        Write-IadLog $_.ScriptStackTrace -Level ERROR -FileOnly
        $script:Ui.StatusText.Text = '{0} failed: {1}' -f $Context, $_.Exception.Message
    }
}

function Set-IadGuiItem {
    # Fills a table and keeps the sort chosen by the user.
    param([Parameter(Mandatory = $true)][Windows.Controls.DataGrid]$Grid, [AllowNull()]$Items)
    $list = @(@($Items) | Where-Object { $null -ne $_ })
    $sort = $script:State.Sorts[$Grid.Name]
    if ($sort) { $list = @($list | Sort-Object -Property $sort.Path -Descending:$sort.Descending -Stable) }
    $Grid.ItemsSource = [object[]]$list
    foreach ($column in $Grid.Columns) { $column.SortDirection = $(if ($sort -and $column.SortMemberPath -eq $sort.Path) { if ($sort.Descending) { 'Descending' } else { 'Ascending' } } else { $null }) }
}

function Set-IadGuiSort {
    param([Parameter(Mandatory = $true)][Windows.Controls.DataGrid]$Grid, [Parameter(Mandatory = $true)][string]$Path)
    $sort = $script:State.Sorts[$Grid.Name]
    $script:State.Sorts[$Grid.Name] = @{ Path = $Path; Descending = [bool]($sort -and $sort.Path -eq $Path -and -not $sort.Descending) }
    $selected = $Grid.SelectedItem
    $script:State.Filling = $true
    try { Set-IadGuiItem -Grid $Grid -Items $Grid.ItemsSource; $Grid.SelectedItem = $selected } finally { $script:State.Filling = $false }
}

function Set-IadGuiPill {
    param([Parameter(Mandatory = $true)][string]$Name, [AllowEmptyString()][string]$Text = '', [string]$Style = 'Pill')
    $script:Ui[$Name + 'Text'].Text = $Text
    $script:Ui[$Name].Style = $script:Ui.Window.FindResource($Style)
    $script:Ui[$Name].Visibility = $(if ($Text) { 'Visible' } else { 'Collapsed' })
}

function Set-IadGuiErrorText { param([Parameter(Mandatory = $true)][string]$Name, [AllowEmptyString()][string]$Text = '') $script:Ui[$Name].Text = $Text; $script:Ui[$Name].Visibility = $(if ($Text) { 'Visible' } else { 'Collapsed' }) }

function Set-IadGuiDetail {
    # Titles in bold, one paragraph for each line. The text can be selected and copied.
    param([Parameter(Mandatory = $true)][Windows.Controls.RichTextBox]$Box, [AllowNull()][object[]]$Section)
    $document = [Windows.Documents.FlowDocument]::new()
    $document.FontFamily = $script:Ui.Window.FontFamily; $document.FontSize = 13; $document.PagePadding = [Windows.Thickness]::new(0, 0, 8, 0)
    foreach ($part in @($Section)) {
        if ($null -eq $part) { continue }
        $title = [Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new($part.Title))
        $title.FontWeight = 'SemiBold'; $title.Margin = [Windows.Thickness]::new(0, 8, 0, 2); $title.Foreground = $script:Ui.Window.FindResource('Iad.AccentText')
        $document.Blocks.Add($title)
        foreach ($line in @($part.Lines)) { $text = [Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new([string]$line)); $text.Margin = [Windows.Thickness]::new(0, 0, 0, 3); $document.Blocks.Add($text) }
    }
    $Box.Document = $document
}

function Set-IadGuiCombo {
    param([Parameter(Mandatory = $true)][string]$Name, [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Items)
    $before = [string]$script:Ui[$Name].SelectedItem
    $script:Ui[$Name].ItemsSource = $Items
    $script:Ui[$Name].SelectedIndex = [Math]::Max([Math]::Min(0, $Items.Count - 1), [array]::IndexOf($Items, $before))
}

function Set-IadGuiLogVisible {
    param([bool]$Visible)
    $script:Ui.LogTextBox.Visibility = $(if ($Visible) { 'Visible' } else { 'Collapsed' })
    $script:Ui.ToggleLogButton.Content = $(if ($Visible) { 'Hide log' } else { 'Show log' })
    if ($Visible) { $script:Ui.LogTextBox.ScrollToEnd() }
}

function Update-IadGuiLog {
    $line = $null
    $last = ''
    while ($script:LogQueue.TryDequeue([ref]$line)) { $script:Ui.LogTextBox.AppendText($line + [Environment]::NewLine); $last = $line }
    if (-not $last) { return }
    $script:Ui.LogTextBox.ScrollToEnd()
    # The last line says how far a long operation is.
    if ($script:State.Job -and $last.Length -gt 20) { $script:Ui.StatusText.Text = $script:State.Job.Title + ' - ' + $last.Substring(20) }
}

function Update-IadGuiProgress {
    # The operation announces its steps: the window opens then, and follows them.
    $message = $null
    $last = $null
    while ($script:ProgressQueue.TryDequeue([ref]$message)) {
        if (-not $script:State.Job -or $script:State.Job.Stopped) { continue }
        if ($null -ne $message.Plan) { Close-IadGuiProgress; $script:State.Progress = New-IadGuiProgressWindow -Plan $message.Plan } else { $last = $message }
    }
    if ($null -eq $script:State.Progress -or $null -eq $last) { return }
    $view = Get-IadGuiProgressView -Plan $script:State.Progress.Plan -Step $last.Step -Index $last.Index -Count $last.Count -Detail $last.Detail
    $window = $script:State.Progress.Window
    if ($window.FindName('SummaryText').Text -cne $view.Summary) { $window.FindName('SummaryText').Text = $view.Summary; $window.FindName('StepList').ItemsSource = [object[]]$view.Lines }
    $window.FindName('StepProgress').Value = $view.Percent
    $window.FindName('DetailText').Text = $view.Detail
    $script:State.Progress.View = $view
    $script:State.Progress.Seen[$last.Step] = $true
}

function New-IadGuiProgressWindow {
    param([Parameter(Mandatory = $true)][string[]]$Plan)
    $window = New-IadGuiThemedWindow -Xaml $script:IadGuiProgressXaml
    $window.Title = $script:State.Job.Title
    $window.Icon = $script:Ui.Window.Icon
    $view = Get-IadGuiProgressView -Plan $Plan
    $window.FindName('SummaryText').Text = $view.Summary
    $window.FindName('StepList').ItemsSource = [object[]]$view.Lines
    $window.FindName('StopButton').Visibility = $script:Ui.CancelJobButton.Visibility
    $window.FindName('StopButton').Add_Click({ $script:State.Progress.Window.FindName('StopButton').IsEnabled = $false; $script:Ui.CancelJobButton.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) })
    $window.FindName('HideButton').Add_Click({ $script:State.Progress.Window.Hide() })
    # The close button only hides the window: the analysis goes on.
    $window.Add_Closing({ param($eventSource, $eventData) if ($null -ne $script:State.Progress -and -not $script:State.Progress.Closing) { $eventData.Cancel = $true; $eventSource.Hide() } })
    if ($script:Ui.Window.IsLoaded) { $window.Owner = $script:Ui.Window; $window.Show() }
    return @{ Window = $window; Plan = $Plan; View = $view; Seen = @{}; Closing = $false }
}

function Close-IadGuiProgress {
    if ($null -eq $script:State.Progress) { return }
    $script:State.Progress.Closing = $true
    $script:State.LastProgress = $script:State.Progress
    $script:State.Progress.Window.Close()
    $script:State.Progress = $null
    if ($script:Ui.Window.IsLoaded -and -not $SmokeTest) { [void]$script:Ui.Window.Activate() }
}

function Open-IadGuiPath { param([AllowEmptyString()][string]$Path) if ($Path -and -not $SmokeTest -and (Test-Path -LiteralPath $Path)) { Invoke-Item -LiteralPath $Path } }

function Open-IadGuiPage {
    # The only program that the window starts: the browser, for a Microsoft documentation page.
    param([AllowEmptyString()][string]$Url)
    if (-not $Url.StartsWith('https://learn.microsoft.com/', [StringComparison]::Ordinal)) { throw 'This is not a Microsoft documentation page.' }
    if (-not $SmokeTest) { Start-Process -FilePath $Url }
}

#endregion

#region Background work

function Initialize-IadGuiWorker {
    $runspace = [Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $runspace.ThreadOptions = [Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $runspace.Open()
    $runspace.SessionStateProxy.SetVariable('IadLogQueue', $script:LogQueue)
    $runspace.SessionStateProxy.SetVariable('IadProgressQueue', $script:ProgressQueue)
    $script:State.Worker = $runspace
    $powerShell = [PowerShell]::Create()
    $powerShell.Runspace = $runspace
    [void]$powerShell.AddScript({
            param($Modules, $LogPath)
            Set-StrictMode -Version Latest
            $ErrorActionPreference = 'Stop'
            foreach ($file in $Modules) { Import-Module $file }
            Set-IadLogPath -Path $LogPath
            Set-IadLogSink -Sink { param($line, $level) [void]$level; $IadLogQueue.Enqueue($line) } -Console $false
            Set-IadProgressSink -Sink { param($message) $IadProgressQueue.Enqueue($message) }
        }.ToString()).AddArgument($script:EngineModules).AddArgument((Get-IadLogPath))
    try { [void]$powerShell.Invoke(); if ($powerShell.Streams.Error.Count -gt 0) { throw $powerShell.Streams.Error[0].Exception } } finally { $powerShell.Dispose() }
}

function Start-IadGuiJob {
    param(
        [Parameter(Mandatory = $true)][string]$Title, [Parameter(Mandatory = $true)][scriptblock]$Script, [object[]]$Arguments = @(),
        [Parameter(Mandatory = $true)][scriptblock]$OnSuccess, [scriptblock]$OnEnd, [switch]$CanStop
    )
    if ($script:State.Job) { $script:Ui.StatusText.Text = "'{0}' is still running." -f $script:State.Job.Title; return }
    $powerShell = [PowerShell]::Create()
    $powerShell.Runspace = $script:State.Worker
    [void]$powerShell.AddScript($Script.ToString())
    foreach ($argument in $Arguments) { [void]$powerShell.AddArgument($argument) }
    $script:State.Job = @{ PowerShell = $powerShell; Handle = $powerShell.BeginInvoke(); Title = $Title; OnSuccess = $OnSuccess; OnEnd = $OnEnd; Stopped = $false; Started = [datetime]::Now }
    $script:Ui.CancelJobButton.Visibility = $(if ($CanStop) { 'Visible' } else { 'Collapsed' })
    $script:Ui.CancelJobButton.IsEnabled = $true
    Set-IadGuiBusy -Busy $true
    $script:Ui.StatusText.Text = $Title + '...'
}

function Complete-IadGuiJob {
    $job = $script:State.Job
    if (-not $job -or -not $job.Handle.IsCompleted) { return }
    Update-IadGuiProgress
    $script:State.Job = $null
    Close-IadGuiProgress
    $output = $null
    $failure = $null
    try { $output = $job.PowerShell.EndInvoke($job.Handle); if ($job.PowerShell.HadErrors -and $job.PowerShell.Streams.Error.Count -gt 0) { $failure = $job.PowerShell.Streams.Error[0].Exception } }
    catch { $failure = $_.Exception }
    finally { $job.PowerShell.Dispose() }
    $script:Ui.CancelJobButton.Visibility = 'Collapsed'
    if ($job.OnEnd) { Invoke-IadGuiGuarded -Context $job.Title -ScriptBlock $job.OnEnd }
    Set-IadGuiBusy -Busy $false
    if ($job.Stopped) {
        # The collection is saved before the assessment: a late stop leaves it.
        $saved = @(Get-IadGuiSavedPath -DataRoot $script:State.DataRoot -Since $job.Started)
        $script:Ui.StatusText.Text = $job.Title + ' stopped' + $(if ($saved.Count -gt 0) { '. Already saved: ' + ($saved -join ', ') } else { '. Nothing was saved.' })
        Write-IadLog -Level WARN ($script:Ui.StatusText.Text)
        if ($saved.Count -gt 0) { Update-IadGuiItemList }
        return
    }
    if ($failure) {
        while ($failure -is [Management.Automation.MethodInvocationException] -and $failure.InnerException) { $failure = $failure.InnerException }
        Write-IadGuiError ('{0} failed: {1}' -f $job.Title, $failure.Message)
        $script:Ui.StatusText.Text = $job.Title + ' failed'
        [void](Show-IadGuiMessage -Text ("{0} failed.`n`n{1}" -f $job.Title, $failure.Message) -Icon Error)
        return
    }
    $script:Ui.StatusText.Text = $job.Title + ' completed'
    Invoke-IadGuiGuarded -Context $job.Title -ScriptBlock $job.OnSuccess -Arguments @($(if ($output.Count -gt 0) { $output[$output.Count - 1] } else { $null }))
}

function Stop-IadGuiWorker {
    if ($script:State.Job) { try { $script:State.Job.PowerShell.Stop() } catch { Write-Verbose 'The operation could not be stopped.' }; $script:State.Job = $null }
    if ($script:State.Worker) { $script:State.Worker.Close(); $script:State.Worker.Dispose(); $script:State.Worker = $null }
}

function Set-IadGuiBusy {
    param([bool]$Busy)
    $script:Ui.OperationProgress.IsIndeterminate = $Busy
    $script:Ui.OperationProgress.Visibility = $(if ($Busy) { 'Visible' } else { 'Hidden' })
    foreach ($name in 'OpenFolderButton', 'OpenFileButton', 'RefreshButton', 'ImportProfilesButton') { $script:Ui[$name].IsEnabled = -not $Busy }
    Update-IadGuiCommand
}

function Update-IadGuiCommand {
    # Which buttons can be used now.
    $u = $script:Ui
    $free = $null -eq $script:State.Job
    $loaded = $null -ne $script:State.Opened
    $item = $u.ItemsGrid.SelectedItem
    $u.OpenItemButton.IsEnabled = $free -and $null -ne $item
    $u.KeepDecisionsButton.IsEnabled = $free -and $null -ne $item -and $item.Kind -eq 'Assessment'
    $u.ClearPreviousButton.IsEnabled = $free -and $null -ne $script:State.Previous
    $u.CollectButton.IsEnabled = $free -and -not $Demo -and $null -ne $u.ProfileCombo.SelectedItem
    foreach ($name in 'CoverageTab', 'ConfigurationTab', 'FindingsTab', 'RecommendationsTab', 'DocumentsTab') { $u[$name].IsEnabled = $loaded }
    $finding = $u.FindingsGrid.SelectedItem
    $u.AddExceptionButton.IsEnabled = $free -and $null -ne $finding -and $finding.ResultKey -notin 'Compliant', 'NotApplicable'
    $u.FindingSourceButton.IsEnabled = $null -ne $finding -and $finding.Definition.source.url.StartsWith('https://learn.microsoft.com/', [StringComparison]::Ordinal)
    $u.QuestionsButton.IsEnabled = $free -and $loaded
    $u.RemoveExceptionButton.IsEnabled = $free -and $null -ne $u.ExceptionsGrid.SelectedItem
    $count = $u.RecommendationsGrid.SelectedItems.Count
    foreach ($name in 'AcceptButton', 'RejectButton', 'DeferButton', 'SetPriorityButton') { $u[$name].IsEnabled = $free -and $count -gt 0 }
    $u.ObjectExceptionButton.IsEnabled = $free -and $count -eq 1
    $u.RecommendationSourceButton.IsEnabled = $count -eq 1 -and $u.RecommendationsGrid.SelectedItem.Definition.source.url.StartsWith('https://learn.microsoft.com/', [StringComparison]::Ordinal)
    $u.ExportButton.IsEnabled = $free -and $loaded -and ($u.AsIsCheck.IsChecked -or $u.TargetCheck.IsChecked -or $u.ChangesCheck.IsChecked)
    $u.OpenDocumentButton.IsEnabled = $null -ne $u.DocumentsGrid.SelectedItem
}

#endregion

#region Source

function Update-IadGuiItemList {
    $rows = Get-IadGuiStoredItem -DataRoot $script:State.DataRoot
    Set-IadGuiItem -Grid $script:Ui.ItemsGrid -Items $rows
    $script:Ui.ItemsEmptyText.Visibility = $(if ($rows.Count -eq 0) { 'Visible' } else { 'Collapsed' })
    Update-IadGuiCommand
}

function Read-IadGuiPassword {
    param([Parameter(Mandatory = $true)][string]$FileName)
    if ($SmokeTest) { return $script:State.SmokePassword }
    $window = New-IadGuiPasswordWindow -FileName $FileName -Owner $script:Ui.Window
    if (-not $window.ShowDialog()) { return $null }
    return $window.FindName('PasswordInput').SecurePassword
}

function Test-IadGuiBackup { param([Parameter(Mandatory = $true)][string]$Path) return ($script:CanOpenBackup -and (Test-IadBackupPath -Path $Path)) }

function Get-IadGuiProtection {
    <#
    .SYNOPSIS
        Protection to open a path: none for a folder, a password that is asked, or the certificate
        named in the file. Canceled is true when the user gave no password.
    #>
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return [pscustomobject]@{ Protection = $null; Canceled = $false } }
    $header = if (Test-IadGuiBackup -Path $Path) { Read-IadBackupHeader -Path $Path } else { Read-IadArchiveHeader -Path $Path }
    if ($header.protection.kind -ne 'Password') { return [pscustomobject]@{ Protection = (New-IadCertificateProtection -Thumbprint $header.protection.thumbprint); Canceled = $false } }
    $password = Read-IadGuiPassword -FileName (Split-Path $Path -Leaf)
    if ($null -eq $password) { return [pscustomobject]@{ Protection = $null; Canceled = $true } }
    return [pscustomobject]@{ Protection = (New-IadPasswordProtection -Password $password); Canceled = $false }
}

function Set-IadGuiPrevious {
    param([AllowNull()]$Item)
    $script:State.Previous = $null
    if ($null -ne $Item) {
        $access = Get-IadGuiProtection -Path $Item.Path
        if ($access.Canceled) { return }
        $script:State.Previous = [pscustomobject]@{ Path = $Item.Path; Protection = $access.Protection }
    }
    $script:Ui.PreviousText.Text = $(if ($script:State.Previous) { 'The next collection keeps the decisions of ' + $Item.Name } else { 'Decisions of an earlier assessment of the same tenant can be kept.' })
    Update-IadGuiCommand
}

function Open-IadGuiSource {
    # Opens an assessment, or a collection (or a backup, converted first) that is then assessed and saved.
    param([Parameter(Mandatory = $true)][string]$Path)
    $access = Get-IadGuiProtection -Path $Path
    if ($access.Canceled) { return }
    $previous = $script:State.Previous
    $protection = $access.Protection
    $backup = Test-IadGuiBackup -Path $Path
    $acceptance = $null
    # A backup folder is not encrypted: the encryption chosen in the page protects the result.
    if ($backup -and $null -eq $protection) { Set-IadGuiErrorText -Name CollectError; 
        try { $protection = Get-IadGuiNewProtection } catch { Set-IadGuiErrorText -Name CollectError -Text $_.Exception.Message; return }
        if ($null -eq $protection) { $acceptance = Read-IadGuiPlaintextAcceptance; if ($null -eq $acceptance) { return } }
    }
    Start-IadGuiJob -Title 'Open' -Arguments @($Path, $protection, $previous, $script:State.DataRoot, $backup, $acceptance) -Script {
        param($Path, $Protection, $Previous, $DataRoot, $Backup, $Acceptance)
        if ($Backup) { Start-IadProgress -Step Convert, OpenCollection, Settings, Rules, Recommendations, SaveAssessment; Write-IadProgress -Step Convert; $Path = (Import-IadBackup -Path $Path -Protection $Protection -PlaintextAcceptance $Acceptance -DataRoot $DataRoot).Path }
        $kind = if (Test-Path -LiteralPath $Path -PathType Leaf) { Get-IadPropertyText -InputObject (Read-IadArchiveHeader -Path $Path) -Path 'metadata.kind' } elseif (Test-Path -LiteralPath (Join-Path $Path 'assessment.json')) { 'IadAssessment' } else { 'IadCollection' }
        if ($kind -ceq 'IadAssessment') { return [pscustomobject]@{ Opened = (Read-IadAssessment -Path $Path -Protection $Protection); Protection = $Protection; Collected = $null; UsedPrevious = $false; Assessed = $false } }
        if (-not $Backup) { Start-IadProgress -Step OpenCollection, Settings, Rules, Recommendations, SaveAssessment }
        Write-IadProgress -Step OpenCollection
        $collection = Read-IadCollection -Path $Path -Protection $Protection
        $earlier = if ($null -ne $Previous) { Read-IadAssessment -Path $Previous.Path -Protection $Previous.Protection } else { $null }
        $save = if ($null -ne $Acceptance) { $null } elseif ($null -ne $Protection) { $Protection } elseif ($null -ne $earlier -and $earlier.Encrypted) { $Previous.Protection } else { $null }
        return [pscustomobject]@{ Opened = (Invoke-IadCollectionAssessment -Collection $collection -Previous $earlier -Protection $save -PlaintextAcceptance $Acceptance -DataRoot $DataRoot); Protection = $save; Collected = $null; UsedPrevious = ($null -ne $earlier); Assessed = $true }
    } -OnSuccess { param($result) Show-IadGuiOpened -Result $result; if ($result.Assessed) { Invoke-IadGuiNewQuestion } }
}

function Update-IadGuiProfileList {
    $names = @()
    if (-not $Demo -and (Test-Path -LiteralPath (Get-IadConfigPath) -PathType Leaf)) { $names = @((Get-IadConfiguration).tenants.PSObject.Properties | ForEach-Object Name) }
    Set-IadGuiCombo -Name ProfileCombo -Items ([string[]]$names)
    Update-IadGuiProfile
}

$script:IadGuiSignIns = [ordered]@{ Certificate = 'Certificate, no window'; Interactive = 'Your account, with the application of the profile'; InteractiveMicrosoft = 'Your account, with the application of Microsoft Graph PowerShell' }

function Get-IadGuiSignIn {
    # The key of the way to sign in that is shown in the list.
    $text = [string]$script:Ui.SignInCombo.SelectedItem
    return [string]@($script:IadGuiSignIns.Keys | Where-Object { $script:IadGuiSignIns[$_] -ceq $text })[0]
}

function Update-IadGuiProfile {
    $name = [string]$script:Ui.ProfileCombo.SelectedItem
    $encrypted = $true
    $signIns = [string[]]@()
    if ($Demo) { $script:Ui.ProfileText.Text = 'Not available in the demonstration.' }
    elseif (-not $name) { $script:Ui.ProfileText.Text = 'No tenant profile yet. Import one, or write it in {0}.' -f (Split-Path (Get-IadConfigPath) -Leaf) }
    else {
        $tenantProfile = Get-IadTenantProfile -Name $name
        $encrypted = $tenantProfile.RequireEncryption
        $signIns = [string[]]@(Get-IadSignInChoice -TenantProfile $tenantProfile | ForEach-Object { $script:IadGuiSignIns[$_] })
        $script:Ui.ProfileText.Text = '{0} tenant.{1}' -f $tenantProfile.Environment, $(if ($encrypted) { ' The files are encrypted, unless you accept the risks of readable files.' } else { '' })
    }
    # The way of the profile comes first, and is chosen again with each profile.
    $script:Ui.SignInCombo.ItemsSource = $signIns
    $script:Ui.SignInCombo.SelectedIndex = [Math]::Min(0, $signIns.Count - 1)
    Set-IadGuiCombo -Name EncryptionCombo -Items ([string[]]$(if ($encrypted) { 'Password', 'Certificate', 'None' } else { 'None', 'Password', 'Certificate' }))
    # None is never kept from another profile: for production, it is chosen each time.
    if ($encrypted -and [string]$script:Ui.EncryptionCombo.SelectedItem -eq 'None') { $script:Ui.EncryptionCombo.SelectedIndex = 0 }
    Update-IadGuiEncryption
}

function Update-IadGuiEncryption {
    $mode = [string]$script:Ui.EncryptionCombo.SelectedItem
    $script:Ui.PasswordPanel.Visibility = $(if ($mode -eq 'Password') { 'Visible' } else { 'Collapsed' })
    $script:Ui.CertificatePanel.Visibility = $(if ($mode -eq 'Certificate') { 'Visible' } else { 'Collapsed' })
}

function New-IadGuiPlaintextWindow {
    # The risks of files without encryption. The button works only after the box is checked.
    $window = New-IadGuiThemedWindow -Xaml $script:IadGuiPlaintextXaml
    if ($script:Ui.Window.IsLoaded) { $window.Owner = $script:Ui.Window }
    $window.Icon = $script:Ui.Window.Icon
    $window.FindName('RiskList').ItemsSource = [string[]]@(Get-IadPlaintextRisk -Path $script:State.DataRoot)
    $window.FindName('AuthorInput').Text = $script:Ui.AuthorBox.Text
    $update = { $window.FindName('AcceptButton').IsEnabled = [bool]$window.FindName('AcceptCheck').IsChecked -and -not [string]::IsNullOrWhiteSpace($window.FindName('AuthorInput').Text) }.GetNewClosure()
    $window.FindName('AcceptCheck').Add_Click($update); $window.FindName('AuthorInput').Add_TextChanged($update)
    $window.FindName('AcceptButton').Add_Click({ $window.DialogResult = $true }.GetNewClosure())
    return $window
}

function Read-IadGuiPlaintextAcceptance {
    # Returns the acceptance, or nothing when the person goes back.
    $window = New-IadGuiPlaintextWindow
    if (-not $window.ShowDialog()) { return $null }
    return (New-IadPlaintextAcceptance -Author $window.FindName('AuthorInput').Text)
}

function Get-IadGuiNewProtection {
    # Protection of the files that will be written. The message of a mistake is shown in the page.
    switch ([string]$script:Ui.EncryptionCombo.SelectedItem) {
        'Password' {
            $first = $script:Ui.NewPassword.SecurePassword
            if ($first.Length -lt 12) { throw (New-IadException -Message 'The password needs at least 12 characters.') }
            if (-not (Test-IadSecureStringEqual -First $first -Second $script:Ui.NewPasswordAgain.SecurePassword)) { throw (New-IadException -Message 'The two passwords are different.') }
            return (New-IadPasswordProtection -Password $first)
        }
        'Certificate' {
            if ([string]::IsNullOrWhiteSpace($script:Ui.ThumbprintBox.Text)) { throw (New-IadException -Message 'The thumbprint of the certificate is required.') }
            return (New-IadCertificateProtection -Thumbprint $script:Ui.ThumbprintBox.Text)
        }
    }
    return $null
}

function Update-IadGuiTypeCount {
    $selected = @($script:State.Types.Rows | Where-Object { $_['Selected'] }).Count
    $script:Ui.TypesText.Text = '{0} of {1} types to read' -f $selected, $script:State.Types.Rows.Count
}

function Invoke-IadGuiCollect {
    Set-IadGuiErrorText -Name CollectError
    $tenantProfile = Get-IadSignInProfile -TenantProfile (Get-IadTenantProfile -Name ([string]$script:Ui.ProfileCombo.SelectedItem)) -SignIn (Get-IadGuiSignIn)
    [void]$script:Ui.TypesGrid.CommitEdit()
    $keys = [string[]]@($script:State.Types.Rows | Where-Object { $_['Selected'] } | ForEach-Object { $_['Key'] })
    try {
        if ($keys.Count -eq 0) { throw (New-IadException -Message 'Select at least one type.') }
        $protection = Get-IadGuiNewProtection
        $acceptance = $null
        if ($null -eq $protection -and $tenantProfile.RequireEncryption) { $acceptance = Read-IadGuiPlaintextAcceptance; if ($null -eq $acceptance) { return } }
        Assert-IadProfileProtection -TenantProfile $tenantProfile -Protection $protection -PlaintextAcceptance $acceptance
    }
    catch { Set-IadGuiErrorText -Name CollectError -Text $_.Exception.Message; return }
    $entra = @((Get-IadCatalog).types | Where-Object { $_.option -and $_.key -in $keys }).Count -gt 0
    $production = $tenantProfile.Environment -ne 'Test'
    $text = "Read the tenant of the profile '{0}' ({1})?`n`n{2}. Only GET requests are sent: nothing is changed.`n{3}" -f $tenantProfile.Name, $tenantProfile.Environment, $("$($keys.Count) types" + $(if ($entra) { ', with the Entra option (permission Policy.Read.All)' })), $(if ($tenantProfile.AuthMode -eq 'Certificate') { 'The sign-in uses the certificate of the profile.' } else { 'A Microsoft sign-in window will open.' })
    if ((Show-IadGuiMessage -Text $text -Icon $(if ($production) { 'Warning' } else { 'Question' }) -Buttons YesNo) -ne 'Yes') { return }
    if ($tenantProfile.AuthMode -ne 'Certificate') {
        $script:Ui.SignInText.Text = "Sign in to the tenant of the profile '{0}' in the window that opens. Read permissions only are requested: {1}" -f $tenantProfile.Name, ((Get-IadReadPermission -TypeKey $keys) -join ', ')
        if ($tenantProfile.ClientId) { $script:Ui.SignInText.Text += "`nThe page opens in the browser. If it shows an error (AADSTS500113: no reply address), the application of the profile does not allow a sign-in window: stop, then choose another sign-in." }
        $script:Ui.SignInBanner.Visibility = 'Visible'
        try { [void](Set-IadGuiSignInOwner -Window $script:Ui.Window) } catch { Write-IadLog -Level WARN ('The sign-in window can open behind this window: ' + $_.Exception.Message) }
    }
    Start-IadGuiJob -Title 'Read the tenant' -CanStop -Arguments @($tenantProfile, $keys, $protection, $script:State.Previous, $script:State.DataRoot, $acceptance) -Script {
        param($TenantProfile, $TypeKey, $Protection, $Previous, $DataRoot, $Acceptance)
        Start-IadProgress -Step SignIn, Types, Names, SaveCollection, OpenCollection, Settings, Rules, Recommendations, SaveAssessment
        # The earlier assessment is opened first: a wrong file stops before the long read.
        $earlier = if ($null -ne $Previous) { Read-IadAssessment -Path $Previous.Path -Protection $Previous.Protection } else { $null }
        $collected = Invoke-IadTenantCollection -TenantProfile $TenantProfile -TypeKey $TypeKey -Protection $Protection -PlaintextAcceptance $Acceptance -DataRoot $DataRoot
        Write-IadProgress -Step OpenCollection
        $collection = Read-IadCollection -Path $collected.Path -Protection $Protection
        $save = if ($null -ne $Acceptance) { $null } elseif ($null -ne $Protection) { $Protection } elseif ($null -ne $earlier -and $earlier.Encrypted) { $Previous.Protection } else { $null }
        return [pscustomobject]@{ Opened = (Invoke-IadCollectionAssessment -Collection $collection -Previous $earlier -Protection $save -PlaintextAcceptance $Acceptance -DataRoot $DataRoot); Protection = $save; Collected = $collected; UsedPrevious = ($null -ne $earlier) }
    } -OnEnd { Set-IadGuiSignInOwner; $script:Ui.SignInBanner.Visibility = 'Collapsed' } -OnSuccess {
        param($result)
        $script:Ui.NewPassword.Clear(); $script:Ui.NewPasswordAgain.Clear()
        Show-IadGuiOpened -Result $result
        $notes = @(
            if ($result.Collected.WriteRights.Count -gt 0) { "The identity can also change the tenant: {0}. This tool never uses these rights." -f ($result.Collected.WriteRights -join ', ') }
            if ($result.Collected.GroupsNotRead) { 'The names of the groups could not be read: the documents show their ids.' }
            if ($result.Collected.NotRead -gt 0) { '{0} type(s) could not be read. The page Coverage gives the reasons; the rules that need them are "Not evaluated".' -f $result.Collected.NotRead })
        if ($notes.Count -gt 0) { [void](Show-IadGuiMessage -Text ($notes -join "`n`n") -Icon Warning) }
        Invoke-IadGuiNewQuestion
    }
}

#endregion

#region Assessment on screen

function Show-IadGuiOpened {
    param([Parameter(Mandatory = $true)]$Result)
    $script:State.Opened = $Result.Opened
    $script:State.Protection = $Result.Protection
    if ($Result.UsedPrevious) { Set-IadGuiPrevious }
    $assessment = $Result.Opened.Assessment
    $script:State.Documents = @{}
    foreach ($document in @($assessment.configuration)) { $script:State.Documents[$document.typeKey + '|' + $document.id] = $document }
    $script:State.Rows.Coverage = @(Get-IadGuiCoverageRow -Assessment $assessment -Labels $script:Labels)
    $script:State.Rows.Objects = @(Get-IadGuiObjectRow -Assessment $assessment -Labels $script:Labels)
    $script:State.Filling = $true
    try {
        foreach ($name in 'ObjectSearch', 'FindingSearch', 'RecommendationSearch', 'ReasonBox', 'OwnerBox', 'DueBox') { $script:Ui[$name].Text = '' }
        foreach ($name in 'CoverageCombo', 'ResultCombo', 'PriorityCombo', 'KindCombo', 'DecisionCombo', 'NewPriorityCombo') { $script:Ui[$name].SelectedIndex = 0 }
        Set-IadGuiCombo -Name FindingAreaCombo -Items ([string[]]@(@('All') + @(Get-IadChapter | ForEach-Object { $script:Labels["chapter.$_"] })))
        $script:Ui.FindingAreaCombo.SelectedIndex = 0
    }
    finally { $script:State.Filling = $false }
    Set-IadGuiItem -Grid $script:Ui.ProblemsGrid -Items (Get-IadGuiProblemRow -Assessment $assessment -Labels $script:Labels)
    Set-IadGuiItem -Grid $script:Ui.DocumentsGrid -Items $null
    Update-IadGuiCoverage
    Update-IadGuiTree
    Update-IadGuiDecisionView
    Update-IadGuiItemList
    Update-IadGuiDocumentList
    $production = $assessment.collection.tenant.environment -notin 'Test', 'Demo'
    $script:Ui.TenantText.Text = [string]$assessment.collection.tenant.displayName
    Set-IadGuiPill -Name EnvironmentPill -Text ([string]$assessment.collection.tenant.environment) -Style $(if ($production) { 'PillWarning' } else { 'Pill' })
    Set-IadGuiPill -Name SourcePill -Text ('Read on ' + ([string]$assessment.collection.createdAt).Substring(0, 10))
    Set-IadGuiPill -Name EncryptedPill -Text $(if ($Result.Opened.Encrypted) { 'Encrypted' } else { 'Not encrypted' }) -Style $(if ($Result.Opened.Encrypted) { 'PillSuccess' } elseif ($production) { 'PillWarning' } else { 'Pill' })
    Set-IadGuiPill -Name IncompletePill -Text $(if ($assessment.collection.incomplete) { 'Incomplete: see Coverage' } else { '' }) -Style 'PillWarning'
    $script:Ui.ContextBar.Visibility = 'Visible'
    $script:Ui.DocumentWarning.Text = 'The documents are not encrypted. They describe the configuration of {0}: choose where you keep them and who receives them.' -f $(if ($production) { 'a production tenant' } else { 'a tenant' })
    Update-IadGuiCommand
    $script:Ui.MainTabs.SelectedItem = $script:Ui.FindingsTab
}

function Update-IadGuiDecisionView {
    # Everything that depends on decisions, exceptions and priorities. The selection is kept.
    $assessment = $script:State.Opened.Assessment
    $set = $script:State.Opened.Decisions
    $script:State.Rows.Findings = @(Get-IadGuiFindingRow -Assessment $assessment -DecisionSet $set -Labels $script:Labels)
    $script:State.Rows.Recommendations = @(Get-IadGuiRecommendationRow -Assessment $assessment -DecisionSet $set -Labels $script:Labels)
    Update-IadGuiFindingList
    Update-IadGuiRecommendationList
    Update-IadGuiQuestion
    Set-IadGuiItem -Grid $script:Ui.ExceptionsGrid -Items (Get-IadGuiExceptionRow -DecisionSet $set)
    $scores = @(Get-IadGuiScoreRow -Assessment $assessment -DecisionSet $set -Labels $script:Labels)
    Set-IadGuiItem -Grid $script:Ui.ScoreGrid -Items $scores
    Set-IadGuiPill -Name ScorePill -Text ('Score {0} - {1} not evaluated' -f $scores[0].Score, $scores[0].NotEvaluated)
    $open = @($script:State.Rows.Recommendations | Where-Object { $_.Priority -in 'P1', 'P2' -and $_.DecisionKey -in 'None', 'ToReview' }).Count
    $waiting = Get-IadGuiWaitingCount
    Set-IadGuiPill -Name OpenPill -Text $(if ($open -gt 0) { "$open P1 or P2 without decision" } elseif ($waiting -gt 0) { 'Questions to answer' } else { 'Every P1 and P2 has a decision' }) -Style $(if ($open + $waiting -gt 0) { 'PillWarning' } else { 'PillSuccess' })
    $script:Ui.TargetText.Text = $(if ($open -gt 0) { "$open recommendation(s) P1 or P2 have no decision: only a draft of the target design can be written." } elseif ($waiting -gt 0) { "$waiting possible recommendation(s) P1 or P2 wait for the answer to a question (page Findings): only a draft of the target design can be written." } else { 'Every P1 and P2 recommendation has a decision: the final target design can be written.' })
    Update-IadGuiCommand
}

function Update-IadGuiCoverage {
    $rows = @($script:State.Rows.Coverage)
    $show = [string]$script:Ui.CoverageCombo.SelectedItem
    Set-IadGuiItem -Grid $script:Ui.CoverageGrid -Items $(switch ($show) { 'With a problem' { $rows | Where-Object Problem } 'With objects' { $rows | Where-Object Objects -GT 0 } default { $rows } })
    $script:Ui.CoverageText.Text = '{0} types, {1} objects, {2} type(s) with a problem' -f $rows.Count, ($rows | Measure-Object Objects -Sum).Sum, @($rows | Where-Object Problem).Count
}

function Update-IadGuiTree {
    $tree = $script:Ui.ConfigurationTree
    $tree.Items.Clear()
    $add = { param($parent, $text, $tag) $node = [Windows.Controls.TreeViewItem]::new(); $node.Header = $text; $node.Tag = $tag; [void]$parent.Items.Add($node); $node }
    $all = & $add $tree ('All objects ({0})' -f $script:State.Rows.Objects.Count) ''
    foreach ($chapter in Get-IadChapter) {
        $rows = @($script:State.Rows.Objects | Where-Object Chapter -CEQ $chapter)
        if ($rows.Count -eq 0) { continue }
        $node = & $add $tree ('{0} ({1})' -f $script:Labels["chapter.$chapter"], $rows.Count) "chapter:$chapter"
        foreach ($group in @($rows | Group-Object Type | Sort-Object Name)) { [void](& $add $node ('{0} ({1})' -f $group.Name, $group.Count) "type:$($group.Group[0].TypeKey)") }
    }
    $all.IsSelected = $true
}

function Update-IadGuiObjectList {
    $node = $script:Ui.ConfigurationTree.SelectedItem
    $tag = if ($null -ne $node) { [string]$node.Tag } else { '' }
    $rows = $script:State.Rows.Objects
    if ($tag.StartsWith('chapter:')) { $rows = @($rows | Where-Object Chapter -CEQ $tag.Substring(8)) } elseif ($tag.StartsWith('type:')) { $rows = @($rows | Where-Object TypeKey -CEQ $tag.Substring(5)) }
    $rows = @(Select-IadGuiRow -Row $rows -Search $script:Ui.ObjectSearch.Text -Property Name, Type, Platform)
    Set-IadGuiItem -Grid $script:Ui.ObjectsGrid -Items $rows
    $script:Ui.ObjectsText.Text = '{0} object(s)' -f $rows.Count
    if ($rows.Count -gt 0) { $script:Ui.ObjectsGrid.SelectedIndex = 0 }
    Show-IadGuiObject
}

function Show-IadGuiObject {
    $row = $script:Ui.ObjectsGrid.SelectedItem
    if ($null -eq $row) { $script:Ui.ObjectTitle.Text = 'No object selected'; $script:Ui.ObjectInfo.Text = ''; foreach ($name in 'SettingsGrid', 'AssignmentsGrid') { Set-IadGuiItem -Grid $script:Ui[$name] -Items $null }; return }
    $document = $row.Document
    $script:Ui.ObjectTitle.Text = $row.Name
    $linked = @($script:State.Rows.Recommendations | Where-Object { $_.Recommendation.typeKey -ceq $document.typeKey -and $_.Recommendation.objectId -ceq $document.id } | ForEach-Object { '{0} {1}' -f $_.Priority, $_.Rule })
    $script:Ui.ObjectInfo.Text = (@(
            $row.Type + $(if ($row.Platform) { ', ' + $row.Platform }); $(if (@($document.scopeTags).Count -gt 0) { 'Scope tags: ' + ($document.scopeTags -join ', ') }); $document.description
            $(if ($linked.Count -gt 0) { 'Recommendations: ' + ($linked -join ', ') })) | Where-Object { $_ }) -join "`n"
    Set-IadGuiItem -Grid $script:Ui.SettingsGrid -Items (Get-IadGuiSettingRow -Document $document -Labels $script:Labels)
    Set-IadGuiItem -Grid $script:Ui.AssignmentsGrid -Items (Get-IadGuiAssignmentRow -Document $document -Labels $script:Labels)
}

function Update-IadGuiFindingList {
    $selected = if ($null -ne $script:Ui.FindingsGrid.SelectedItem) { $script:Ui.FindingsGrid.SelectedItem.Rule } else { '' }
    $result = [string]$script:Ui.ResultCombo.SelectedItem
    $area = [string]$script:Ui.FindingAreaCombo.SelectedItem
    $rows = @($script:State.Rows.Findings | Where-Object { ($result -in '', 'All' -or ($result -ceq 'To handle' -and $_.ResultKey -notin 'Compliant', 'NotApplicable') -or $_.Result -ceq $result) -and ($area -in '', 'All' -or $_.Domain -ceq $area) })
    $rows = @(Select-IadGuiRow -Row $rows -Search $script:Ui.FindingSearch.Text -Property Rule, Title, Domain, Severity)
    $script:State.Filling = $true
    try {
        Set-IadGuiItem -Grid $script:Ui.FindingsGrid -Items $rows
        $keep = @($script:Ui.FindingsGrid.ItemsSource | Where-Object Rule -CEQ $selected)
        if ($keep.Count -gt 0) { $script:Ui.FindingsGrid.SelectedItem = $keep[0] } elseif ($rows.Count -gt 0) { $script:Ui.FindingsGrid.SelectedIndex = 0 }
        if ($null -ne $script:Ui.FindingsGrid.SelectedItem) { $script:Ui.FindingsGrid.ScrollIntoView($script:Ui.FindingsGrid.SelectedItem) }
    }
    finally { $script:State.Filling = $false }
    $counts = @($script:State.Rows.Findings | Group-Object Result -AsHashTable -AsString)
    $script:Ui.FindingsText.Text = '{0} shown. {1}' -f $rows.Count, (@(foreach ($name in $script:IadGuiResults.Values) { if ($counts.Count -gt 0 -and $counts[0] -and $counts[0].ContainsKey($name)) { '{0}: {1}' -f $name, @($counts[0][$name]).Count } }) -join ', ')
    Show-IadGuiFinding
}

function Show-IadGuiFinding {
    $row = $script:Ui.FindingsGrid.SelectedItem
    $script:Ui.FindingTitle.Text = $(if ($null -ne $row) { '{0} - {1}' -f $row.Rule, $row.Title } else { 'No finding selected' })
    $parts = @(if ($null -ne $row) {
            if ($row.Exception) { $entry = Get-IadException -DecisionSet $script:State.Opened.Decisions -RuleId $row.Rule; [pscustomobject]@{ Title = 'Accepted deviation'; Lines = @('Until {0}, by {1}: {2}' -f $entry.expiresOn, $entry.author, $entry.reason) } }
            Get-IadGuiFindingText -Row $row -Labels $script:Labels
        })
    Set-IadGuiDetail -Box $script:Ui.FindingDetail -Section $parts
    Update-IadGuiCommand
}

function Update-IadGuiRecommendationList {
    $grid = $script:Ui.RecommendationsGrid
    $selected = @($grid.SelectedItems | ForEach-Object Id)
    $priority = [string]$script:Ui.PriorityCombo.SelectedItem
    $kind = [string]$script:Ui.KindCombo.SelectedItem
    $decision = [string]$script:Ui.DecisionCombo.SelectedItem
    $rows = @($script:State.Rows.Recommendations | Where-Object { ($priority -in '', 'All' -or $_.Priority -ceq $priority) -and ($kind -in '', 'All' -or $_.Kind -ceq $kind) -and ($decision -in '', 'All' -or $_.Decision -ceq $decision) })
    $rows = @(Select-IadGuiRow -Row $rows -Search $script:Ui.RecommendationSearch.Text -Property Action, Object, Rule, Domain, Id)
    $script:State.Filling = $true
    try {
        Set-IadGuiItem -Grid $grid -Items $rows
        foreach ($row in @($grid.ItemsSource)) { if ($row.Id -cin $selected) { [void]$grid.SelectedItems.Add($row) } }
        if ($grid.SelectedItems.Count -eq 0 -and $rows.Count -gt 0) { $grid.SelectedIndex = 0 }
        if ($null -ne $grid.SelectedItem) { $grid.ScrollIntoView($grid.SelectedItem) }
    }
    finally { $script:State.Filling = $false }
    $all = @($script:State.Rows.Recommendations)
    $script:Ui.RecommendationsText.Text = '{0} of {1} shown. {2}. {3} quick win(s). Select several lines with Ctrl or Shift to decide once.' -f $rows.Count, $all.Count, (@('P1', 'P2', 'P3', 'P4' | ForEach-Object { $name = $_; '{0}: {1}' -f $name, @($all | Where-Object Priority -CEQ $name).Count }) -join ', '), @($all | Where-Object Kind -CEQ 'Quick win').Count
    Show-IadGuiRecommendation
}

function Show-IadGuiRecommendation {
    $grid = $script:Ui.RecommendationsGrid
    $count = $grid.SelectedItems.Count
    Set-IadGuiErrorText -Name DecideError
    if ($count -eq 1) {
        $row = $grid.SelectedItem
        $script:Ui.RecommendationTitle.Text = '{0} - {1}' -f $row.PriorityText, $row.Action
        $script:Ui.DecideText.Text = '{0} - {1}' -f $row.Action, $row.Object
        Set-IadGuiDetail -Box $script:Ui.RecommendationDetail -Section @(Get-IadGuiRecommendationText -Row $row -DecisionSet $script:State.Opened.Decisions -Document $script:State.Documents[$row.Recommendation.typeKey + '|' + $row.Recommendation.objectId] -Labels $script:Labels)
    }
    else {
        $script:Ui.RecommendationTitle.Text = $script:Ui.DecideText.Text = $(if ($count -eq 0) { 'No recommendation selected' } else { "$count recommendations selected" })
        Set-IadGuiDetail -Box $script:Ui.RecommendationDetail -Section @(if ($count -gt 1) { [pscustomobject]@{ Title = 'Selected'; Lines = @($grid.SelectedItems | Sort-Object Order | ForEach-Object { '{0}  {1} - {2}' -f $_.Priority, $_.Action, $_.Object }) } })
    }
    Update-IadGuiCommand
}

function Invoke-IadGuiChange {
    <#
    .SYNOPSIS
        Applies one change to a copy of the decisions, saves it, then shows it: what is on screen is
        always what is in the file.
    #>
    param([Parameter(Mandatory = $true)][string]$Title, [Parameter(Mandatory = $true)][ValidateSet('Decision', 'Priority', 'AddException', 'RemoveException', 'Answer')][string]$Kind, [Parameter(Mandatory = $true)][hashtable[]]$Change)
    Start-IadGuiJob -Title $Title -Arguments @($script:State.Opened, $script:State.Protection, $Kind, $Change) -Script {
        param($Opened, $Protection, $Kind, $Change)
        $copy = Copy-IadJsonValue -Value $Opened.Decisions
        foreach ($values in $Change) {
            switch ($Kind) {
                'Decision' { [void](Set-IadDecision -Assessment $Opened.Assessment -DecisionSet $copy @values) }
                'Priority' { Set-IadPriorityChoice -Assessment $Opened.Assessment -DecisionSet $copy @values }
                'AddException' { [void](Set-IadException -Assessment $Opened.Assessment -DecisionSet $copy @values) }
                'RemoveException' { Remove-IadException -DecisionSet $copy @values }
                'Answer' { [void](Set-IadAnswer -Assessment $Opened.Assessment -DecisionSet $copy @values) }
            }
        }
        # An answer changes the results: they are shown from a new copy of the assessment.
        $assessment = if ($Kind -eq 'Answer') { Get-IadAnsweredAssessment -Assessment $Opened.Assessment -DecisionSet $copy } else { $Opened.Assessment }
        [void](Save-IadAssessment -Assessment $assessment -DecisionSet $copy -Path $Opened.Path -Protection $(if ($Opened.Encrypted) { $Protection } else { $null }))
        Write-IadLog ('{0} saved for {1}. Nothing is applied to the tenant.' -f $Kind, (@($Change | ForEach-Object { if ($_.ContainsKey('RecommendationId') -and $_.RecommendationId) { $_.RecommendationId } elseif ($_.ContainsKey('QuestionId')) { $_.QuestionId } else { $_.RuleId } }) -join ', '))
        return [pscustomobject]@{ Assessment = $assessment; Decisions = $copy }
    } -OnSuccess { param($saved) $script:State.Opened.Assessment = $saved.Assessment; $script:State.Opened.Decisions = $saved.Decisions; Update-IadGuiDecisionView }
}

function New-IadGuiQuestionWindow {
    # One line for each question. Choice is the place of the answer in the list, -1 without an answer.
    $table = [Data.DataTable]::new()
    foreach ($name in 'Id', 'Text', 'Why', 'Product') { [void]$table.Columns.Add($name, [string]) }
    [void]$table.Columns.Add('Options', [object]); [void]$table.Columns.Add('Choice', [int])
    foreach ($item in @(Get-IadQuestion -Assessment $script:State.Opened.Assessment -DecisionSet $script:State.Opened.Decisions)) {
        $row = $table.NewRow()
        $row['Id'] = $item.Id; $row['Text'] = $item.Question.text.en; $row['Why'] = $item.Question.why.en; $row['Product'] = $(if ($null -ne $item.Answer) { $item.Answer.product } else { '' })
        $row['Options'] = [string[]]@($item.Question.options | ForEach-Object { $_.label.en })
        $row['Choice'] = $(if ($null -ne $item.Option) { [array]::IndexOf([string[]]@($item.Question.options.key), [string]$item.Option.key) } else { -1 })
        $table.Rows.Add($row)
    }
    $table.AcceptChanges()
    $window = New-IadGuiThemedWindow -Xaml $script:IadGuiQuestionXaml
    if ($script:Ui.Window.IsLoaded) { $window.Owner = $script:Ui.Window }
    $window.Icon = $script:Ui.Window.Icon
    $window.MaxHeight = [Math]::Min($window.MaxHeight, [Windows.SystemParameters]::WorkArea.Height)
    $window.FindName('AuthorInput').Text = $script:Ui.AuthorBox.Text
    $window.FindName('QuestionList').ItemsSource = $table.DefaultView
    $window.FindName('SaveButton').Add_Click({
            $missing = [string]::IsNullOrWhiteSpace($window.FindName('AuthorInput').Text)
            $window.FindName('ErrorLine').Text = 'Write who answers.'
            $window.FindName('ErrorLine').Visibility = $(if ($missing) { 'Visible' } else { 'Collapsed' })
            if (-not $missing) { $window.DialogResult = $true }
        }.GetNewClosure())
    return [pscustomobject]@{ Window = $window; Table = $table }
}

function Get-IadGuiQuestionChange {
    # Only the lines that have an answer and were changed.
    param([Parameter(Mandatory = $true)]$Dialog)
    $author = $Dialog.Window.FindName('AuthorInput').Text.Trim()
    $questions = @($script:State.Opened.Assessment.questions)
    foreach ($row in @($Dialog.Table.Rows)) {
        if ($row['Choice'] -lt 0 -or ($row['Choice'] -eq $row['Choice', [Data.DataRowVersion]::Original] -and $row['Product'] -ceq $row['Product', [Data.DataRowVersion]::Original])) { continue }
        $question = $questions | Where-Object id -CEQ $row['Id']
        @{ QuestionId = $row['Id']; Answer = [string]@($question.options)[$row['Choice']].key; Product = ([string]$row['Product']).Trim(); Author = $author }
    }
}

function Show-IadGuiQuestion {
    $dialog = New-IadGuiQuestionWindow
    if (-not $dialog.Window.ShowDialog()) { return }
    $changes = @(Get-IadGuiQuestionChange -Dialog $dialog)
    if ($changes.Count -gt 0) { Invoke-IadGuiChange -Title 'Save the answers' -Kind Answer -Change $changes }
}

function Invoke-IadGuiNewQuestion {
    # After an analysis, the questions without an answer are asked once.
    if (-not $SmokeTest -and @(Get-IadQuestion -Assessment $script:State.Opened.Assessment -DecisionSet $script:State.Opened.Decisions | Where-Object Open).Count -gt 0) { Show-IadGuiQuestion }
}

function Get-IadGuiWaitingCount {
    # Possible P1 and P2 recommendations that wait for the answer to a question.
    $set = $script:State.Opened.Decisions
    return @(Get-IadUnansweredRecommendation -Assessment $script:State.Opened.Assessment | Where-Object { $_.priority -in 'P1', 'P2' -and (Get-IadDecisionState -Recommendation $_ -DecisionSet $set) -in 'None', 'ToReview' }).Count
}

function Update-IadGuiQuestion {
    $questions = @(Get-IadQuestion -Assessment $script:State.Opened.Assessment -DecisionSet $script:State.Opened.Decisions)
    $open = @($questions | Where-Object Open).Count
    $script:Ui.QuestionsBar.Visibility = $(if ($questions.Count -gt 0) { 'Visible' } else { 'Collapsed' })
    $script:Ui.QuestionsText.Text = $(if ($open -gt 0) { "$open question(s) without an answer: Intune cannot say what other tools do." } else { 'Every question has an answer.' })
    $script:Ui.QuestionsText.FontWeight = $(if ($open -gt 0) { 'SemiBold' } else { 'Normal' })
}

function Invoke-IadGuiDecide {
    param([Parameter(Mandatory = $true)][ValidateSet('Accepted', 'Rejected', 'Deferred', 'Priority')][string]$Decision)
    $rows = @($script:Ui.RecommendationsGrid.SelectedItems)
    if ($rows.Count -eq 0) { return }
    $reason = $script:Ui.ReasonBox.Text.Trim()
    $author = $script:Ui.AuthorBox.Text.Trim()
    $due = $script:Ui.DueBox.Text.Trim()
    $priority = @('Calculated', 'P1', 'P2', 'P3', 'P4')[$script:Ui.NewPriorityCombo.SelectedIndex]
    $date = [datetime]::MinValue
    $problem = if (-not $author) { 'Write who decides.' }
    elseif (-not $reason -and ($Decision -in 'Rejected', 'Deferred' -or ($Decision -eq 'Priority' -and $priority -ne 'Calculated'))) { 'A reason is required.' }
    elseif ($Decision -ne 'Priority' -and $due -and -not [datetime]::TryParseExact($due, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$date)) { 'Write the due date as yyyy-MM-dd, for example 2027-03-31.' }
    else { '' }
    Set-IadGuiErrorText -Name DecideError -Text $problem
    if ($problem) { return }
    if ($Decision -eq 'Priority') { Invoke-IadGuiChange -Title 'Change the priority' -Kind Priority -Change @($rows | ForEach-Object { @{ RecommendationId = $_.Id; Priority = $priority; Reason = $reason; Author = $author } }); return }
    Invoke-IadGuiChange -Title 'Save the decision' -Kind Decision -Change @($rows | ForEach-Object { @{ RecommendationId = $_.Id; Decision = $Decision; Reason = $reason; Author = $author; Owner = $script:Ui.OwnerBox.Text.Trim(); DueDate = $due } })
    # The reason belongs to this decision; the names are often the same for the next one.
    $script:Ui.ReasonBox.Text = ''
}

function New-IadGuiExceptionWindow {
    param([Parameter(Mandatory = $true)][string]$Scope)
    $window = New-IadGuiThemedWindow -Xaml $script:IadGuiExceptionXaml
    if ($script:Ui.Window.IsLoaded) { $window.Owner = $script:Ui.Window }
    $window.Icon = $script:Ui.Window.Icon
    $window.FindName('ScopeText').Text = $Scope
    $window.FindName('AuthorInput').Text = $script:Ui.AuthorBox.Text
    $window.FindName('UntilInput').Text = (Get-Date).AddMonths(6).ToString('yyyy-MM-dd')
    $window.FindName('SaveButton').Add_Click({
            $date = [datetime]::MinValue
            $problem = if ([string]::IsNullOrWhiteSpace($window.FindName('ReasonInput').Text)) { 'A reason is required.' }
            elseif ([string]::IsNullOrWhiteSpace($window.FindName('AuthorInput').Text)) { 'Write who accepts the deviation.' }
            elseif (-not [datetime]::TryParseExact($window.FindName('UntilInput').Text.Trim(), 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$date)) { 'Write the last day as yyyy-MM-dd, for example 2027-06-30.' }
            elseif ($date -lt (Get-Date).Date) { 'This day is already passed.' }
            else { '' }
            $window.FindName('ErrorLine').Text = $problem
            $window.FindName('ErrorLine').Visibility = $(if ($problem) { 'Visible' } else { 'Collapsed' })
            if (-not $problem) { $window.DialogResult = $true }
        }.GetNewClosure())
    [void]$window.FindName('ReasonInput').Focus()
    return $window
}

function Add-IadGuiException {
    param([Parameter(Mandatory = $true)][string]$RuleId, [string]$RecommendationId = '', [Parameter(Mandatory = $true)][string]$Scope)
    $window = New-IadGuiExceptionWindow -Scope $Scope
    if ($SmokeTest) { $window.FindName('ReasonInput').Text = 'Smoke test' } elseif (-not $window.ShowDialog()) { return }
    Invoke-IadGuiChange -Title 'Save the exception' -Kind AddException -Change @(@{ RuleId = $RuleId; RecommendationId = $RecommendationId; Reason = $window.FindName('ReasonInput').Text.Trim(); Author = $window.FindName('AuthorInput').Text.Trim(); ExpiresOn = $window.FindName('UntilInput').Text.Trim() })
}

#endregion

#region Documents

function Get-IadGuiDocumentFolder { return (Join-Path $script:State.DataRoot ('Documents\' + $script:State.Opened.Assessment.assessmentId)) }

function Update-IadGuiDocumentList {
    $folder = Get-IadGuiDocumentFolder
    $files = @(if (Test-Path -LiteralPath $folder) { Get-ChildItem -LiteralPath $folder -File | Sort-Object Name })
    Set-IadGuiItem -Grid $script:Ui.DocumentsGrid -Items @($files | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Length = $_.Length; Size = '{0:n0} KB' -f [Math]::Ceiling($_.Length / 1KB); Date = $_.LastWriteTime.ToString('yyyy-MM-dd HH:mm'); Path = $_.FullName } })
    if ($files.Count -gt 0) { $script:Ui.DocumentsGrid.SelectedIndex = 0 }
    $aliases = @(Get-IadObjectPropertyOrDefault $script:State.Opened.Decisions 'aliases' @())
    Set-IadGuiItem -Grid $script:Ui.AliasesGrid -Items @($aliases | ForEach-Object { [pscustomobject]@{ Alias = $_.alias; Value = $_.value } })
    $script:Ui.AliasesText.Text = $(if ($aliases.Count -gt 0) { 'This list is saved with the assessment, never in a document. Do not share it.' } else { 'No alias yet: they are made when anonymized documents are written.' })
}

function Invoke-IadGuiExport {
    $kinds = [string[]]@(if ($script:Ui.AsIsCheck.IsChecked) { 'AsIs' }; if ($script:Ui.TargetCheck.IsChecked) { 'Target' }; if ($script:Ui.ChangesCheck.IsChecked) { 'Changes' })
    $draft = [bool]$script:Ui.DraftCheck.IsChecked
    $open = @($script:State.Rows.Recommendations | Where-Object { $_.Priority -in 'P1', 'P2' -and $_.DecisionKey -in 'None', 'ToReview' }).Count
    $problem = if ('Target' -in $kinds -and -not $draft -and $open -gt 0) { "$open recommendation(s) P1 or P2 have no decision. Decide, or choose Draft." } elseif ('Target' -in $kinds -and -not $draft -and (Get-IadGuiWaitingCount) -gt 0) { 'Questions without an answer can hide P1 or P2 recommendations. Answer them in the page Findings, or choose Draft.' } else { '' }
    Set-IadGuiErrorText -Name ExportError -Text $problem
    if ($problem) { return }
    Start-IadGuiJob -Title 'Write the documents' -Arguments @($script:State.Opened, $kinds, @('en', 'fr')[$script:Ui.LanguageCombo.SelectedIndex], $draft, $script:State.DataRoot, @('Summary', 'Standard', 'Full')[$script:Ui.DetailCombo.SelectedIndex], [bool]$script:Ui.AnonymizeCheck.IsChecked, [string[]]@($script:Ui.TermBox.Text -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }), $script:State.Protection) -Script {
        param($Opened, $Kind, $Language, $Draft, $DataRoot, $Detail, $Anonymize, $Term, $Protection)
        return , (Export-IadDocument -Opened $Opened -Kind $Kind -Language $Language -Draft:$Draft -DataRoot $DataRoot -Detail $Detail -Anonymize:$Anonymize -Term $Term -Protection $Protection)
    } -OnSuccess { Update-IadGuiDocumentList }
}

#endregion

#region Window

function Initialize-IadGuiWindow {
    $window = New-IadGuiThemedWindow -Xaml $script:IadGuiWindowXaml
    $script:Ui = @{ Window = $window }
    foreach ($match in [regex]::Matches($script:IadGuiWindowXaml, 'x:Name="([^"]+)"')) { $script:Ui[$match.Groups[1].Value] = $window.FindName($match.Groups[1].Value) }
    $u = $script:Ui
    foreach ($control in @($u.Values)) { if ($control -is [Windows.Controls.DataGrid]) { Initialize-IadGuiGrid -Grid $control } }
    foreach ($pair in @('FindingsGrid', 0), @('FindingsGrid', 1), @('RecommendationsGrid', 1), @('RecommendationsGrid', 2)) { $u[$pair[0]].Columns[$pair[1]].ElementStyle = $window.FindResource('StateText') }
    $window.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri](Join-Path $script:AppRoot 'Gui\WorkplaceCloudHub.ico'))
    $u.HeaderLogo.Source = [Windows.Media.Imaging.BitmapFrame]::Create([Uri](Join-Path $script:AppRoot 'Gui\WorkplaceCloudHub-lockup-WPF.png'))
    $area = [Windows.SystemParameters]::WorkArea
    $window.Width = [Math]::Max($window.MinWidth, [Math]::Min($window.Width, $area.Width))
    $window.Height = [Math]::Max($window.MinHeight, [Math]::Min($window.Height, $area.Height))
    if ($CaptureWidth) { $window.Width = $CaptureWidth }
    if ($CaptureHeight) { $window.Height = $CaptureHeight }

    $types = [Data.DataTable]::new()
    [void]$types.Columns.Add('Selected', [bool]); [void]$types.Columns.Add('Type', [string]); [void]$types.Columns.Add('Key', [string])
    foreach ($type in (Get-IadCatalog).types) { [void]$types.Rows.Add((-not $type.option), $type.displayName.en, $type.key) }
    $script:State.Types = $types
    $u.TypesGrid.ItemsSource = $types.DefaultView
    $u.TypesGrid.CanUserAddRows = $false; $u.TypesGrid.CanUserDeleteRows = $false
    $types.Add_RowChanged({ if (-not $script:State.Filling) { Update-IadGuiTypeCount } })
    Update-IadGuiTypeCount

    $script:State.Filling = $true
    Set-IadGuiCombo -Name CoverageCombo -Items 'All types', 'With objects', 'With a problem'
    Set-IadGuiCombo -Name ResultCombo -Items ([string[]](@('All', 'To handle') + @($script:IadGuiResults.Values)))
    Set-IadGuiCombo -Name FindingAreaCombo -Items 'All'
    Set-IadGuiCombo -Name PriorityCombo -Items 'All', 'P1', 'P2', 'P3', 'P4'
    Set-IadGuiCombo -Name KindCombo -Items 'All', 'Quick win', 'Project'
    Set-IadGuiCombo -Name DecisionCombo -Items ([string[]](@('All') + @($script:IadGuiDecisions.Values)))
    Set-IadGuiCombo -Name NewPriorityCombo -Items 'As calculated', 'P1', 'P2', 'P3', 'P4'
    Set-IadGuiCombo -Name LanguageCombo -Items 'English', 'French'
    Set-IadGuiCombo -Name DetailCombo -Items 'Summary: one line for each object', 'Standard: the settings', 'Full: with ids and technical names'
    $u.DetailCombo.SelectedIndex = 1
    foreach ($name in 'MainTabs', 'FindingTabs', 'RecommendationTabs', 'DocumentTabs') { $u[$name].SelectedIndex = 0 }
    $script:State.Filling = $false
    $u.AuthorBox.Text = $env:USERNAME
    $u.ScoreNote.Text = $script:Labels.scoreNote
    $u.DataRootText.Text = $script:State.DataRoot
    $notice = if ($Demo) { '' } else { @(Get-IadFolderNotice -Path $script:State.DataRoot) -join ' ' }
    $u.DataRootNotice.Text = $(if ($notice) { 'Attention: ' + ($notice -split ': ')[0] + '.' } else { '' })
    $u.DataRootNotice.Visibility = $(if ($notice) { 'Visible' } else { 'Collapsed' })
    if ($Demo) { $u.DemoBanner.Visibility = 'Visible' }
    Set-IadGuiPrevious
    Update-IadGuiProfileList
    Register-IadGuiEvent
    Update-IadGuiCommand
    return $window
}

function Update-IadGuiHeader {
    # A low window keeps its height for the tables.
    $compact = $script:Ui.Window.ActualHeight -lt 720
    $script:Ui.HeaderLogoFrame.Visibility = $script:Ui.HeaderSubtitle.Visibility = $(if ($compact) { 'Collapsed' } else { 'Visible' })
    $script:Ui.HeaderCard.Margin = $(if ($compact) { '12,8,12,6' } else { '12,12,12,8' })
    $script:Ui.HeaderCard.Padding = $(if ($compact) { '14,4' } else { '14,8' })
}

function Set-IadGuiSearchFocus {
    # Ctrl+F: the search field of the page.
    $box = switch ($script:Ui.MainTabs.SelectedItem.Name) { 'ConfigurationTab' { $script:Ui.ObjectSearch } 'FindingsTab' { $script:Ui.FindingSearch } 'RecommendationsTab' { $script:Ui.RecommendationSearch } default { $null } }
    if ($null -eq $box) { return $false }
    [void]$box.Focus(); $box.SelectAll()
    return $true
}

function Register-IadGuiEvent {
    $u = $script:Ui
    $clicks = @{
        OpenItemButton = { Open-IadGuiSource -Path $script:Ui.ItemsGrid.SelectedItem.Path }
        RefreshButton = { Update-IadGuiItemList; Update-IadGuiProfileList }
        KeepDecisionsButton = { Set-IadGuiPrevious -Item $script:Ui.ItemsGrid.SelectedItem }
        ClearPreviousButton = { Set-IadGuiPrevious }
        OpenFolderButton = {
            $dialog = [Microsoft.Win32.OpenFolderDialog]::new(); $dialog.Title = $(if ($script:CanOpenBackup) { 'Folder of a collection, of an assessment or of a backup' } else { 'Folder of a collection or of an assessment' })
            if ($dialog.ShowDialog($script:Ui.Window)) { Open-IadGuiSource -Path $dialog.FolderName }
        }
        OpenFileButton = {
            $dialog = [Microsoft.Win32.OpenFileDialog]::new(); $dialog.Title = 'Encrypted collection or assessment'; $dialog.Filter = $(if ($script:CanOpenBackup) { 'Encrypted file (*.iadenc, *.ibrenc)|*.iadenc;*.ibrenc' } else { 'Encrypted file (*.iadenc)|*.iadenc' })
            if ($dialog.ShowDialog($script:Ui.Window)) { Open-IadGuiSource -Path $dialog.FileName }
        }
        ImportProfilesButton = {
            $dialog = [Microsoft.Win32.OpenFileDialog]::new(); $dialog.Title = 'Configuration file that holds tenant profiles'; $dialog.Filter = 'Configuration (*.json)|*.json'
            if ($dialog.ShowDialog($script:Ui.Window)) {
                $copied = Import-IadTenantProfile -SourcePath $dialog.FileName
                Update-IadGuiProfileList
                [void](Show-IadGuiMessage -Text $(if ($copied.Count -gt 0) { 'Profiles copied: ' + ($copied -join ', ') } else { 'No new profile: a profile that already exists is not replaced.' }))
            }
        }
        AllTypesButton = { $script:State.Filling = $true; foreach ($row in $script:State.Types.Rows) { $row['Selected'] = $true }; $script:State.Filling = $false; Update-IadGuiTypeCount }
        NoTypesButton = { $script:State.Filling = $true; foreach ($row in $script:State.Types.Rows) { $row['Selected'] = $false }; $script:State.Filling = $false; Update-IadGuiTypeCount }
        CollectButton = { Invoke-IadGuiCollect }
        CancelJobButton = { if ($script:State.Job) { $script:State.Job.Stopped = $true; $script:Ui.CancelJobButton.IsEnabled = $false; $script:Ui.StatusText.Text = 'Stopping...'; [void]$script:State.Job.PowerShell.BeginStop($null, $null) } }
        ToggleLogButton = { Set-IadGuiLogVisible -Visible ($script:Ui.LogTextBox.Visibility -ne 'Visible') }
        OpenLogFolderButton = { Open-IadGuiPath -Path (Join-Path $script:State.DataRoot 'Logs') }
        QuestionsButton = { Show-IadGuiQuestion }
        AddExceptionButton = { $row = $script:Ui.FindingsGrid.SelectedItem; Add-IadGuiException -RuleId $row.Rule -Scope ('Whole rule {0}: {1}' -f $row.Rule, $row.Title) }
        ObjectExceptionButton = { $row = $script:Ui.RecommendationsGrid.SelectedItem; Add-IadGuiException -RuleId $row.Rule -RecommendationId $row.Id -Scope ('{0}, only for: {1}' -f $row.Action, $row.Object) }
        RemoveExceptionButton = { $row = $script:Ui.ExceptionsGrid.SelectedItem; Invoke-IadGuiChange -Title 'Remove the exception' -Kind RemoveException -Change @(@{ RuleId = $row.Rule; RecommendationId = $row.RecommendationId }) }
        FindingSourceButton = { Open-IadGuiPage -Url $script:Ui.FindingsGrid.SelectedItem.Definition.source.url }
        RecommendationSourceButton = { Open-IadGuiPage -Url $script:Ui.RecommendationsGrid.SelectedItem.Definition.source.url }
        AcceptButton = { Invoke-IadGuiDecide -Decision Accepted }
        RejectButton = { Invoke-IadGuiDecide -Decision Rejected }
        DeferButton = { Invoke-IadGuiDecide -Decision Deferred }
        SetPriorityButton = { Invoke-IadGuiDecide -Decision Priority }
        ExportButton = { Invoke-IadGuiExport }
        OpenDocumentButton = { Open-IadGuiPath -Path $script:Ui.DocumentsGrid.SelectedItem.Path }
        OpenDocumentFolderButton = { Open-IadGuiPath -Path (Get-IadGuiDocumentFolder) }
    }
    foreach ($name in $clicks.Keys) { $action = $clicks[$name]; $context = $name -replace 'Button$'; $u[$name].Add_Click({ Invoke-IadGuiGuarded -Context $context -ScriptBlock $action }.GetNewClosure()) }

    $u.ProfileCombo.Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IadGuiGuarded -Context 'Profile' -ScriptBlock { Update-IadGuiProfile; Update-IadGuiCommand } } })
    $u.EncryptionCombo.Add_SelectionChanged({ Invoke-IadGuiGuarded -Context 'Encryption' -ScriptBlock { Update-IadGuiEncryption } })
    $u.CoverageCombo.Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IadGuiGuarded -Context 'Filter' -ScriptBlock { Update-IadGuiCoverage } } })
    foreach ($name in 'ResultCombo', 'FindingAreaCombo') { $u[$name].Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IadGuiGuarded -Context 'Filter' -ScriptBlock { Update-IadGuiFindingList } } }) }
    foreach ($name in 'PriorityCombo', 'KindCombo', 'DecisionCombo') { $u[$name].Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IadGuiGuarded -Context 'Filter' -ScriptBlock { Update-IadGuiRecommendationList } } }) }
    foreach ($name in 'ItemsGrid', 'ExceptionsGrid', 'DocumentsGrid') { $u[$name].Add_SelectionChanged({ Update-IadGuiCommand }) }
    foreach ($name in 'AsIsCheck', 'TargetCheck', 'ChangesCheck') { $u[$name].Add_Click({ Update-IadGuiCommand }) }
    $u.AnonymizeCheck.Add_Click({ $script:Ui.AnonymizePanel.Visibility = $(if ($script:Ui.AnonymizeCheck.IsChecked) { 'Visible' } else { 'Collapsed' }) })
    $u.ConfigurationTree.Add_SelectedItemChanged({ Invoke-IadGuiGuarded -Context 'Menu' -ScriptBlock { Update-IadGuiObjectList } })
    $u.ObjectsGrid.Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IadGuiGuarded -Context 'Object' -ScriptBlock { Show-IadGuiObject } } })
    $u.FindingsGrid.Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IadGuiGuarded -Context 'Finding' -ScriptBlock { Show-IadGuiFinding } } })
    $u.RecommendationsGrid.Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IadGuiGuarded -Context 'Recommendation' -ScriptBlock { Show-IadGuiRecommendation } } })

    # A search starts when the typing stops.
    $script:State.Timer = [Windows.Threading.DispatcherTimer]::new()
    $script:State.Timer.Interval = [TimeSpan]::FromMilliseconds(250)
    $script:State.Timer.Add_Tick({ $script:State.Timer.Stop(); Invoke-IadGuiGuarded -Context 'Search' -ScriptBlock { Invoke-IadGuiSearch -Name $script:State.PendingSearch } })
    foreach ($name in 'ObjectSearch', 'FindingSearch', 'RecommendationSearch') { $u[$name].Add_TextChanged({ param($eventSource, $eventData) [void]$eventData; if (-not $script:State.Filling) { $script:State.PendingSearch = $eventSource.Name; $script:State.Timer.Stop(); $script:State.Timer.Start() } }) }

    # Double-click on a line, or Enter, opens it.
    $open = @{ ItemsGrid = { if (-not $script:State.Job -and $script:Ui.ItemsGrid.SelectedItem) { Open-IadGuiSource -Path $script:Ui.ItemsGrid.SelectedItem.Path } }; DocumentsGrid = { if ($script:Ui.DocumentsGrid.SelectedItem) { Open-IadGuiPath -Path $script:Ui.DocumentsGrid.SelectedItem.Path } } }
    foreach ($name in $open.Keys) {
        $action = $open[$name]
        $u[$name].Add_MouseDoubleClick({
                param($eventSource, $eventData)
                [void]$eventSource
                $element = $eventData.OriginalSource
                while ($element -is [Windows.Media.Visual] -and $element -isnot [Windows.Controls.DataGridRow] -and $element -isnot [Windows.Controls.DataGrid]) { $element = [Windows.Media.VisualTreeHelper]::GetParent($element) }
                if ($element -is [Windows.Controls.DataGridRow]) { Invoke-IadGuiGuarded -Context 'Open' -ScriptBlock $action }
            }.GetNewClosure())
        $u[$name].Add_PreviewKeyDown({ param($eventSource, $eventData) [void]$eventSource; if ($eventData.Key -eq 'Return') { $eventData.Handled = $true; Invoke-IadGuiGuarded -Context 'Open' -ScriptBlock $action } }.GetNewClosure())
    }
    foreach ($control in @($u.Values)) {
        if ($control -isnot [Windows.Controls.DataGrid] -or $control.Name -eq 'TypesGrid') { continue }
        $control.Add_Sorting({ param($eventSource, $eventData) $eventData.Handled = $true; $path = [string]$eventData.Column.SortMemberPath; if ($path) { Invoke-IadGuiGuarded -Context 'Sort' -ScriptBlock { param($grid, $name) Set-IadGuiSort -Grid $grid -Path $name } -Arguments @($eventSource, $path) } })
    }
    $u.Window.Add_SizeChanged({ Update-IadGuiHeader })
    $u.Window.Add_PreviewKeyDown({
            param($eventSource, $eventData)
            [void]$eventSource
            $focus = [Windows.Input.Keyboard]::FocusedElement
            if ($eventData.Key -eq 'F' -and [Windows.Input.Keyboard]::Modifiers -eq 'Control') { $eventData.Handled = Set-IadGuiSearchFocus }
            elseif ($eventData.Key -eq 'Escape' -and $focus -is [Windows.Controls.TextBox] -and $focus.Name -like '*Search' -and $focus.Text) { $focus.Text = ''; $eventData.Handled = $true }
            elseif ($eventData.Key -eq 'F5' -and $script:Ui.MainTabs.SelectedItem -eq $script:Ui.SourceTab -and -not $script:State.Job) { Invoke-IadGuiGuarded -Context 'Refresh' -ScriptBlock { Update-IadGuiItemList }; $eventData.Handled = $true }
        })
    $u.Window.Add_Closing({
            param($eventSource, $eventData)
            [void]$eventSource
            if ($script:State.Job -and -not $SmokeTest -and (Show-IadGuiMessage -Text ("'{0}' is still running. Close and stop it?" -f $script:State.Job.Title) -Icon Question -Buttons YesNo) -ne 'Yes') { $eventData.Cancel = $true }
        })
}

function Invoke-IadGuiSearch {
    param([AllowEmptyString()][string]$Name)
    if ($null -eq $script:State.Opened) { return }
    switch ($Name) { 'ObjectSearch' { Update-IadGuiObjectList } 'FindingSearch' { Update-IadGuiFindingList } 'RecommendationSearch' { Update-IadGuiRecommendationList } }
}

#endregion

#region Start

function Start-IadGui {
    if ($Demo) { $script:State.DemoRoot = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IAD-Demo-' + [guid]::NewGuid().ToString('N').Substring(0, 8)); $script:State.DataRoot = $script:State.DemoRoot }
    else { $script:State.DataRoot = if ($OutputPath) { $OutputPath } else { Get-IadDataRoot } }
    if ($ValidateOnly) { [void](Initialize-IadGuiWindow); Write-IadLog 'Window valid: it was built without being shown.'; return 0 }
    $script:State.DataRoot = Assert-IadOutputFolder -Path $script:State.DataRoot
    [void](Initialize-IadLog -Directory (Join-Path $script:State.DataRoot 'Logs') -BaseName 'SmartM365-IntuneAssessmentDesign-GUI')
    Write-IadOldFileNotice -DataRoot $script:State.DataRoot
    Set-IadLogSink -Sink { param($line, $level) [void]$level; $script:LogQueue.Enqueue($line) } -Console $false
    Write-IadLog ('{0} {1} - window{2} - READ ONLY, GET requests only' -f (Get-IadToolInfo).ToolName, (Get-IadToolInfo).ToolVersion, $(if ($Demo) { ', demonstration' } else { '' }))

    $splash = $null
    $splashFile = Join-Path $script:AppRoot 'Gui\SmartM365.GuiSplash.ps1'
    if (-not $SmokeTest -and (Test-Path -LiteralPath $splashFile -PathType Leaf)) { . $splashFile; $splash = Start-SmartM365GuiSplash -ProductName 'Intune Assessment & Design' -MinimumDurationMs 3000 }
    try { $window = Initialize-IadGuiWindow; Initialize-IadGuiWorker } finally { if ($null -ne $splash) { Close-SmartM365GuiSplash -Splash $splash } }
    if ($SmokeTest) { Initialize-IadGuiSmokeTest }
    if ($Demo) {
        Start-IadGuiJob -Title 'Prepare the fictitious tenants' -Arguments @($script:AppRoot, $script:State.DataRoot) -Script {
            param($AppRoot, $DataRoot)
            foreach ($name in 'Fabrikam', 'Contoso') { [void](New-IadCollection -Source (Read-IadJsonFile -Path (Join-Path $AppRoot "Demo\${name}Source.json")) -Path (Join-Path $DataRoot "Collections\$name")) }
        } -OnSuccess { Update-IadGuiItemList }
    }
    else { Update-IadGuiItemList }

    $timer = [Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(120)
    $timer.Add_Tick({ Update-IadGuiLog; Update-IadGuiProgress; Complete-IadGuiJob; if ($SmokeTest) { Invoke-IadGuiSmokeTick } })
    $window.Dispatcher.Add_UnhandledException({ param($eventSource, $eventData) [void]$eventSource; $eventData.Handled = $true; Write-IadGuiError ('Unexpected error: ' + $eventData.Exception.Message) })
    $timer.Start()
    [void]$window.ShowDialog()
    $timer.Stop()
    if (-not $SmokeTest) { return 0 }
    $failed = $script:State.Smoke.Failed -or $script:State.ErrorCount -gt 0 -or $script:State.Smoke.Index -lt $script:State.Smoke.Steps.Count
    if ($failed) { Write-Error ('Automatic test failed at step {0}: {1}' -f $script:State.Smoke.Index, $script:State.LastError) -ErrorAction Continue; return 1 }
    Write-Output ('Automatic test passed: {0} steps.' -f $script:State.Smoke.Steps.Count) | Out-Host
    return 0
}

$exitCode = 0
try { $exitCode = Start-IadGui }
catch {
    $exitCode = 1
    $message = $_.Exception.Message
    try { Write-IadLog $message -Level ERROR; Write-IadLog $_.ScriptStackTrace -Level ERROR -FileOnly } catch { Write-Verbose 'Log unavailable.' }
    if ($ValidateOnly -or $SmokeTest) { Write-Error ($message + "`n" + $_.ScriptStackTrace) -ErrorAction Continue } else { try { [void][Windows.MessageBox]::Show($message, $script:Title, 'OK', 'Error') } catch { Write-Verbose 'Message box unavailable.' } }
}
finally {
    Stop-IadGuiWorker
    # Only the folder that this process created for its fictitious tenants.
    if ($script:State.DemoRoot -and [IO.Directory]::Exists($script:State.DemoRoot)) { try { [IO.Directory]::Delete($script:State.DemoRoot, $true) } catch { Write-Verbose 'Demonstration folder not removed.' } }
}
exit $exitCode

#endregion

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCC68Y0NYqpjJkx6
# ZfttDSnw11T52ZDbRDFgGj5qQA6nsKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEICXoOjxN8Ex2pviBsNJl/ll31LtJEju23rvgOvQ3MRLIMA0GCSqG
# SIb3DQEBAQUABIIBgGvv7tqpXuScEjcyTHmjn31cW9AgJAfEm25cc9G8h4XMqZ9W
# SYkioCtrSXoy4D9XNksZM7N8OlBRKl4lPpU88fKFicb1EWIwDIjkFr5k64SCnnXX
# wh6O2HBDXBIvGWuBXnw5kC9dgsOQjuOW6/oKQFYCar8ZTea35afd15LcrracZZYm
# izDA+Qp8mHhDvf1eozdDYdfS35nIljSwR8aQ7a3+WW0bQNj0Xwexb793/kwciqgA
# At4Vt6GUHQZbwATSuxf++guxC+qouLeot10h5x1bQSebzq+y84yU06nop6/U2hXv
# FokapGQM+5CMZPR71V/wKKDgRPTW8fv/Sde6RpL7g1f2ewDtnGr8WtiYMB4m2s3V
# wUGy9MFuiN6U97I78i/u1/6WbQagih5bu0YVvezl5z3YzTSzbSSmR2iqxBGFVGX6
# WNJC0oODfCdHBSegHLAu5ApKsIKSXDuuAg2Qi4O/vmsQgKhDmHRnmcr61E8LHdd1
# gmcyjW6aI8Tmu0RQpqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxOTI5
# MDFaMC8GCSqGSIb3DQEJBDEiBCAlH3iNi7M9OPPfL1iIqtJ5r1/UQ4M3gx8X62bz
# S+C1pjANBgkqhkiG9w0BAQEFAASCAgCDtWF58/dvQ0mLlR5xM34M9ZQbZnjPjKXz
# yo7t4m81gfInbsc0P3mP+qJQYn57gWXaMsDOiNH/RpOWZNOhdest7OZK+P4JYsIK
# ZGUmAlOSmcmrTR0koG39LFdaLrdmDmB5yaaaN/+IZr/hx87JaIzxTA7claeN8lvx
# 6/Qg0xvyTGmEPUNqdV81h753C/WAiNg7irEeWlBJppYFk0z3E8VyaX6vkWs+Ki0I
# Emiq6MgoQpih6j+4LMJd5rXutWlSIh9lLXpluhPrd+2XjZV7mqUmocdNGONgtrNo
# DpOYt/JSRUuepJnz4AIq6b8/5W/IDyXVSxFQwqW1OlHmC//4LbQKOAjorzxoYmRY
# kAAHa0r2VtW4QZQOJOgBbpoEpXQn0cTaBju+sYx0ZoUzNzd17FjM5zDkok7oblz3
# MTkqNPVaBcdmSMhOR+9JRjbgeVFXQgvS0Zl69+IkRtxk/BEbXGrcZx6nm/WhIft8
# bE1whwInUja7TuKyTP35hNXwskl4To3Txb3kVu5ep3jT3FbXO0Q+ctPJ/YVQbB+7
# sj+wFX2motXM4eOL4J6Gsar4NgXM7gISkIHMUoUXKnGifDPBvF5JnYPmHyzmYiH8
# l2NoQyWziI1AhxGKp1uiVAacEQYp8oKAwJ6May1LKv+AN3tXMmwXmTzQe0n6HbHI
# Zfuq8C4dGw==
# SIG # End signature block
