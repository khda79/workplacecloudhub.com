#Requires -Version 7.5
<#
.SYNOPSIS
    Runs the viewer window on fictional backups and writes what was observed as JSON. Started in its
    own STA process by SmartM365-IntuneBackupRecovery-ViewerWindow.Tests.ps1, never by hand.

.VERSION
    0.4.0
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$AppFolder,
    [Parameter(Mandatory = $true)][string]$Backups,
    [Parameter(Mandatory = $true)][string]$ResultPath,
    [Parameter(Mandatory = $true)][string]$DemoText,
    [string]$ConfigPath = '',
    [string]$CaptureFolder = '',
    [int]$CaptureWidth = 0,
    [int]$CaptureHeight = 0,
    [int]$CaptureScale = 100
)

# The whole script but its last lines, which show the window and wait for the user.
$text = [IO.File]::ReadAllText((Join-Path $AppFolder 'SmartM365-IntuneBackupRecovery-Viewer.ps1'))
$text = $text.Substring(0, $text.IndexOf('$exitCode = 0')).Replace('$script:AppRoot = $PSScriptRoot', '$script:AppRoot = $AppFolder')
$text = $text.Substring($text.IndexOf('Set-StrictMode'))
$Demo = $false; $ValidateOnly = $false; $SmokeTest = $true
. ([scriptblock]::Create($text))

$seen = [ordered]@{}
function Wait-TestJob {
    $end = [datetime]::UtcNow.AddSeconds(60)
    while ($script:State.Job -and [datetime]::UtcNow -lt $end) { Start-Sleep -Milliseconds 30; Update-IbrViewerLogPanel; Complete-IbrViewerJob }
    if ($script:State.Job) { throw 'An operation did not end.' }
}
function Send-TestKey([Windows.UIElement]$Target, [string]$Key) {
    $keyEvent = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, [Windows.PresentationSource]::FromVisual($script:Ui.Window), 0, [Windows.Input.Key]$Key)
    $keyEvent.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
    $Target.RaiseEvent($keyEvent)
}
function Select-TestObject([string]$Name) { (Find-IbrViewerMenuItem -Menu '').IsSelected = $true; $script:Ui.SearchBox.Text = ''; Update-IbrViewerObjectList; $script:Ui.ObjectsGrid.SelectedItem = @($script:Ui.ObjectsGrid.Items | Where-Object Name -EQ $Name)[0] }
function Get-TestTempFolder { @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Directory -Filter 'SmartM365-IBR-Open-*') }

$script:State.Catalog = Initialize-IbrViewerEngine -AppRoot $script:AppRoot
$script:State.BackupRoot = $Backups
$script:State.LogFolder = Join-Path (Split-Path -Path $ResultPath -Parent) 'logs'
[void](Initialize-IbrLog -Directory $script:State.LogFolder -BaseName 'SmartM365-IntuneBackupRecovery-Viewer')
Set-IbrLogSink -Sink { param($line, $level) [void]$level; $script:LogQueue.Enqueue($line) } -Console $false
$script:State.Smoke = @{ Password = $DemoText }
$u = $null
try {
    $window = Initialize-IbrViewerWindow
    $u = $script:Ui
    Initialize-IbrViewerWorker
    $window.ShowActivated = $false; $window.WindowStartupLocation = 'Manual'; $window.Left = -20000
    $window.Show()

    Update-IbrViewerBackupList; Wait-TestJob
    $seen.Listed = $u.BackupsGrid.Items.Count
    $archive = [string]$u.BackupsGrid.Items[0].Path
    $folder = [string]$u.BackupsGrid.Items[1].Path

    # Enter on a backup opens it.
    Send-TestKey $u.BackupsGrid 'Return'; Wait-TestJob
    $seen.EnterOpened = $script:State.Backup.Path -eq $archive
    $seen.MenuEntries = @($u.MenuTree.Items | ForEach-Object { $_.Tag.Kind + ':' + $(if ($_.Tag.Kind -eq 'Objects') { $_.Tag.Title }) }) -join '|'

    # A canceled password keeps the opened backup.
    $readPassword = ${function:Read-IbrViewerPassword}
    ${function:Read-IbrViewerPassword} = { return $null }
    Open-IbrViewerSelection -Path $archive
    $seen.CancelKept = $null -ne $script:State.Backup -and $null -eq $script:State.Job -and $u.StatusText.Text -eq 'Opening canceled'
    ${function:Read-IbrViewerPassword} = $readPassword

    # Sort, filters and search.
    (Find-IbrViewerMenuItem -Menu '').IsSelected = $true
    Set-IbrViewerSort -Grid $u.ObjectsGrid -Path 'Name'
    $names = @($u.ObjectsGrid.Items | ForEach-Object Name)
    $seen.Ascending = ($names -join '|') -eq (@($names | Sort-Object -Stable) -join '|')
    Set-IbrViewerSort -Grid $u.ObjectsGrid -Path 'Name'
    $seen.Descending = $u.ObjectsGrid.Items[0].Name -eq $names[-1] -and [string]$u.ObjectsGrid.Columns[0].SortDirection -eq 'Descending'
    $u.ShowCombo.SelectedItem = 'With missing secrets'
    $seen.MissingSecrets = $u.ObjectsGrid.Items.Count
    $u.ShowCombo.SelectedItem = 'All objects'
    $u.TypeCombo.SelectedItem = 'Remediations'
    $seen.TypeFilter = @($u.ObjectsGrid.Items | ForEach-Object TypeKey | Sort-Object -Unique) -join ','
    $u.TypeCombo.SelectedIndex = 0
    $u.SearchBox.Text = 'dc000001'; Update-IbrViewerObjectList
    $seen.SearchById = @($u.ObjectsGrid.Items | ForEach-Object Name) -join ','

    # Tab reaches every control once: a table is one stop, whatever its number of cells.
    $u.SearchBox.Text = ''; Update-IbrViewerObjectList
    $window.UpdateLayout()
    $window.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
    [void]$window.MoveFocus([Windows.Input.TraversalRequest]::new('First'))
    $stops = [Collections.Generic.List[string]]::new()
    $first = [Windows.Input.Keyboard]::FocusedElement
    for ($step = 0; $step -lt 40; $step++) {
        $focused = [Windows.Input.Keyboard]::FocusedElement
        if ($null -eq $focused -or ($step -and [object]::ReferenceEquals($focused, $first))) { break }
        $stops.Add($(if ($focused.Name) { $focused.Name } else { $focused.GetType().Name }))
        if (-not (Move-IbrGuiGridFocus -Element $focused -Back $false)) { [void]$focused.MoveFocus([Windows.Input.TraversalRequest]::new('Next')) }
    }
    $seen.TabStops = $stops -join ' '

    # The content is hidden again for the next object.
    Select-TestObject 'Contoso set wallpaper'
    Select-IbrViewerSmokeTab 'Properties'
    $seen.ScriptHidden = -not @($u.PropertiesGrid.Items | Where-Object Value -Match 'Write-Output').Count
    $u.ShowContentCheck.IsChecked = $true
    $seen.ScriptShown = [bool]@($u.PropertiesGrid.Items | Where-Object Value -Match 'Write-Output').Count
    $seen.ContentWarning = [string]$u.ContentWarning.Visibility
    Select-TestObject 'Contoso clear temp'
    $seen.HiddenAgain = -not $u.ShowContentCheck.IsChecked -and [string]$u.ContentWarning.Visibility -eq 'Collapsed'

    # From an object to its scope tag, then back through "Used by".
    Select-TestObject 'Contoso OMA custom'
    Select-IbrViewerSmokeTab 'References'
    $u.ReferencesGrid.SelectedItem = @($u.ReferencesGrid.Items | Where-Object Name -EQ 'Contoso-Paris')[0]
    $seen.GoToEnabled = $u.GoToObjectButton.IsEnabled
    Send-TestKey $u.ReferencesGrid 'Return'
    $seen.ReferenceOpened = $u.SheetTitleText.Text
    $seen.UsedBy = [bool]@($u.ReferencesGrid.Items | Where-Object { $_.Direction -eq 'Used by' -and $_.Name -eq 'Contoso OMA custom' }).Count

    # Every tab of every object, content shown: no error and no secret value.
    $texts = [Text.StringBuilder]::new()
    $before = $script:State.ErrorCount
    Select-TestObject 'Contoso OMA custom'
    $seen.SheetCount = $u.ObjectsGrid.Items.Count
    foreach ($item in @($u.ObjectsGrid.Items)) {
        $u.ObjectsGrid.SelectedItem = $item
        $u.ShowContentCheck.IsChecked = $true
        foreach ($tab in 'Overview', 'Properties', 'Assignments', 'ScopeTags', 'References', 'Json') { Select-IbrViewerSmokeTab $tab }
        [void]$texts.AppendLine($u.JsonBox.Text)
        foreach ($name in 'SheetOverviewGrid', 'PropertiesGrid') { foreach ($line in $u[$name].Items) { [void]$texts.AppendLine($line.Value) } }
    }
    $seen.SheetErrors = $script:State.ErrorCount - $before
    $seen.SheetTextLength = $texts.Length
    $seen.SecretShown = $texts.ToString() -match 'FakeOmaSecret'

    # The opened backup is dropped before the next one is read. A backup folder opens directly.
    Set-IbrViewerBackupRoot -Path $folder
    $seen.DroppedFirst = $null -eq $script:State.Backup -and $null -eq $u.ObjectsGrid.ItemsSource -and $u.JsonBox.Text -eq '' -and $null -ne $script:State.Job
    Wait-TestJob
    $seen.FolderOpened = $script:State.Backup.Path -eq $folder
    $seen.RootKept = $script:State.BackupRoot -eq $Backups

    # Error cases: the window stays on the list and says why.
    $bad = Join-Path (Split-Path -Path $ResultPath -Parent) 'not-an-archive.ibrenc'
    [IO.File]::WriteAllText($bad, 'not an archive')
    $before = $script:State.ErrorCount
    Open-IbrViewerSelection -Path $bad; Wait-TestJob
    $seen.BadFileError = $script:State.ErrorCount -gt $before
    $empty = Join-Path (Split-Path -Path $ResultPath -Parent) 'empty'
    [void][IO.Directory]::CreateDirectory($empty)
    Set-IbrViewerBackupRoot -Path $empty; Wait-TestJob
    $seen.EmptyText = [string]$u.BackupsEmptyText.Visibility

    # Leftover folder: kept on No, removed on Yes.
    $left = Join-Path ([IO.Path]::GetTempPath()) 'SmartM365-IBR-Open-0123456789abcdef0123456789abcdef'
    [void][IO.Directory]::CreateDirectory($left)
    [IO.File]::WriteAllText((Join-Path $left 'a.json'), 'fictional')
    $old = [datetime]::UtcNow.AddDays(-3)
    [IO.Directory]::SetCreationTimeUtc($left, $old); [IO.Directory]::SetLastWriteTimeUtc($left, $old)
    Update-IbrViewerLeftoverBanner
    $seen.Banner = [string]$u.LeftoverBanner.Visibility
    Remove-IbrViewerLeftover
    $seen.KeptOnNo = Test-Path -LiteralPath $left
    $showMessage = ${function:Show-IbrViewerMessage}
    ${function:Show-IbrViewerMessage} = { return 'Yes' }
    Remove-IbrViewerLeftover
    ${function:Show-IbrViewerMessage} = $showMessage
    $seen.RemovedOnYes = -not (Test-Path -LiteralPath $left) -and [string]$u.LeftoverBanner.Visibility -eq 'Collapsed'

    # Closing while an archive is being opened leaves no decrypted folder.
    Open-IbrViewerSelection -Path $archive
    $end = [datetime]::UtcNow.AddSeconds(30)
    while (-not @(Get-TestTempFolder).Count -and -not $script:State.Job.Handle.IsCompleted -and [datetime]::UtcNow -lt $end) { Start-Sleep -Milliseconds 2 }
    $seen.StoppedWhileOpen = @(Get-TestTempFolder).Count -eq 1
    Stop-IbrViewerWorker
    $seen.NothingLeft = @(Get-TestTempFolder).Count -eq 0
    $window.Close()
}
catch { $seen.Failure = $_.Exception.Message + ' ' + $_.ScriptStackTrace }
finally { Stop-IbrViewerWorker }
$seen.LastError = $script:State.LastError
[IO.File]::WriteAllText($ResultPath, ($seen | ConvertTo-Json))
