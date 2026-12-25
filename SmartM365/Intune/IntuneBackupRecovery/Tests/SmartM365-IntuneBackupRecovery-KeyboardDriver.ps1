#Requires -Version 7.5
<#
.SYNOPSIS
    Goes through the home window or the backup and restore window with Tab, then with Shift+Tab, and
    writes the controls that were reached as JSON. Started in its own STA process by
    SmartM365-IntuneBackupRecovery-GuiWindow.Tests.ps1, never by hand. No connection, no operation.

.VERSION
    1.0.0
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$AppFolder,
    [Parameter(Mandatory = $true)][ValidateSet('Home', 'GUI')][string]$Name,
    [Parameter(Mandatory = $true)][string]$ConfigPath,
    [Parameter(Mandatory = $true)][string]$ResultPath
)

# The whole script but its last lines, which show the window and wait for the user.
$text = [IO.File]::ReadAllText((Join-Path $AppFolder "SmartM365-IntuneBackupRecovery-$Name.ps1"))
$text = $text.Substring(0, $text.IndexOf($(if ($Name -eq 'Home') { 'try { Start-IbrHome }' } else { '$exitCode = 0' }))).Replace('$script:AppRoot = $PSScriptRoot', '$script:AppRoot = $AppFolder')
$text = $text.Substring($text.IndexOf('Set-StrictMode'))
$Tenant = ''; $Demo = $true; $ValidateOnly = $false; $SmokeTest = $true; $CaptureFolder = ''; $CaptureWidth = 1280; $CaptureHeight = 672; $CaptureScale = 100
. ([scriptblock]::Create($text))

function Get-TestTabStop([Windows.Window]$Window, [bool]$Back) {
    $Window.UpdateLayout()
    $Window.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
    [void]$Window.MoveFocus([Windows.Input.TraversalRequest]::new($(if ($Back) { 'Last' } else { 'First' })))
    $first = [Windows.Input.Keyboard]::FocusedElement
    $stops = for ($step = 0; $step -lt 60; $step++) {
        $focused = [Windows.Input.Keyboard]::FocusedElement
        if ($null -eq $focused -or ($step -and [object]::ReferenceEquals($focused, $first))) { break }
        if ($focused -is [Windows.Controls.TabItem]) { 'Tab:' + $focused.Header } elseif ($focused.Name) { $focused.Name } else { $focused.GetType().Name }
        if (-not (Move-IbrGuiGridFocus -Element $focused -Back $Back)) { [void]$focused.MoveFocus([Windows.Input.TraversalRequest]::new($(if ($Back) { 'Previous' } else { 'Next' }))) }
    }
    if ($Back) { $stops = @($stops); [array]::Reverse($stops) }
    return ($stops -join ' ')
}

$seen = [ordered]@{ Failure = '' }
try {
    if ($Name -eq 'Home') { $window = Initialize-IbrHomeWindow }
    else {
        $script:State.Config = Import-IbrConfiguration -ConfigPath $ConfigPath -TemplatePath (Join-Path $AppFolder 'SmartM365-IntuneBackupRecovery.config.json.template')
        . (Join-Path $AppFolder 'SmartM365.IntuneBackupRecovery.Demo.ps1')
        $script:State.Config.Tenants = Get-IbrDemoConfigTenant
        $script:State.DemoRoot = Split-Path -Path $ResultPath -Parent
        $script:State.Catalog = Import-IbrCatalog -Path (Join-Path $AppFolder 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
        $window = Initialize-IbrGuiWindow
    }
    $window.ShowActivated = $false; $window.WindowStartupLocation = 'Manual'; $window.Left = -20000
    $window.Show()
    if ($Name -eq 'Home') { $seen.Home = @((Get-TestTabStop $window $false), (Get-TestTabStop $window $true)) }
    else {
        # Empty lines: a table without a line is not a stop.
        foreach ($gridName in 'BackupsGrid', 'ExplorerGrid', 'PlanGrid', 'RunsGrid', 'RollbackGrid') {
            $table = [Data.DataTable]::new()
            foreach ($column in $window.FindName($gridName).Columns) { [void]$table.Columns.Add($column.Binding.Path.Path, $(if ($column -is [Windows.Controls.DataGridCheckBoxColumn]) { [bool] } else { [string] })) }
            foreach ($line in 1..3) { [void]$table.Rows.Add($table.NewRow()) }
            $window.FindName($gridName).ItemsSource = $table.DefaultView
        }
        $tabs = $window.FindName('MainTabs')
        foreach ($tab in $tabs.Items) { $tabs.SelectedItem = $tab; $seen[[string]$tab.Header] = @((Get-TestTabStop $window $false), (Get-TestTabStop $window $true)) }
    }
}
catch { $seen.Failure = $_.Exception.Message + $_.ScriptStackTrace }
[IO.File]::WriteAllText($ResultPath, ($seen | ConvertTo-Json))
[Environment]::Exit(0)
