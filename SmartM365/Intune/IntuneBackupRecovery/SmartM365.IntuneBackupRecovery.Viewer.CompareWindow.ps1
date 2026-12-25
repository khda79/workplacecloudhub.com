#Requires -Version 7.5
<#
.SYNOPSIS
    Page of the viewer that compares two backups.

.DESCRIPTION
    Dot-sourced by the viewer after Viewer.Compare.ps1. Uses the window and the state of the viewer.
    Offline and read only like the rest of the viewer: the only thing it can write is a report, in a
    folder chosen by the user and never inside a backup.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

function Get-IbrViewerCompareLabel {
    param([Parameter(Mandatory = $true)]$Backup)
    $name = if ($Backup.TenantName) { $Backup.TenantName } else { $Backup.TenantId }
    return '{0} UTC - {1} - {2} object(s){3} - {4}' -f $Backup.Created, $name, $Backup.Objects, $(if ($Backup.Encrypted) { ', encrypted' } else { '' }), $Backup.Name
}

function Set-IbrViewerCompareChoice {
    <#
    .SYNOPSIS
        Backups offered for a comparison: the ones of the list, and the files chosen by the user.
    #>
    param([AllowEmptyCollection()][object[]]$Choice = @(), [int]$First = -1, [int]$Second = -1)
    $script:State.CompareChoices = $Choice
    $labels = [string[]]@($Choice | ForEach-Object Label)
    $script:State.Filling = $true
    try {
        foreach ($pair in @('FirstBackupCombo', $First), @('SecondBackupCombo', $Second)) { $script:Ui[$pair[0]].ItemsSource = $labels; $script:Ui[$pair[0]].SelectedIndex = $pair[1] }
    }
    finally { $script:State.Filling = $false }
    Update-IbrViewerCompareReady
}

function Update-IbrViewerCompareReady {
    $u = $script:Ui
    $first = $u.FirstBackupCombo.SelectedIndex
    $second = $u.SecondBackupCombo.SelectedIndex
    $u.RunCompareButton.IsEnabled = $first -ge 0 -and $second -ge 0 -and $first -ne $second -and -not $script:State.Job
    $u.SwapBackupsButton.IsEnabled = $first -ge 0 -and $second -ge 0 -and -not $script:State.Job
    $u.CompareHintText.Text = $(if ($script:State.CompareChoices.Count -lt 2) { 'Two backups are needed. Choose another folder on the previous page, or add a file.' } elseif ($first -ge 0 -and $first -eq $second) { 'Choose two different backups.' } else { 'Added and Removed are read from the first backup to the second one: put the older one first.' })
}

function Show-IbrViewerCompareSetup {
    <#
    .SYNOPSIS
        Choice of the two backups. By default: the one selected in the list and the previous one of
        the same tenant.
    #>
    $rows = @($script:Ui.BackupsGrid.ItemsSource | Where-Object { $null -ne $_ -and $_.Status -notin 'Interrupted', 'Unreadable' } | Sort-Object CreatedUtc -Descending -Stable)
    $choices = @($rows | ForEach-Object { [pscustomobject]@{ Path = [string]$_.Path; Label = (Get-IbrViewerCompareLabel -Backup $_); TenantId = [string]$_.TenantId } })
    $selected = $script:Ui.BackupsGrid.SelectedItem
    $second = -1; $first = -1
    if ($choices.Count) {
        $second = 0
        if ($null -ne $selected) { for ($index = 0; $index -lt $choices.Count; $index++) { if ($choices[$index].Path -eq [string]$selected.Path) { $second = $index } } }
        for ($index = $second + 1; $index -lt $choices.Count; $index++) { if ($choices[$index].TenantId -eq $choices[$second].TenantId) { $first = $index; break } }
        # The oldest one was selected: it goes first, and the next one second.
        if ($first -lt 0) { for ($index = $second - 1; $index -ge 0; $index--) { if ($choices[$index].TenantId -eq $choices[$second].TenantId) { $first = $second; $second = $index; break } } }
        if ($first -lt 0 -and $choices.Count -gt 1) { $first = $(if ($second -eq 0) { 1 } else { 0 }) }
    }
    Set-IbrViewerCompareChoice -Choice $choices -First $first -Second $second
    $script:Ui.CompareSetup.Visibility = 'Visible'
    $script:Ui.CompareResult.Visibility = 'Collapsed'
    Show-IbrViewerPage -Name Compare
}

function Add-IbrViewerCompareFile {
    <#
    .SYNOPSIS
        Adds a backup that is not in the list and selects it on one side.
    #>
    param([Parameter(Mandatory = $true)][ValidateSet('First', 'Second')][string]$Side, [Parameter(Mandatory = $true)][string]$Path)
    [void](Get-IbrViewerProtectionKind -Path $Path)
    $choices = @($script:State.CompareChoices)
    $place = -1
    for ($index = 0; $index -lt $choices.Count; $index++) { if ($choices[$index].Path -eq $Path) { $place = $index } }
    if ($place -lt 0) { $choices += [pscustomobject]@{ Path = $Path; Label = $Path; TenantId = '' }; $place = $choices.Count - 1 }
    $selected = @{ First = $script:Ui.FirstBackupCombo.SelectedIndex; Second = $script:Ui.SecondBackupCombo.SelectedIndex }
    $selected[$Side] = $place
    Set-IbrViewerCompareChoice -Choice $choices -First $selected.First -Second $selected.Second
}

function Switch-IbrViewerCompareSide {
    Set-IbrViewerCompareChoice -Choice $script:State.CompareChoices -First $script:Ui.SecondBackupCombo.SelectedIndex -Second $script:Ui.FirstBackupCombo.SelectedIndex
}

function Clear-IbrViewerComparison {
    $script:State.Comparison = $null
    $script:State.CompareNode = $null
    $script:State.Sorts.Remove('CompareGrid')
    $script:Ui.CompareTree.Items.Clear()
    $script:Ui.CompareGrid.ItemsSource = $null
    Clear-IbrViewerCompareSheet
    $script:Ui.CompareResult.Visibility = 'Collapsed'
    $script:Ui.CompareSetup.Visibility = 'Visible'
}

function Start-IbrViewerComparison {
    <#
    .SYNOPSIS
        Asks the passwords that are needed, then opens and compares the two backups in the background.
    #>
    if ($script:State.Job) { return }
    $choices = $script:State.CompareChoices
    $paths = @($choices[$script:Ui.FirstBackupCombo.SelectedIndex].Path, $choices[$script:Ui.SecondBackupCombo.SelectedIndex].Path)
    $passwords = @($null, $null)
    for ($side = 0; $side -lt 2; $side++) {
        if ((Get-IbrViewerProtectionKind -Path $paths[$side]) -ne 'Password') { continue }
        $passwords[$side] = Read-IbrViewerPassword -Path $paths[$side]
        if ($null -eq $passwords[$side]) {
            if ($passwords[0]) { $passwords[0].Dispose() }
            $script:Ui.StatusText.Text = 'Comparison canceled'
            return
        }
    }
    # The previous comparison is dropped before two more backups are read.
    Clear-IbrViewerComparison
    [void](Start-IbrViewerJob -Title 'Compare backups' -Arguments @($paths[0], $paths[1], $passwords[0], $passwords[1]) -Script {
            param($First, $Second, [Security.SecureString]$FirstPassword, [Security.SecureString]$SecondPassword)
            Open-IbrViewerComparison -FirstPath $First -SecondPath $Second -Catalog $IbrViewerCatalog -FirstPassword $FirstPassword -SecondPassword $SecondPassword
        } -OnSuccess { param($Output) Show-IbrViewerComparison -Comparison $Output[$Output.Count - 1] })
}

function Show-IbrViewerComparison {
    param([Parameter(Mandatory = $true)]$Comparison)
    $script:State.Comparison = $Comparison
    $u = $script:Ui
    $u.CompareTitleText.Text = '{0}   ->   {1}' -f $Comparison.First.Title, $Comparison.Second.Title
    $u.CompareTitleText.ToolTip = "First: {0}`nSecond: {1}" -f $Comparison.First.Path, $Comparison.Second.Path
    $u.CompareFirstColumn.Header = 'First: ' + (Format-IbrViewerTime -Time $Comparison.First.Backup.CreatedUtc)
    $u.CompareSecondColumn.Header = 'Second: ' + (Format-IbrViewerTime -Time $Comparison.Second.Backup.CreatedUtc)
    $summary = $Comparison.Summary
    foreach ($pill in @('ChangedPill', 'changed', $summary.Changed, 'PillWarning'), @('AddedPill', 'added', $summary.OnlyInDifference, 'PillSuccess'), @('RemovedPill', 'removed', $summary.OnlyInReference, 'PillDanger'), @('NotComparedPill', 'not compared', $summary.NotCompared, 'PillDanger')) {
        Set-IbrViewerPill -Name $pill[0] -Text $(if ([int]$pill[2]) { '{0} {1}' -f $pill[2], $pill[1] } else { '' }) -Style $pill[3]
    }
    Set-IbrViewerPill -Name SamePill -Text ('{0} the same' -f $summary.Same)
    $u.CompareNotes.Visibility = $(if ($Comparison.Notes.Count) { 'Visible' } else { 'Collapsed' })
    $u.CompareNotesText.Text = $Comparison.Notes -join "`n"

    $different = @($Comparison.Rows | Where-Object Different)
    $u.CompareTree.Items.Clear()
    $all = New-IbrViewerMenuItem -Text 'All types' -Count $different.Count -Unit 'difference(s)' -Tag @{ Kind = 'Objects'; Title = 'All types'; Menu = ''; SubMenu = '' }
    [void]$u.CompareTree.Items.Add($all)
    foreach ($menu in @(New-IbrViewerMenuTree -Row $different)) {
        $item = New-IbrViewerMenuItem -Text $menu.Name -Count $menu.Count -Unit 'difference(s)' -Tag @{ Kind = 'Objects'; Title = $menu.Name; Menu = $menu.Name; SubMenu = '' }
        $item.IsExpanded = $menu.Count -gt 0
        foreach ($child in $menu.Children) { [void]$item.Items.Add((New-IbrViewerMenuItem -Text $child.Name -Count $child.Count -Unit 'difference(s)' -Tag @{ Kind = 'Objects'; Title = '{0} > {1}' -f $menu.Name, $child.Name; Menu = $child.Menu; SubMenu = $child.SubMenu })) }
        [void]$u.CompareTree.Items.Add($item)
    }
    $u.CompareSetup.Visibility = 'Collapsed'
    $u.CompareResult.Visibility = 'Visible'
    Show-IbrViewerPage -Name Compare
    $script:State.Filling = $true
    try { $u.CompareShowCombo.SelectedIndex = 0; $u.CompareSearchBox.Text = '' } finally { $script:State.Filling = $false }
    $all.IsSelected = $true
}

function Show-IbrViewerCompareNode {
    $item = $script:Ui.CompareTree.SelectedItem
    if ($null -eq $item -or $null -eq $script:State.Comparison) { return }
    $script:State.CompareNode = $item.Tag
    $script:Ui.CompareListTitleText.Text = $item.Tag.Title
    Update-IbrViewerCompareList
}

function Update-IbrViewerCompareList {
    if ($script:State.CompareTimer) { $script:State.CompareTimer.Stop() }
    $node = $script:State.CompareNode
    if ($null -eq $script:State.Comparison -or $null -eq $node) { return }
    $u = $script:Ui
    $rows = @(Select-IbrViewerCompareRow -Row $script:State.Comparison.Rows -Menu $node.Menu -SubMenu $node.SubMenu -Text $u.CompareSearchBox.Text -Show ([string]$u.CompareShowCombo.SelectedItem))
    $selected = $u.CompareGrid.SelectedItem
    $script:State.Filling = $true
    try { Set-IbrViewerItems -Grid $u.CompareGrid -Items $rows; $u.CompareGrid.SelectedItem = $(if ($null -ne $selected -and $rows -contains $selected) { $selected } elseif ($rows.Count) { $u.CompareGrid.Items[0] } else { $null }) }
    finally { $script:State.Filling = $false }
    $u.CompareCountText.Text = '{0} object(s)' -f $rows.Count
    $u.CompareEmptyText.Visibility = $(if ($rows.Count) { 'Collapsed' } else { 'Visible' })
    Show-IbrViewerCompareSheet
}

function Clear-IbrViewerCompareSheet {
    $u = $script:Ui
    $script:State.CompareIndex = -1
    $u.CompareSheetTitleText.Text = 'No object selected'
    foreach ($name in 'ComparePropertiesGrid', 'CompareAssignmentsGrid') { $u[$name].ItemsSource = $null }
    foreach ($name in 'CompareMessageText', 'CompareAssignmentsEmptyText', 'CompareValues', 'CompareContentWarning') { $u[$name].Visibility = 'Collapsed' }
    $u.CompareTabs.IsEnabled = $false
    $script:State.Filling = $true
    try { $u.CompareContentCheck.IsChecked = $false } finally { $script:State.Filling = $false }
    $u.CompareContentCheck.IsEnabled = $false
}

function Show-IbrViewerCompareSheet {
    <#
    .SYNOPSIS
        Differences of the selected object. Scripts and custom values are hidden again for each object.
    #>
    param([switch]$Keep)
    $u = $script:Ui
    $row = $u.CompareGrid.SelectedItem
    if ($null -eq $row) { Clear-IbrViewerCompareSheet; return }
    if (-not $Keep) { Clear-IbrViewerCompareSheet }
    $show = [bool]$u.CompareContentCheck.IsChecked
    $sheet = Get-IbrViewerCompareDetail -Comparison $script:State.Comparison -Index $row.Index -ShowContent:$show -All:([bool]$u.CompareAllCheck.IsChecked)
    $script:State.CompareIndex = $row.Index
    $u.CompareSheetTitleText.Text = '{0} ({1})' -f $row.Name, $row.State.ToLowerInvariant()
    $u.CompareTabs.IsEnabled = $true
    $u.CompareContentCheck.IsEnabled = $row.State -in 'Changed', 'Added', 'Removed'
    $u.CompareContentWarning.Visibility = $(if ($show) { 'Visible' } else { 'Collapsed' })
    Set-IbrViewerItems -Grid $u.ComparePropertiesGrid -Items $sheet.Properties
    $u.CompareMessageText.Text = $(if ($sheet.Message) { $sheet.Message } else { 'No difference in the properties.' })
    $u.CompareMessageText.Visibility = $(if ($sheet.Properties.Count) { 'Collapsed' } else { 'Visible' })
    Set-IbrViewerItems -Grid $u.CompareAssignmentsGrid -Items $sheet.Assignments
    $u.CompareAssignmentsEmptyText.Visibility = $(if ($sheet.Assignments.Count) { 'Collapsed' } else { 'Visible' })
    $changed = @($sheet.Assignments | Where-Object State -In 'Changed', 'Added', 'Removed').Count
    $u.CompareAssignmentsTab.Header = $(if ($changed) { 'Assignments ({0} different)' -f $changed } else { 'Assignments' })
    Show-IbrViewerCompareValue
}

function Show-IbrViewerCompareValue {
    # A long value does not fit in its line: both are shown in full below the table.
    $row = $script:Ui.ComparePropertiesGrid.SelectedItem
    $long = $null -ne $row -and (@($row.First, $row.Second) | Where-Object { $_.Length -gt 60 -or $_.Contains("`n") })
    $script:Ui.CompareFirstBox.Text = $(if ($long) { $row.First } else { '' })
    $script:Ui.CompareSecondBox.Text = $(if ($long) { $row.Second } else { '' })
    $script:Ui.CompareValues.Visibility = $(if ($long) { 'Visible' } else { 'Collapsed' })
}

function Save-IbrViewerComparison {
    param([Parameter(Mandatory = $true)][string]$Folder)
    $report = Save-IbrViewerCompareReport -Comparison $script:State.Comparison -Folder $Folder
    Write-IbrLog ('Comparison report written: {0}' -f $report.Html)
    $script:Ui.StatusText.Text = 'Report written: ' + $report.Html
    return $report
}

function Register-IbrViewerCompareHandler {
    $u = $script:Ui
    $u.CompareBackupsButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Compare' -ScriptBlock { Show-IbrViewerCompareSetup } })
    $u.CompareBackButton.Add_Click({ Show-IbrViewerPage -Name Backups })
    $u.ChangeCompareButton.Add_Click({ $script:Ui.CompareResult.Visibility = 'Collapsed'; $script:Ui.CompareSetup.Visibility = 'Visible'; Update-IbrViewerCompareReady })
    $u.SwapBackupsButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Swap' -ScriptBlock { Switch-IbrViewerCompareSide } })
    $u.RunCompareButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Compare backups' -ScriptBlock { Start-IbrViewerComparison } })
    foreach ($name in 'FirstBackupCombo', 'SecondBackupCombo') { $u[$name].Add_SelectionChanged({ if (-not $script:State.Filling) { Update-IbrViewerCompareReady } }) }
    foreach ($side in 'First', 'Second') {
        $u[$side + 'FileButton'].Add_Click({
                Invoke-IbrViewerGuarded -Context 'Add a file' -Arguments @($side) -ScriptBlock {
                    param($place)
                    $dialog = [Microsoft.Win32.OpenFileDialog]::new()
                    $dialog.Title = 'Add an encrypted backup, or the manifest of a backup folder'
                    $dialog.Filter = 'Backup (*.ibrenc, manifest.json)|*.ibrenc;manifest.json'
                    if ($dialog.ShowDialog($script:Ui.Window)) { Add-IbrViewerCompareFile -Side $place -Path $(if ($dialog.FileName -like '*manifest.json') { Split-Path -Path $dialog.FileName -Parent } else { $dialog.FileName }) }
                }
            }.GetNewClosure())
    }
    $u.CompareTree.Add_SelectedItemChanged({ Invoke-IbrViewerGuarded -Context 'Menu' -ScriptBlock { Show-IbrViewerCompareNode } })
    $script:State.CompareTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:State.CompareTimer.Interval = [TimeSpan]::FromMilliseconds(250)
    $script:State.CompareTimer.Add_Tick({ Invoke-IbrViewerGuarded -Context 'Search' -ScriptBlock { Update-IbrViewerCompareList } })
    $u.CompareSearchBox.Add_TextChanged({ if (-not $script:State.Filling) { $script:State.CompareTimer.Stop(); $script:State.CompareTimer.Start() } })
    $u.CompareShowCombo.Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IbrViewerGuarded -Context 'Filter' -ScriptBlock { Update-IbrViewerCompareList } } })
    $u.CompareGrid.Add_SelectionChanged({ if (-not $script:State.Filling) { Invoke-IbrViewerGuarded -Context 'Object' -ScriptBlock { Show-IbrViewerCompareSheet } } })
    $u.ComparePropertiesGrid.Add_SelectionChanged({ Invoke-IbrViewerGuarded -Context 'Property' -ScriptBlock { Show-IbrViewerCompareValue } })
    foreach ($name in 'CompareContentCheck', 'CompareAllCheck') {
        foreach ($action in 'Checked', 'Unchecked') { $u[$name]."Add_$action"({ if (-not $script:State.Filling -and $script:State.CompareIndex -ge 0) { Invoke-IbrViewerGuarded -Context 'Show' -ScriptBlock { Show-IbrViewerCompareSheet -Keep } } }) }
    }
    $u.SaveReportButton.Add_Click({ Invoke-IbrViewerGuarded -Context 'Save report' -ScriptBlock {
                $dialog = [Microsoft.Win32.OpenFolderDialog]::new()
                $dialog.Title = 'Folder for the report (names and property paths, no value)'
                if (-not $dialog.ShowDialog($script:Ui.Window)) { return }
                try { $report = Save-IbrViewerComparison -Folder $dialog.FolderName }
                catch { [void](Show-IbrViewerMessage -Text ("The report was not written.`n`n{0}" -f $_.Exception.Message) -Icon Warning); return }
                if ((Show-IbrViewerMessage -Text ("Report written. Open it?`n`n{0}" -f $report.Html) -Icon Question -Buttons YesNo) -eq 'Yes') { Start-Process -FilePath $report.Html }
            } })
}
