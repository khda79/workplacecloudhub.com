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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCn/oJcaALB3oTQ
# X9Ms8HLEaj4ZnYqmtL/LbjNDBl3476CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIHG5c0vc8dgEcAgL1vxzdH2q+n11OInQLZdX0tr8B/ELMA0GCSqG
# SIb3DQEBAQUABIIBgKu2IR0viY4aJYrO0XJg722EuFxFhEQ5SRK3ROTLeEYsJbec
# RsNrJoDFQqg+TxXLfxPUmyKG9OvX4EjCz+WddkjHVWlQhNJO+1qtwyn/F0kaBkOT
# IF1k4stuY7yiYrflHvUS0Y0Sxkyu/QwfRMR7N3H6OCYtKMl256adUBuDyGGH5XMc
# hliYsyBCHML10ZgjxlCWiAb+31569cyvo4u3vD21S3J6RmiQhBB4cjaK9ickGCj9
# 1+l6sk+SZA58PvVIUdgKLU5XVaqcQKXOZzIlb1NqGsFkbBBkJ4FbJkF5YLXQgpRn
# Cu4mXZEgBUD9XUEE3CWJ01sABAkIDj+/ZpYtMeqVeFyyu+Rn5ce9rA019B206YW8
# lnpD/lvnF71upxU9UK3UkC8AGfRLQXU9r80Wf0motQkXXVxaDHXIvoX6U7caDfTK
# GFdHodMrfAkjgzAZhNSNF9WgrNO4BnvbS2VXFBL+gK93EgpF4oMupGLnN4QRV4io
# QWrRZc8b32aC/Ld5JaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTNaMC8GCSqGSIb3DQEJBDEiBCB+x43Jc+lQ+whlUVRqxV7mzP9nzug5OnVdIpds
# ohCDyDANBgkqhkiG9w0BAQEFAASCAgBpva13Ny+LoB64UlG7AXp18YVlaIb8Js0J
# zB9QGdTomgjzWZ3Y5Ls1RI1cCuAUPYRibmWHjkLuypHUE8zskpPC1L5m8Pk80H/P
# zrqKP+kSVMFolI1EX0EH2EAoc+wEREaND3Z3XBylH0srzSPkQquuNlYxcP2Qz5bv
# 8PuL37MhV3PcPsqFbhHLCjjFI5HUGu3U5cvq3sAeyfWEW6h9Tu5d6/sTWmLug0on
# ZQV7eu6Gl65pk2XV5qVUnheuMpsH0HnbYQLyaqbZddhLy2inJPeVWlk1cIP+3Gpq
# 83h8IlSdSkK7U1mCaN77yZv1BeS7qhRp9B0MO8uT4gbc7zC4BkZ0sS0mb9Za0Pwa
# KrwsIJEVotUJklPGSASphOtNdp51GYJjCOpGyq6kfV2baxekCuvGLKKQztFVH7ve
# 46/rJ8EptFLFBMWyJYO2atdO5fnxobUiHz+LA2tYJ93iPrFIDtBFOdj6onahO90b
# dFi6kt4Qka8RiAcAcmHiIeCDHJNom0J3bk8CXHvrrMcc+Z2+d1VtisZMqvMwT67A
# xCJIFq2aeZsbZ/FqrDrlnF8BrR1xu8bL2/3ElOfvj0G7wH79Af0wTX5Inlwofp8F
# +/3rNahIem6IUMxGkmksP4fWF//f2q/kAvE68hhxC2FMZ3uwVb1IndtSv/xIqY7q
# +9xqd7QPYA==
# SIG # End signature block
