#Requires -Version 7.5
<#
.SYNOPSIS
    Runs the viewer window on fictional backups and writes what was observed as JSON. Started in its
    own STA process by SmartM365-IntuneBackupRecovery-ViewerWindow.Tests.ps1, never by hand.

.VERSION
    1.1.0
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
$text = [IO.File]::ReadAllText((Join-Path $AppFolder 'UI\SmartM365-IntuneBackupRecovery-Viewer.ps1'))
$text = $text.Substring(0, $text.IndexOf('$exitCode = 0')).Replace('$script:AppRoot = Split-Path -Path $PSScriptRoot -Parent', '$script:AppRoot = $AppFolder')
$text = $text.Substring($text.IndexOf('Set-StrictMode'))
$Demo = $false; $Compare = $false; $ValidateOnly = $false; $SmokeTest = $true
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

function Get-TestTabStop([string]$Name) {
    $window.UpdateLayout()
    $window.Dispatcher.Invoke([action] {}, 'ApplicationIdle')
    foreach ($back in $false, $true) {
        [void]$window.MoveFocus([Windows.Input.TraversalRequest]::new($(if ($back) { 'Last' } else { 'First' })))
        $stops = [Collections.Generic.List[string]]::new()
        $first = [Windows.Input.Keyboard]::FocusedElement
        for ($step = 0; $step -lt 40; $step++) {
            $focused = [Windows.Input.Keyboard]::FocusedElement
            if ($null -eq $focused -or ($step -and [object]::ReferenceEquals($focused, $first))) { break }
            $stops.Add($(if ($focused.Name) { $focused.Name } else { $focused.GetType().Name }))
            if (-not (Move-IbrGuiGridFocus -Element $focused -Back $back)) { [void]$focused.MoveFocus([Windows.Input.TraversalRequest]::new($(if ($back) { 'Previous' } else { 'Next' }))) }
        }
        if ($back) { $stops.Reverse() }
        $seen[$(if ($back) { $Name + 'Back' } else { $Name })] = $stops -join ' '
    }
}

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
    Get-TestTabStop 'TabStops'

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

    # Comparison of the two last backups.
    $before = $script:State.ErrorCount
    Show-IbrViewerPage -Name Backups
    $u.BackupsGrid.SelectedIndex = 0
    Show-IbrViewerCompareSetup
    $seen.CompareProposed = '{0},{1}' -f $u.FirstBackupCombo.SelectedIndex, $u.SecondBackupCombo.SelectedIndex
    Switch-IbrViewerCompareSide
    $seen.CompareSwapped = '{0},{1}' -f $u.FirstBackupCombo.SelectedIndex, $u.SecondBackupCombo.SelectedIndex
    Switch-IbrViewerCompareSide
    $u.FirstBackupCombo.SelectedIndex = 0
    $seen.CompareSameRefused = -not $u.RunCompareButton.IsEnabled
    $u.FirstBackupCombo.SelectedIndex = 1
    ${function:Read-IbrViewerPassword} = { return $null }
    Start-IbrViewerComparison
    $seen.CompareCanceled = $null -eq $script:State.Job -and $u.StatusText.Text -eq 'Comparison canceled' -and $u.FirstBackupCombo.SelectedIndex -eq 1
    ${function:Read-IbrViewerPassword} = $readPassword
    Start-IbrViewerComparison; Wait-TestJob
    $seen.CompareStates = @($u.CompareGrid.Items | ForEach-Object State | Sort-Object -Unique) -join ','
    Get-TestTabStop 'CompareTabStops'
    $texts = [Text.StringBuilder]::new()
    $hiddenAgain = $true
    $u.CompareAllCheck.IsChecked = $true
    foreach ($item in @($u.CompareGrid.Items)) {
        $u.CompareGrid.SelectedItem = $item
        $hiddenAgain = $hiddenAgain -and -not $u.CompareContentCheck.IsChecked
        $u.CompareContentCheck.IsChecked = $true
        foreach ($line in $u.ComparePropertiesGrid.Items) { $u.ComparePropertiesGrid.SelectedItem = $line; [void]$texts.AppendLine($line.First + $line.Second + $u.CompareFirstBox.Text + $u.CompareSecondBox.Text) }
    }
    $seen.CompareHiddenAgain = $hiddenAgain
    $seen.CompareTextLength = $texts.Length
    $seen.CompareSecretShown = $texts.ToString() -match 'FakeOmaSecret'
    $u.CompareShowCombo.SelectedItem = 'All objects'
    $seen.CompareAll = $u.CompareGrid.Items.Count
    $seen.CompareErrors = $script:State.ErrorCount - $before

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

    # Closing while a very large archive is being opened (the only one extracted to a folder) leaves no decrypted folder.
    $setLimit = [powershell]::Create()
    $setLimit.Runspace = $script:State.Worker
    [void]$setLimit.AddScript('& (Get-Module SmartM365.IntuneBackupRecovery.Protection) { $script:IbrArchiveMemoryLimit = 0 }').Invoke()
    $setLimit.Dispose()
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCPqfOTTWwS86PB
# Z+1Rliw6MLONdCvlwkVKBF5aemd+A6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIL/ZAV2r6iY+vsJ4ET1IJGNJm1bw15hOH/GsZsQh+qV2MA0GCSqG
# SIb3DQEBAQUABIIBgCozRyfbq3D4SpqSWKp2NMxNHwY55FQEkwfrY5ib9UFPsLUl
# gY2+PSC1Fd2cijd5qoGjAnUYny4wbqLOEB/XCdsD1pZhqUKNQm9699Ce2jfaTFMk
# vOxQolNBfyI3Z8kxNvLA4rxQFlp0T6rvjDTXCU5DSadGY0pZmrPdkar+QrmxMvrT
# naJulcyFhVrbDVwe+n/X99aosXxiVFqSn4W3/cE6tJIkbld/XemWPzykjfsTojyY
# 7pFf7mLk41dtr9XgWvxQhV/HQgB9TXyJ4vtB1XuJX+WHI8lv56XW6S/QI5bsrrM5
# zZDLDUrsNsn1Y/42Y9psRoLjYvxvWagzC5kMMqsCMYdEqWKxyu4u4MeIdWtLgp8g
# 2NTFq1xSm20ktjPdWApdKRCmLoSF3at5Qir4jT8yrqiMQ5HPhphqS3LhWiGb901c
# uC8ZuAsW6BTGJO8OoKBlj6qWp+8Uk1FoVzw5x893NyMygxzk/bDQ7Mtjlf7FCJEr
# 7uk0ZAQ6ujBm0wM7YqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzdaMC8GCSqGSIb3DQEJBDEiBCCjrSwI36WGZT1hlbp9tzqEHxDGuiHudrrDu+Nd
# 4zUhSjANBgkqhkiG9w0BAQEFAASCAgChiqimgUoZidVBcMsDTIh1jnJhybGzCu7R
# NhdccbSiZ/wlI9WH6H/5e2RuauaxGJaifbmNd3Va6aBYhpQjMLM7qi4Y/MusuQK+
# mRrOpwCPWjzqMPvcOQK5+Dv6SHak8G1dJ5Ck/+6hytQMmUfTZMHjZssww4vsq7bX
# BBAVBTO+lb6GGXbONeBOfyszEeQeK5D59aAbBjf1pU/hIHH6Cel07AjkQWh+pkUu
# kMo8jqbbNxGvYP0cdSQkOG0FywV4UEzGNcmRbrY7uCFeUmgZrIo4X05u8wkzrhRl
# jvfR8zpMPJEGjv5ryEsDjYykaZ0P928f4Q06PL5rNW9m6NeMBTgq35taQe4OrJgb
# +IbTgli+9fNkD9gmRkANVvys91R8m8lts/qIvwe0XR7ahrBrW2mSNrIbFgw7ZlYh
# +TNkKOwcqsCQJvQw8REDLaWl/jp1MrzR3VE0t4F066J4dwTy9jfCO1uaW1zWEfnV
# 08xTxx3C7hZYDniIgMy7sgqWjaiFaOD5hhu3vI7GNm54UQI66zXTB9BZ+tam+zJj
# xiZEqsTADs6TBdtl6gt6s3xD86dmxzTfAw96WPwBAtLC/RzDqa6nBmyV76fcPIgH
# uI3qOp/rC2eRJ5DveBN25Y7Zm2pVYqXeqY3iloX57qQ919H1yxmfQK++k16R7IGc
# ukBBzVIvcA==
# SIG # End signature block
