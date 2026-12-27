#Requires -Version 7.5
<#
.SYNOPSIS
    Automatic test of the window, on the fictitious tenants only.

.DESCRIPTION
    Dot-sourced by the window. Each step runs when the window is free. The last steps compare the result
    of the window with the one of the command line.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

function Assert-IadGuiSmoke { param([bool]$Condition, [string]$Text) if (-not $Condition) { throw "Automatic test: $Text" } }

function Invoke-IadGuiSmokeClick { param([Parameter(Mandatory = $true)][string]$Name) Assert-IadGuiSmoke $script:Ui[$Name].IsEnabled "$Name cannot be used"; $script:Ui[$Name].RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }

function Save-IadGuiCapture {
    # Picture of the window: fictitious data only.
    param([Parameter(Mandatory = $true)][string]$Name, [AllowNull()]$Window = $null)
    if (-not $CaptureFolder) { return }
    [void][IO.Directory]::CreateDirectory($CaptureFolder)
    $script:Ui.Window.UpdateLayout()
    $script:Ui.Window.Dispatcher.Invoke([action] {}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
    $visual = $(if ($null -ne $Window) { $Window } else { $script:Ui.Window }).Content
    $bitmap = [Windows.Media.Imaging.RenderTargetBitmap]::new([int][Math]::Ceiling(($visual.ActualWidth + $visual.Margin.Left + $visual.Margin.Right) * $CaptureScale / 100), [int][Math]::Ceiling(($visual.ActualHeight + $visual.Margin.Top + $visual.Margin.Bottom) * $CaptureScale / 100), (0.96 * $CaptureScale), (0.96 * $CaptureScale), [Windows.Media.PixelFormats]::Pbgra32)
    $bitmap.Render($visual)
    $encoder = [Windows.Media.Imaging.PngBitmapEncoder]::new()
    $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
    $stream = [IO.File]::Create((Join-Path $CaptureFolder ($Name + '.png')))
    try { $encoder.Save($stream) } finally { $stream.Dispose() }
}

function Select-IadGuiSmokeItem { param([string]$Name) $script:Ui.ItemsGrid.SelectedItem = @($script:Ui.ItemsGrid.ItemsSource | Where-Object { $_.Name -like $Name })[0] }
function Get-IadGuiSmokeText { param([string]$Name) $document = $script:Ui[$Name].Document; return [Windows.Documents.TextRange]::new($document.ContentStart, $document.ContentEnd).Text }

function Initialize-IadGuiSmokeTest {
    $script:State.SmokePassword = [Security.SecureString]::new()
    foreach ($letter in [guid]::NewGuid().ToString().ToCharArray()) { $script:State.SmokePassword.AppendChar($letter) }
    $steps = @(
        {
            Assert-IadGuiSmoke (@($script:Ui.ItemsGrid.ItemsSource).Count -eq 2) 'two fictitious collections are expected'
            Assert-IadGuiSmoke (-not $script:Ui.CollectButton.IsEnabled) 'no tenant can be read in the demonstration'
            Assert-IadGuiSmoke (-not $script:Ui.FindingsTab.IsEnabled) 'no page before an assessment is opened'
            Invoke-IadGuiSmokeClick NoTypesButton; Assert-IadGuiSmoke ($script:Ui.TypesText.Text.StartsWith('0 of ')) 'None clears the types'
            Invoke-IadGuiSmokeClick AllTypesButton; Assert-IadGuiSmoke ($script:Ui.TypesText.Text.StartsWith("$($script:State.Types.Rows.Count) of ")) 'All selects the types'
            Save-IadGuiCapture '1-Source'
            Select-IadGuiSmokeItem 'Fabrikam'; Invoke-IadGuiSmokeClick OpenItemButton
        }
        {
            Assert-IadGuiSmoke ($script:Ui.TenantText.Text -like 'Fabrikam*') 'Fabrikam is open'
            $progress = $script:State.LastProgress
            Assert-IadGuiSmoke ($null -ne $progress -and $null -eq $script:State.Progress -and -not $progress.Window.IsVisible) 'the progress window opened, then closed'
            Assert-IadGuiSmoke ($progress.Plan.Count -eq 5 -and $progress.View.Left -eq 0 -and $progress.Window.FindName('SummaryText').Text -ceq 'Step 5 of 5 - last step') 'the progress window followed the steps'
            # The same window during the read of a tenant, without any request.
            $script:State.Job = @{ Title = 'Read the tenant'; Stopped = $false }
            try {
                $script:ProgressQueue.Enqueue([pscustomobject]@{ Plan = @('SignIn', 'Types', 'Names', 'SaveCollection', 'OpenCollection', 'Settings', 'Rules', 'Recommendations', 'SaveAssessment'); Step = ''; Index = 0; Count = 0; Detail = '' })
                $script:ProgressQueue.Enqueue([pscustomobject]@{ Plan = $null; Step = 'Types'; Index = 26; Count = 56; Detail = 'Applications without content' })
                Update-IadGuiProgress
                Assert-IadGuiSmoke ($script:State.Progress.Window.IsVisible -and $script:State.Progress.Window.FindName('SummaryText').Text -ceq 'Step 2 of 9 - 7 steps left') 'the steps left are shown'
                Save-IadGuiCapture '7-Progress' $script:State.Progress.Window
                $script:State.Progress.Window.Close()
                Assert-IadGuiSmoke ($null -ne $script:State.Progress -and -not $script:State.Progress.Window.IsVisible) 'the close button hides the window only'
            }
            finally { $script:State.Job = $null; Close-IadGuiProgress }
            Assert-IadGuiSmoke (@($script:State.Rows.Recommendations).Count -le 5) 'Fabrikam is almost compliant'
            $script:Ui.MainTabs.SelectedItem = $script:Ui.SourceTab; Select-IadGuiSmokeItem 'Contoso'; Invoke-IadGuiSmokeClick OpenItemButton
        }
        {
            $assessment = $script:State.Opened.Assessment
            Assert-IadGuiSmoke ($script:Ui.TenantText.Text -like 'Contoso*') 'Contoso is open'
            Assert-IadGuiSmoke (@($script:Ui.FindingsGrid.ItemsSource).Count -eq $assessment.findings.Count) 'every finding is shown'
            Assert-IadGuiSmoke (@($script:Ui.RecommendationsGrid.ItemsSource).Count -eq $assessment.recommendations.Count) 'every recommendation is shown'
            Assert-IadGuiSmoke (@($script:Ui.CoverageGrid.ItemsSource).Count -eq $assessment.coverage.Count) 'every type is shown'
            $script:Ui.ResultCombo.SelectedItem = 'Not compliant'
            Assert-IadGuiSmoke (@($script:Ui.FindingsGrid.ItemsSource).Count -eq @($assessment.findings | Where-Object result -CEQ 'NonCompliant').Count) 'filter by result'
            $script:Ui.FindingSearch.Text = 'certificate'; Invoke-IadGuiSearch -Name FindingSearch
            Assert-IadGuiSmoke (@($script:Ui.FindingsGrid.ItemsSource).Count -ge 1 -and (Get-IadGuiSmokeText FindingDetail) -match 'learn\.microsoft\.com') 'search and detail of a finding'
            $script:Ui.FindingSearch.Text = ''; $script:Ui.ResultCombo.SelectedIndex = 0
            Set-IadGuiSort -Grid $script:Ui.FindingsGrid -Path SeverityOrder
            Assert-IadGuiSmoke ($script:Ui.FindingsGrid.ItemsSource[0].Severity -ceq 'Critical') 'sort by severity'
        }
        {
            # Files without encryption: the person must check the box, and going back is the default.
            $dialog = New-IadGuiPlaintextWindow
            $dialog.Show(); $dialog.UpdateLayout()
            Assert-IadGuiSmoke ($dialog.FindName('RiskList').Items.Count -ge 4) 'the risks are shown'
            Assert-IadGuiSmoke (-not $dialog.FindName('AcceptButton').IsEnabled -and $dialog.FindName('BackButton').IsDefault) 'nothing is accepted in advance'
            $dialog.FindName('AuthorInput').Text = 'Test'; $dialog.FindName('AcceptCheck').IsChecked = $true
            $dialog.FindName('AcceptCheck').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent))
            Assert-IadGuiSmoke $dialog.FindName('AcceptButton').IsEnabled 'the box opens the button'
            Save-IadGuiCapture '9-NoEncryption' $dialog
            $dialog.Close()
            Assert-IadGuiSmoke ([string]$script:Ui.EncryptionCombo.SelectedItem -cne 'None') 'encryption stays the first choice'
        }
        {
            # The questions: the window is filled like a person does, then the answer is saved.
            Assert-IadGuiSmoke ($script:Ui.QuestionsText.Text -match '^\d question') 'the questions without an answer are counted'
            $dialog = New-IadGuiQuestionWindow
            $dialog.Window.Show(); $dialog.Window.UpdateLayout()
            $row = @($dialog.Table.Rows | Where-Object { $_['Id'] -ceq 'windows.antivirus' })[0]
            Assert-IadGuiSmoke ($null -ne $row -and $row['Choice'] -eq -1) 'no answer is chosen in advance'
            Assert-IadGuiSmoke (@(Get-IadGuiQuestionChange -Dialog $dialog).Count -eq 0) 'nothing is saved without an answer'
            $row['Choice'] = 2; $row['Product'] = 'Fictitious Antivirus'
            Save-IadGuiCapture '8-Questions' $dialog.Window
            $change = @(Get-IadGuiQuestionChange -Dialog $dialog); $dialog.Window.Close()
            Assert-IadGuiSmoke ($change.Count -eq 1 -and $change[0].Answer -ceq 'OtherProduct') 'only the changed line is saved'
            Invoke-IadGuiChange -Title 'Save the answers' -Kind Answer -Change $change
        }
        {
            Assert-IadGuiSmoke (@($script:State.Rows.Findings | Where-Object Rule -CEQ 'IAD-SEC-010')[0].ResultKey -ceq 'NotApplicable') 'the answer changes the findings'
            Assert-IadGuiSmoke (@($script:State.Rows.Recommendations | Where-Object Rule -CEQ 'IAD-SEC-010').Count -eq 0) 'the answer removes the recommendations'
        }
        { Assert-IadGuiSmoke (Set-IadGuiSearchFocus) 'Ctrl+F finds the search field'; Save-IadGuiCapture '4-Findings'; $script:Ui.FindingTabs.SelectedIndex = 1 }
        { Save-IadGuiCapture '4-Findings-score'; $script:Ui.FindingTabs.SelectedIndex = 0; $script:Ui.MainTabs.SelectedItem = $script:Ui.CoverageTab }
        {
            Save-IadGuiCapture '2-Coverage'
            $script:Ui.CoverageCombo.SelectedItem = 'With a problem'
            Assert-IadGuiSmoke (@($script:Ui.CoverageGrid.ItemsSource).Count -eq 1 -and @($script:Ui.ProblemsGrid.ItemsSource).Count -ge 1) 'the refused type is shown'
            $script:Ui.MainTabs.SelectedItem = $script:Ui.ConfigurationTab
        }
        {
            $all = @($script:Ui.ObjectsGrid.ItemsSource).Count
            Assert-IadGuiSmoke ($all -eq $script:State.Opened.Assessment.configuration.Count) 'every object is shown'
            $node = @($script:Ui.ConfigurationTree.Items | Where-Object Tag -EQ 'chapter:EndpointSecurity')[0]; $node.IsExpanded = $true; $node.IsSelected = $true
            Assert-IadGuiSmoke (@($script:Ui.ObjectsGrid.ItemsSource).Count -lt $all) 'the menu filters the objects'
            $script:Ui.ObjectSearch.Text = 'BitLocker'; Invoke-IadGuiSearch -Name ObjectSearch
            Assert-IadGuiSmoke ($script:Ui.ObjectTitle.Text -ceq 'WIN-SEC-BitLocker' -and @($script:Ui.SettingsGrid.ItemsSource).Count -ge 2 -and @($script:Ui.AssignmentsGrid.ItemsSource).Count -eq 2) 'settings and assignments of an object'
        }
        { Save-IadGuiCapture '3-Configuration'; $script:Ui.MainTabs.SelectedItem = $script:Ui.RecommendationsTab }
        {
            Save-IadGuiCapture '5-Recommendations'
            Assert-IadGuiSmoke ((Get-IadGuiSmokeText RecommendationDetail) -match 'Way back') 'detail of a recommendation'
            $script:Ui.RecommendationTabs.SelectedIndex = 1
            Invoke-IadGuiSmokeClick RejectButton
            Assert-IadGuiSmoke ($null -eq $script:State.Job -and $script:Ui.DecideError.Text -match 'reason') 'a rejection needs a reason'
            $script:Ui.DueBox.Text = '31/03/2027'; Invoke-IadGuiSmokeClick AcceptButton
            Assert-IadGuiSmoke ($null -eq $script:State.Job -and $script:Ui.DecideError.Text -match 'yyyy-MM-dd') 'the due date is checked'
            $script:Ui.DueBox.Text = '2027-03-31'; $script:Ui.OwnerBox.Text = 'Workplace team'; $script:Ui.ReasonBox.Text = 'Approved'
            $script:Ui.RecommendationsGrid.SelectAll()
        }
        { Save-IadGuiCapture '5-Recommendations-decide'; Invoke-IadGuiSmokeClick AcceptButton }
        {
            Assert-IadGuiSmoke (@($script:State.Rows.Recommendations | Where-Object DecisionKey -CNE 'Accepted').Count -eq 0) 'several recommendations are accepted at once'
            $script:Ui.RecommendationsGrid.SelectedItem = $script:Ui.RecommendationsGrid.ItemsSource[0]
            $script:Ui.ReasonBox.Text = 'After the move'; Invoke-IadGuiSmokeClick DeferButton
        }
        {
            Assert-IadGuiSmoke ($script:State.Rows.Recommendations[0].DecisionKey -ceq 'Deferred') 'one recommendation is deferred'
            $script:Ui.NewPriorityCombo.SelectedItem = 'P4'; $script:Ui.ReasonBox.Text = 'Planned with the new contract'; $script:State.SmokeId = $script:Ui.RecommendationsGrid.SelectedItem.Id
            Invoke-IadGuiSmokeClick SetPriorityButton
        }
        {
            $row = @($script:State.Rows.Recommendations | Where-Object Id -CEQ $script:State.SmokeId)[0]
            Assert-IadGuiSmoke ($row.PriorityText -ceq 'P4 (P1)' -and $row.Order -gt 1) 'the chosen priority and the calculated one are shown'
            $script:Ui.FindingsGrid.SelectedItem = @($script:Ui.FindingsGrid.ItemsSource | Where-Object ResultKey -CEQ 'NonCompliant')[0]
            Invoke-IadGuiSmokeClick AddExceptionButton
        }
        {
            Assert-IadGuiSmoke (@($script:Ui.ExceptionsGrid.ItemsSource).Count -eq 1 -and (Get-IadGuiSmokeText FindingDetail) -match 'Accepted deviation') 'an exception is shown'
            $script:Ui.ExceptionsGrid.SelectedIndex = 0; Invoke-IadGuiSmokeClick RemoveExceptionButton
        }
        {
            Assert-IadGuiSmoke (@($script:Ui.ExceptionsGrid.ItemsSource).Count -eq 0) 'the exception is removed'
            $script:Ui.MainTabs.SelectedItem = $script:Ui.DocumentsTab
            $script:Ui.TargetCheck.IsChecked = $true; $script:Ui.LanguageCombo.SelectedIndex = 1; Invoke-IadGuiSmokeClick ExportButton
            # Every P1 and P2 has a decision, but a question is still open.
            Assert-IadGuiSmoke ($null -eq $script:State.Job -and $script:Ui.ExportError.Text -match 'Questions without an answer' -and $script:Ui.TargetText.Text -match 'wait for the answer') 'an open question stops the final target document'
            $open = @(Get-IadQuestion -Assessment $script:State.Opened.Assessment -DecisionSet $script:State.Opened.Decisions | Where-Object Open)
            Invoke-IadGuiChange -Title 'Save the answers' -Kind Answer -Change @($open | ForEach-Object { @{ QuestionId = $_.Id; Answer = 'OtherProduct'; Product = ''; Author = 'Test' } })
        }
        {
            Assert-IadGuiSmoke ($script:Ui.TargetText.Text -match 'can be written') 'the answers allow the final target document'
            Invoke-IadGuiSmokeClick ExportButton
        }
        {
            Assert-IadGuiSmoke (@($script:Ui.DocumentsGrid.ItemsSource).Count -eq 3) 'three documents are written'
            Assert-IadGuiSmoke (@($script:Ui.AliasesGrid.ItemsSource).Count -eq 0) 'no alias before an anonymized document'
            $script:Ui.AnonymizeCheck.IsChecked = $true; $script:Ui.AnonymizeCheck.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)); $script:Ui.TermBox.Text = 'Paris'
            $script:Ui.DetailCombo.SelectedIndex = 0; Invoke-IadGuiSmokeClick ExportButton
        }
        {
            Assert-IadGuiSmoke (@($script:Ui.DocumentsGrid.ItemsSource | Where-Object Name -Like 'Tenant-001-*-anonymized.*').Count -eq 3) 'three anonymized documents are written'
            Assert-IadGuiSmoke (@($script:Ui.AliasesGrid.ItemsSource | Where-Object Value -CEQ 'WIN-SEC-BitLocker').Count -eq 1) 'the aliases are shown'
            Save-IadGuiCapture '6-Documents'
            # The same collection, with the decisions of the assessment on screen.
            $script:State.SmokePath = $script:State.Opened.Path
            $script:Ui.MainTabs.SelectedItem = $script:Ui.SourceTab; Select-IadGuiSmokeItem (Split-Path $script:State.Opened.Path -Leaf); Invoke-IadGuiSmokeClick KeepDecisionsButton
            Select-IadGuiSmokeItem 'Contoso'; Invoke-IadGuiSmokeClick OpenItemButton
        }
        {
            Assert-IadGuiSmoke ($script:State.Opened.Path -cne $script:State.SmokePath -and @($script:State.Rows.Recommendations | Where-Object DecisionKey -CEQ 'None').Count -eq 0 -and $null -eq $script:State.Previous) 'the decisions are kept by a new assessment'
            # An encrypted collection: the assessment is encrypted too, and a decision can still be saved.
            Start-IadGuiJob -Title 'Encrypt' -Arguments @($script:AppRoot, $script:State.DataRoot, $script:State.SmokePassword) -Script {
                param($AppRoot, $DataRoot, $Password)
                [void](New-IadCollection -Source (Read-IadJsonFile -Path (Join-Path $AppRoot 'Demo\ContosoSource.json')) -Path (Join-Path $DataRoot 'Collections\Locked.iadenc') -Protection (New-IadPasswordProtection -Password $Password))
            } -OnSuccess { Update-IadGuiItemList; Select-IadGuiSmokeItem 'Locked.iadenc'; Invoke-IadGuiSmokeClick OpenItemButton }
        }
        {
            Assert-IadGuiSmoke ($script:State.Opened.Encrypted -and $script:State.Opened.Path.EndsWith('.iadenc')) 'the assessment of an encrypted collection is encrypted'
            $script:State.SmokePath = $script:State.Opened.Path
            $script:Ui.MainTabs.SelectedItem = $script:Ui.RecommendationsTab; $script:Ui.RecommendationsGrid.SelectedIndex = 0; Invoke-IadGuiSmokeClick AcceptButton
        }
        { $script:Ui.MainTabs.SelectedItem = $script:Ui.SourceTab; Select-IadGuiSmokeItem (Split-Path $script:State.SmokePath -Leaf); Invoke-IadGuiSmokeClick OpenItemButton }
        {
            Assert-IadGuiSmoke (@($script:State.Rows.Recommendations | Where-Object DecisionKey -CEQ 'Accepted').Count -eq 1) 'an encrypted assessment keeps its decision'
            Start-IadGuiJob -Title 'Compare with the command line' -Arguments @($script:AppRoot, $script:State.DataRoot, (Join-Path $PSHOME 'pwsh.exe'), $script:State.Opened.Assessment) -Script {
                param($AppRoot, $DataRoot, $Shell, $Assessment)
                $folder = Join-Path $DataRoot 'CommandLine'
                $text = & $Shell -NoProfile -NonInteractive -File (Join-Path $AppRoot 'SmartM365-IntuneAssessmentDesign.ps1') -Action Assess -CollectionPath (Join-Path $DataRoot 'Collections\Contoso') -OutputPath $folder 2>&1 | Out-String
                if ($LASTEXITCODE -ne 2) { throw "Command line: $text" }
                $other = (Read-IadAssessment -Path (Get-ChildItem -LiteralPath (Join-Path $folder 'Assessments') -Directory)[0].FullName).Assessment
                foreach ($name in 'findings', 'recommendations', 'coverage', 'configuration', 'conflicts') { if ((ConvertTo-IadJson -Compress $Assessment.$name) -cne (ConvertTo-IadJson -Compress $other.$name)) { throw "The window and the command line give different $name." } }
            } -OnSuccess { $script:State.SmokeSame = $true }
        }
        { Assert-IadGuiSmoke $script:State.SmokeSame 'same result as the command line' }
    )
    $script:State.SmokeSame = $false
    $script:State.Smoke = @{ Steps = $steps; Index = 0; Failed = $false; Started = [datetime]::UtcNow }
}

function Invoke-IadGuiSmokeTick {
    $smoke = $script:State.Smoke
    if (([datetime]::UtcNow - $smoke.Started).TotalMinutes -gt 4) { $smoke.Failed = $true; Write-IadGuiError 'time limit reached' }
    elseif ($script:State.Job) { return }
    elseif ($script:State.ErrorCount -gt 0) { $smoke.Failed = $true }
    elseif ($smoke.Index -lt $smoke.Steps.Count) {
        $step = $smoke.Steps[$smoke.Index]
        $smoke.Index++
        try { & $step } catch { $smoke.Failed = $true; Write-IadGuiError ($_.Exception.Message + ' ' + $_.InvocationInfo.PositionMessage) }
        if (-not $smoke.Failed) { return }
    }
    $script:Ui.Window.Close()
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCC9G8QlTnSg9DdQ
# 4qlBfQSTeWEe4cx+qnTIOjBDDQXe86CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIFWYy3kLJ6sui5ya/KeHUuRTpgE7vxofTSjcPLC0VGQYMA0GCSqG
# SIb3DQEBAQUABIIBgGapA4pQGH7i85k4CwNuFMX13yDvke7wOxcpmmzGltB58FO6
# Mv/9csG/tKU0Foif8vkC6ZJIwXrTk9gpk5LshI9AaQmo/8mZmIGkwiiuuFhLQ+kN
# a35OAf6Xi3Qltn9H1ss4ruu3CLAudF8jpW7ZG7/cIUSqet0X7q3dJ3SJ7hHG75JA
# Lw+cjbJuXduG1OfRgpVS83sKbK76t2jGFZaMllwNGGV4L2IqYpdlbXjIU7fM5Exb
# spRW2vb7g5wmdvwVizKFScMb/r2yGk3aY9RRJazqX7G7U5LjDLgct4jTIo/SolIn
# Pq4Dj4E4bWVSCpFlQDGj5b8s2vQcxIeAHR+ZbX872JcZJQo1RxK8b1052NPWcNTF
# 074yqJbl7a/0kJcIjtX28B34EZaTtH/qiFrZPaKNjCXtsu+uCyn0nUrQco/Ugd4S
# YfRvaRhCPCYXW7FkiAX0lfwc/BdqTZ7i1tf026LQHswRm/fQaMKr1rXJ6/wyILpd
# 08sjFZaYanPIdvHGSKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTE5
# MjlaMC8GCSqGSIb3DQEJBDEiBCCFkqiFOgMn7BlgXRF0eYMw64KtRGallFE/ACPl
# JBB3kDANBgkqhkiG9w0BAQEFAASCAgCk14icwZa4rStXeFzwK18ES/Cfmm9jNQlv
# t0XQv4K7/oSpuj4xqPk3lUXyUKp5XN6iTVyCHzJQF9mc/9VeDcq/kw7dzT6+uiYV
# czPAH+0hXa90HdRetweniIq722GkeI+aZ5hUcmSwUiixihvzyb5XE3HA4ykPvW+d
# ZSKv6jUoAEaeMgPwqLmK3JqP0cWQ3JFo/hvWwwI2mHLrUNAnsnbj4N/PdA4Un4zJ
# raRtYdeaGy3tY6sGVCqQFGb97sLmTXsdjLb2NFpntEpatw9N5hYkjpsSQjhLnFgp
# CEOGQlKPQbAOruxF5bSaFied66SaAjB+aJsBMltGJfMm3ZwX1+zQKLTLkFQsc5QH
# wLSbkdfW9bM3iyvaPW3JxUYRRjfQVsZKmQhVW0M4cPIIEgUQdzrhsvmUE6fCekWg
# 8z3wFNv3emjk2HLcpEMNrYMs9QXzd6Xtn8rUpuWOzmZjD+emBILv3zPX6XQq0tXi
# m16rQVEHjqPeMmayTPVmr0AIVuD7GsYM5U+L+kNkV/OI7TSgALxDdx5FDX3Tc/+h
# 8+CTe77xxrvglDropc6l2s4h3afbcsCZX38fJs/UyHf2TbkA4vbub38oHw9i3LrT
# P+W03hBEgce7eMCfm4TQkpU74pyHALwRpsRS020u02QFVF7I60CSz6jcSWV6wWLL
# yxQi00GCzA==
# SIG # End signature block
