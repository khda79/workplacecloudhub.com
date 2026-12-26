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
    param([Parameter(Mandatory = $true)][string]$Name)
    if (-not $CaptureFolder) { return }
    [void][IO.Directory]::CreateDirectory($CaptureFolder)
    $script:Ui.Window.UpdateLayout()
    $script:Ui.Window.Dispatcher.Invoke([action] {}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
    $visual = $script:Ui.Window.Content
    $bitmap = [Windows.Media.Imaging.RenderTargetBitmap]::new([int][Math]::Ceiling($visual.ActualWidth * $CaptureScale / 100), [int][Math]::Ceiling($visual.ActualHeight * $CaptureScale / 100), (0.96 * $CaptureScale), (0.96 * $CaptureScale), [Windows.Media.PixelFormats]::Pbgra32)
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
            $script:Ui.FindingSearch.Text = 'laps'; Invoke-IadGuiSearch -Name FindingSearch
            Assert-IadGuiSmoke (@($script:Ui.FindingsGrid.ItemsSource).Count -ge 1 -and (Get-IadGuiSmokeText FindingDetail) -match 'learn\.microsoft\.com') 'search and detail of a finding'
            $script:Ui.FindingSearch.Text = ''; $script:Ui.ResultCombo.SelectedIndex = 0
            Set-IadGuiSort -Grid $script:Ui.FindingsGrid -Path SeverityOrder
            Assert-IadGuiSmoke ($script:Ui.FindingsGrid.ItemsSource[0].Severity -ceq 'Critical') 'sort by severity'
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
