#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    $root = Split-Path $PSScriptRoot -Parent
    . (Join-Path $root 'SmartM365.IntuneAssessmentDesign.Gui.Data.ps1')
    . (Join-Path $root 'SmartM365.IntuneAssessmentDesign.Gui.Window.ps1')
    $labels = Get-IadLabelSet -Language en
    $assessment = New-IadAssessment (New-TestCollection (Get-TestFullSource) $TestDrive) (Get-IadRuleSet)
    $set = New-IadDecisionSet $assessment.assessmentId
}

Describe 'Lines of the window' {
    It 'shows every type, object, finding and recommendation' {
        @(Get-IadGuiCoverageRow $assessment $labels).Count | Should -Be @($assessment.coverage).Count
        @(Get-IadGuiObjectRow $assessment $labels).Count | Should -Be @($assessment.configuration).Count
        @(Get-IadGuiFindingRow $assessment $set $labels).Count | Should -Be @($assessment.findings).Count
        @(Get-IadGuiRecommendationRow $assessment $set $labels).Count | Should -Be @($assessment.recommendations).Count
        @(Get-IadGuiProblemRow $assessment $labels).Count | Should -Be @($assessment.problems).Count
    }
    It 'gives a detail for every line, without an empty title or a label that does not exist' {
        $texts = @(foreach ($row in Get-IadGuiFindingRow $assessment $set $labels) { Get-IadGuiFindingText $row $labels }) + @(foreach ($row in Get-IadGuiRecommendationRow $assessment $set $labels) { Get-IadGuiRecommendationText $row $set $null $labels })
        foreach ($text in $texts) { $text.Title | Should -Not -BeNullOrEmpty; @($text.Lines).Count | Should -BeGreaterThan 0; $text.Lines -join ' ' | Should -Not -BeNullOrEmpty }
        foreach ($document in $assessment.configuration) { foreach ($row in @(Get-IadGuiSettingRow $document $labels) + @(Get-IadGuiAssignmentRow $document $labels)) { $row | Should -Not -BeNullOrEmpty } }
    }
    It 'never shows a secret or the content of a script' {
        $rows = @(foreach ($document in $assessment.configuration) { Get-IadGuiSettingRow $document $labels }) | ForEach-Object { $_.Setting + ' ' + $_.Value }
        $rows -join "`n" | Should -Not -Match 'Fictitious-(Only|Secret)'
    }
    It 'searches every word, in any order' {
        $rows = [pscustomobject]@{ A = 'BitLocker drive'; B = 'Windows' }, [pscustomobject]@{ A = 'Firewall'; B = 'Windows' }
        @(Select-IadGuiRow $rows 'windows bit' A, B).Count | Should -Be 1; @(Select-IadGuiRow $rows '' A).Count | Should -Be 2; @(Select-IadGuiRow $null 'x' A).Count | Should -Be 0
    }
    It 'lists collections and assessments, and does not open what is encrypted' {
        $data = Join-Path $TestDrive 'data'; [void](New-Item (Join-Path $data 'Collections\Broken') -ItemType Directory -Force)
        [void](New-IadCollection -Source (Get-TestSource) -Path (Join-Path $data 'Collections\One')); [IO.File]::WriteAllText((Join-Path $data 'Collections\Two.iadenc'), 'x')
        $rows = Get-IadGuiStoredItem $data; $rows.Count | Should -Be 2; ($rows | Where-Object Name -EQ 'One').Tenant | Should -Match 'Contoso'; ($rows | Where-Object Name -EQ 'Two.iadenc').Tenant | Should -Be '(encrypted)'
        (Get-IadGuiStoredItem (Join-Path $TestDrive 'nothing')).Count | Should -Be 0
    }
}

Describe 'Layout' {
    It 'every field and table has a name for a screen reader' {
        $xml = [xml]$script:IadGuiWindowXaml
        foreach ($node in $xml.SelectNodes('//*[local-name()="TextBox" or local-name()="PasswordBox" or local-name()="ComboBox" or local-name()="DataGrid" or local-name()="TreeView" or local-name()="RichTextBox"]')) { $node.GetAttribute('AutomationProperties.Name') | Should -Not -BeNullOrEmpty -Because $node.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml') }
    }
    It 'is built without being shown, and writes no file' {
        $before = @(Get-ChildItem $root -File).Name
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -File (Join-Path $root 'SmartM365-IntuneAssessmentDesign-GUI.ps1') -ValidateOnly -OutputPath (Join-Path $TestDrive 'none') 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 0 -Because $text; Join-Path $TestDrive 'none' | Should -Not -Exist; @(Get-ChildItem $root -File).Name | Should -Be $before
    }
}
