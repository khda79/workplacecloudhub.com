#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    foreach ($name in 'Questions', 'Anonymize', 'Workflow') { Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) "Modules\SmartM365.IntuneAssessmentDesign.$name.psm1") }
    # Contoso, without any antivirus setting in Intune, then with its own settings.
    $source = Get-TestFullSource
    foreach ($type in $source.types) { if ($type.key -in 'EndpointSecurityPolicy', 'SettingsCatalogPolicy', 'DeviceConfiguration', 'EndpointSecurityIntent', 'AdministrativeTemplate') { $type.objects = @(); $type.state = 'Empty' } }
    $bare = New-TestAssessment $source (Join-Path $TestDrive 'bare')
    $full = New-TestAssessment (Get-TestFullSource) (Join-Path $TestDrive 'full')
    $antivirus = 'IAD-SEC-003', 'IAD-SEC-004', 'IAD-SEC-009', 'IAD-SEC-010', 'IAD-SEC-011', 'IAD-SEC-012'
    function Get-Answered { param($Assessment, [string]$Question, [string]$Answer, [string]$Product = '') $set = New-IadDecisionSet $Assessment.assessmentId; if ($Answer) { [void](Set-IadAnswer $Assessment $set $Question $Answer $Product 'Test') }; return [pscustomobject]@{ Set = $set; Assessment = (Get-IadAnsweredAssessment $Assessment $set) } }
}

Describe 'Questions' {
    It 'without an answer, nothing found in Intune is a manual check with the question, and has no recommendation' {
        $done = (Get-Answered $bare '' '').Assessment
        foreach ($id in $antivirus) { (Get-TestResult $bare $id).result | Should -Be 'NonCompliant' -Because $id; $finding = Get-TestResult $done $id; $finding.result | Should -Be 'ManualCheck' -Because $id; $finding.reasons[0].code | Should -Be 'QuestionOpen'; @($done.recommendations | Where-Object ruleId -EQ $id).Count | Should -Be 0 }
        @($bare.recommendations).Count | Should -Be (@($done.recommendations).Count + @($done.withheld).Count)
        foreach ($language in 'en', 'fr') { Get-IadReasonText (Get-IadLabelSet $language) (Get-TestResult $done 'IAD-SEC-004') | Should -Match 'antivirus' }
    }
    It 'the answer <Answer> gives <Result>' -ForEach @(@{ Answer = 'Intune'; Result = 'NonCompliant'; Tamper = 'NonCompliant' }, @{ Answer = 'OtherTool'; Result = 'ManualCheck'; Tamper = 'ManualCheck' }, @{ Answer = 'OtherProduct'; Result = 'NotApplicable'; Tamper = 'ManualCheck' }, @{ Answer = 'Unknown'; Result = 'ManualCheck'; Tamper = 'ManualCheck' }) {
        $done = (Get-Answered $bare 'windows.antivirus' $Answer).Assessment
        (Get-TestResult $done 'IAD-SEC-004').result | Should -Be $Result; (Get-TestResult $done 'IAD-SEC-009').result | Should -Be $Tamper
    }
    It 'no answer to any question makes a rule compliant, or takes a compliant result away' {
        foreach ($assessment in $bare, $full) { foreach ($question in $assessment.questions) { foreach ($option in $question.options) {
                    $done = (Get-Answered $assessment $question.id $option.key).Assessment
                    @($done.findings | Where-Object result -EQ 'Compliant' | ForEach-Object ruleId) | Should -Be @($assessment.findings | Where-Object result -EQ 'Compliant' | ForEach-Object ruleId)
                    @(Compare-Object @($assessment.findings | Where-Object ruleId -NotIn (@($assessment.questions.rules)) | ForEach-Object { "$($_.ruleId) $($_.result)" }) @($done.findings | Where-Object ruleId -NotIn (@($assessment.questions.rules)) | ForEach-Object { "$($_.ruleId) $($_.result)" })).Count | Should -Be 0
                } } }
    }
    It 'a wrong value read in Intune stays a gap without an answer' {
        $done = (Get-Answered $full '' '').Assessment
        foreach ($finding in $full.findings) { if ($finding.result -in 'Partial', 'NonCompliant' -and @($finding.evidence).Count -gt 0) { (Get-TestResult $done $finding.ruleId).result | Should -Be $finding.result -Because $finding.ruleId } }
    }
    It 'an answer can be changed: the first result comes back, the source is not changed' {
        $before = ConvertTo-IadJson $bare
        $first = Get-Answered $bare 'windows.antivirus' 'OtherProduct'
        [void](Set-IadAnswer $first.Assessment $first.Set 'windows.antivirus' 'Intune' '' 'Test')
        $again = Get-IadAnsweredAssessment $first.Assessment $first.Set
        foreach ($id in $antivirus) { ConvertTo-IadJson (Get-TestResult $again $id) | Should -Be (ConvertTo-IadJson (Get-TestResult $bare $id)) }
        @($again.recommendations | Where-Object ruleId -In $antivirus | ForEach-Object recommendationId) | Should -Be @($bare.recommendations | Where-Object ruleId -In $antivirus | ForEach-Object recommendationId)
        ConvertTo-IadJson $bare | Should -BeExactly $before
    }
    It 'only the questions that change something are asked, and an unknown answer is refused' {
        $set = New-IadDecisionSet $bare.assessmentId
        @(Get-IadQuestion $bare $set | ForEach-Object Id) | Should -Contain 'windows.antivirus'
        $calm = Copy-IadJsonValue $bare; foreach ($finding in $calm.findings) { $finding.result = 'Compliant' }; @(Get-IadQuestion $calm $set).Count | Should -Be 0
        { Set-IadAnswer $bare $set 'windows.antivirus' 'Other' } | Should -Throw '*OtherProduct*'; { Set-IadAnswer $bare $set 'x.y' 'Intune' } | Should -Throw '*Unknown question*'
        $old = Copy-IadJsonValue $bare; $old.PSObject.Properties.Remove('questions'); (Get-IadAnsweredAssessment $old $set).findings.result | Should -Be $old.findings.result
    }
    It 'the answers are saved, kept for the next assessment and written in the documents; the product is anonymized' {
        $done = Get-Answered $bare 'windows.antivirus' 'OtherProduct' 'Zyxw Shield'
        $path = Join-Path $TestDrive 'saved'; [void](Save-IadAssessment $bare $done.Set $path $null)
        $opened = Read-IadAssessment $path $null; (Get-TestResult $opened.Assessment 'IAD-SEC-004').result | Should -Be 'NotApplicable'
        (Copy-IadDecision $bare $opened.Assessment $opened.Decisions).answers[0].product | Should -Be 'Zyxw Shield'
        foreach ($language in 'en', 'fr') {
            $text = Get-IadModelText @((New-IadDesignDocument $opened.Assessment $opened.Decisions AsIs $language)); $text += Get-IadModelText @(New-IadChangeWorkbook $opened.Assessment $opened.Decisions $language); [regex]::Matches($text, 'Zyxw Shield').Count | Should -Be 2
            $anonymous = New-IadAnonymousCopy $opened.Assessment $opened.Decisions
            $text = Get-IadModelText @((New-IadDesignDocument $anonymous.Assessment $anonymous.Decisions AsIs $language)); $text += Get-IadModelText @(New-IadChangeWorkbook $anonymous.Assessment $anonymous.Decisions $language)
            $text | Should -Not -Match 'Zyxw'; $text | Should -Match 'Product-001'
        }
    }
    It 'the rules of the questions are checked' {
        $rules = Read-IadJsonFile (Join-Path $PSScriptRoot '..\Rules\SmartM365.IntuneAssessmentDesign.Rules.json'); $map = Read-IadJsonFile (Join-Path $PSScriptRoot '..\Rules\SmartM365.IntuneAssessmentDesign.FactMap.json')
        $rules.questions[0].rules += 'IAD-XXX-999'; $rules.questions[1].options[0].effect = 'Compliant'; $rules.questions[2].options = @($rules.questions[2].options | Where-Object effect -NE 'Open')
        $errors = @(Test-IadRuleSet $rules $map) -join ' '; foreach ($word in 'IAD-XXX-999', "unknown effect 'Compliant'", 'I do not know') { $errors | Should -Match $word }
    }
}
