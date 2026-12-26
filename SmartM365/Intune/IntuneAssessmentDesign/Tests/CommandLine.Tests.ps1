#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

# The folder of the tool is copied alone to an empty place: these tests also prove that it needs nothing else.
BeforeAll {
    . (Join-Path $PSScriptRoot 'CommandLine.Setup.ps1')
}
Describe 'Command line, tool copied alone' {
    It 'lists and checks' { (Invoke-App -Action ListTypes).Code | Should -Be 0; (Invoke-App -Action ListRules -Language fr).Text | Should -Match 'IAD-SEC-003'; (Invoke-App -Action ValidateRules).Code | Should -Be 0 }
    It 'goes from the collection to the three files' {
        # One type is refused in the demonstration: the collection is incomplete, and the tool says so.
        (Invoke-App -Action Verify -CollectionPath $collection -OutputPath $out).Code | Should -Be 2
        (Invoke-App -Action Assess -CollectionPath $collection -OutputPath $out).Code | Should -Be 2
        $assessment = (Get-ChildItem (Join-Path $out 'Assessments')).FullName
        (Invoke-App -Action Export -AssessmentPath $assessment -OutputPath $out -Document Target).Code | Should -Be 1
        foreach ($id in (Get-Content (Join-Path $assessment 'assessment.json') -Raw | ConvertFrom-Json).recommendations.recommendationId) { (Invoke-App -Action Decide -AssessmentPath $assessment -OutputPath $out -RecommendationId $id -Decision Accepted -Author Demo).Code | Should -Be 0 }
        (Invoke-App -Action Export -AssessmentPath $assessment -OutputPath $out -Document 'AsIs,Target,Changes' -Language fr).Code | Should -Be 0
        @(Get-ChildItem (Join-Path $out 'Documents') -Recurse -File).Count | Should -Be 3
    }
    It 'returns 1 with -FailOnPriority and an open recommendation' { (Invoke-App -Action Assess -CollectionPath $collection -OutputPath $out -FailOnPriority P1).Code | Should -Be 1 }
    It 'each log line starts with the date' { foreach ($line in Get-Content (Get-ChildItem (Join-Path $out 'Logs') -Filter *.log | Select-Object -First 1).FullName) { $line | Should -Match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2} ' } }
}
