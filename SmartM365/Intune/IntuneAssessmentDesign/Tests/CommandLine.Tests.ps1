#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

# The folder of the tool is copied alone to an empty place: these tests also prove that it needs nothing else.
BeforeAll {
    $app = Join-Path $TestDrive 'app'
    Copy-Item (Split-Path $PSScriptRoot -Parent) $app -Recurse
    Remove-Item (Join-Path $app 'Tools\PROVENANCE.json')
    $script:out = Join-Path $TestDrive 'out'
    function Invoke-App {
        param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Arguments)
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -NonInteractive -File (Join-Path $app 'SmartM365-IntuneAssessmentDesign.ps1') @Arguments 2>&1 | Out-String
        return [pscustomobject]@{ Code = $LASTEXITCODE; Text = $text }
    }
    $script:collection = Join-Path $TestDrive 'Contoso'
    & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -File (Join-Path $app 'Tools\SmartM365-IntuneAssessmentDesign-NewDemoCollection.ps1') -Path $collection | Out-Null
}
Describe 'Command line, tool copied alone' {
    It 'lists and checks' { (Invoke-App -Action ListTypes).Code | Should -Be 0; (Invoke-App -Action ListRules -Language fr).Text | Should -Match 'IAD-SEC-003'; (Invoke-App -Action ValidateRules).Code | Should -Be 0 }
    It 'goes from the collection to the three files' {
        (Invoke-App -Action Verify -CollectionPath $collection -OutputPath $out).Code | Should -Be 0
        (Invoke-App -Action Assess -CollectionPath $collection -OutputPath $out).Code | Should -Be 0
        $assessment = (Get-ChildItem (Join-Path $out 'Assessments')).FullName
        (Invoke-App -Action Export -AssessmentPath $assessment -OutputPath $out -Document Target).Code | Should -Be 1
        foreach ($id in (Get-Content (Join-Path $assessment 'assessment.json') -Raw | ConvertFrom-Json).recommendations.recommendationId) { (Invoke-App -Action Decide -AssessmentPath $assessment -OutputPath $out -RecommendationId $id -Decision Accepted -Author Demo).Code | Should -Be 0 }
        (Invoke-App -Action Export -AssessmentPath $assessment -OutputPath $out -Document 'AsIs,Target,Changes' -Language fr).Code | Should -Be 0
        @(Get-ChildItem (Join-Path $out 'Documents') -Recurse -File).Count | Should -Be 3
    }
    It 'returns 2 for an incomplete collection, 4 for a wrong path, 5 for a Git folder' {
        $bad = Join-Path $TestDrive 'bad'; Copy-Item $collection $bad -Recurse
        Remove-Item (Get-ChildItem (Join-Path $bad 'items\CompliancePolicy') | Select-Object -First 1).FullName
        (Invoke-App -Action Verify -CollectionPath $bad -OutputPath $out).Code | Should -Be 2
        (Invoke-App -Action Assess -CollectionPath (Join-Path $TestDrive 'none') -OutputPath $out).Code | Should -Be 4
        $git = Join-Path $TestDrive 'repo'; [void](New-Item (Join-Path $git '.git') -ItemType Directory -Force)
        (Invoke-App -Action Assess -CollectionPath $collection -OutputPath (Join-Path $git 'x')).Code | Should -Be 5
    }
    It 'keeps the encryption of the previous assessment' {
        $o = Join-Path $TestDrive 'enc'; $script = Join-Path $app 'SmartM365-IntuneAssessmentDesign.ps1'
        $code = "`$p = ConvertTo-SecureString 'Fictitious-Password-1' -AsPlainText -Force; & '$script' -Action Assess -CollectionPath '$collection' -OutputPath '$o' -ArchivePassword `$p" # secret-scan:allow
        [void](& (Join-Path $PSHOME 'pwsh.exe') -NoProfile -Command $code)
        $first = (Get-ChildItem (Join-Path $o 'Assessments') -Filter *.iadenc).FullName
        # The password is asked: without console, the run stops and writes nothing in clear.
        (Invoke-App -Action Assess -CollectionPath $collection -OutputPath $o -PreviousAssessmentPath $first).Code | Should -Not -Be 0
        @(Get-ChildItem (Join-Path $o 'Assessments') -Directory).Count | Should -Be 0
        [void](& (Join-Path $PSHOME 'pwsh.exe') -NoProfile -Command ($code + " -PreviousAssessmentPath '$first'"))
        @(Get-ChildItem (Join-Path $o 'Assessments') -Filter *.iadenc).Count | Should -Be 2
    }
    It 'returns 1 with -FailOnPriority and an open recommendation' { (Invoke-App -Action Assess -CollectionPath $collection -OutputPath $out -FailOnPriority P1).Code | Should -Be 1 }
    It 'each log line starts with the date' { foreach ($line in Get-Content (Get-ChildItem (Join-Path $out 'Logs') -Filter *.log | Select-Object -First 1).FullName) { $line | Should -Match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2} ' } }
}
