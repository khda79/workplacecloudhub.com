#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

# The folder of the tool is copied alone to an empty place: these tests also prove that it needs nothing else.
BeforeAll {
    . (Join-Path $PSScriptRoot 'CommandLine.Setup.ps1')
}
Describe 'Command line, refusals and encryption' {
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
}
