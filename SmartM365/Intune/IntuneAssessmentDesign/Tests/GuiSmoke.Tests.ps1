#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

Describe 'Window, full scenario on the fictitious tenants' {
    It 'opens, decides, writes the documents, and gives the result of the command line' {
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -File (Join-Path (Split-Path $PSScriptRoot -Parent) 'SmartM365-IntuneAssessmentDesign-GUI.ps1') -Demo -SmokeTest 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 0 -Because $text
        $text | Should -Match 'Automatic test passed'
    }
}
