#Requires -Version 7.5
# Dot-sourced by the two command line test files: a copy of the tool alone, and a fictitious collection.
$app = Join-Path $TestDrive 'app'
Copy-Item (Split-Path $PSScriptRoot -Parent) $app -Recurse
Remove-Item (Join-Path $app 'Tools\PROVENANCE.json')
# The local configuration, if there is one, stays out of the tests.
Remove-Item (Join-Path $app '*.config.json')
$script:out = Join-Path $TestDrive 'out'
function Invoke-App {
    param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Arguments)
    $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -NonInteractive -File (Join-Path $app 'SmartM365-IntuneAssessmentDesign.ps1') @Arguments 2>&1 | Out-String
    return [pscustomobject]@{ Code = $LASTEXITCODE; Text = $text }
}
$script:collection = Join-Path $TestDrive 'Contoso'
& (Join-Path $PSHOME 'pwsh.exe') -NoProfile -File (Join-Path $app 'Tools\SmartM365-IntuneAssessmentDesign-NewDemoCollection.ps1') -Path $collection | Out-Null
