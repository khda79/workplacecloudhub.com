#Requires -Version 7.5
<#
.SYNOPSIS
    Development only: writes RULES-CATALOG.md from the rules and the fact map.

.EXAMPLE
    pwsh -File .\Tools\SmartM365-IntuneAssessmentDesign-NewRulesCatalog.ps1

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param([string]$Path = (Join-Path (Split-Path $PSScriptRoot -Parent) 'RULES-CATALOG.md'))

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
foreach ($name in 'Core', 'Catalog') { Import-Module (Join-Path $root "SmartM365.IntuneAssessmentDesign.$name.psm1") }
$set = Get-IadRuleSet
$labels = Get-IadLabelSet -Language en
$lines = [Collections.Generic.List[string]]::new()
foreach ($line in '# Rules catalog', '', "Rules version $($set.Version): $($set.Rules.Count) rules. The texts are written for this tool; each rule links to its Microsoft page.",
    'Origin `Field`: advice of the authors, with its own score. `*`: the threshold is chosen by the authors, not by Microsoft.', '') { $lines.Add($line) }
foreach ($group in ($set.Rules | Group-Object domain)) {
    $lines.Add('## ' + $labels['chapter.' + $group.Name]); $lines.Add('')
    $lines.Add('| Rule | Title | Severity | Origin | Page | Page updated | Checked on |'); $lines.Add('| --- | --- | --- | --- | --- | --- | --- |')
    foreach ($rule in $group.Group) {
        $star = if (Get-IadPropertyText -InputObject $rule -Path 'thresholdOrigin') { ' *' } else { '' }
        $lines.Add(('| {0} {1} | {2}{3} | {4} | {5} | [{6}]({7}) | {8} | {9} |' -f $rule.id, $rule.version, $rule.title.en, $star, $rule.severity, $rule.origin, (($rule.source.url -replace '\?.*$', '').TrimEnd('/') -split '/')[-1], $rule.source.url, $rule.source.pageUpdated, $rule.source.checkedOn))
    }
    $lines.Add('')
}
foreach ($line in '## Data used', '', 'Names read in Microsoft Graph or in the Microsoft documentation.', '', '| Fact | Kind | Type | Technical name |', '| --- | --- | --- | --- |') { $lines.Add($line) }
foreach ($fact in $set.Facts) {
    $name = if ($fact.kind -ceq 'setting') { $fact.settingDefinitionId } else { Get-IadPropertyText -InputObject $fact -Path 'path' }
    $lines.Add(('| `{0}` | {1} | {2} | {3} |' -f $fact.id, $fact.kind, $fact.typeKey, $(if ($name) { "``$name``" } else { '-' })))
}
[IO.File]::WriteAllText($Path, ($lines -join "`n") + "`n", [Text.UTF8Encoding]::new($false))
"Written: $Path"
