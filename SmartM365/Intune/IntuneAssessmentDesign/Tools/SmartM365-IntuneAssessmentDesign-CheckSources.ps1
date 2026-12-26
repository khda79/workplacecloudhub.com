#Requires -Version 7.5
<#
.SYNOPSIS
    Development only: reads again the Microsoft pages of the rules and lists the rules to review.

.DESCRIPTION
    The only script that reads public pages (learn.microsoft.com). No sign-in, no tenant, no data
    sent. It changes nothing: a person reads the page, corrects the rule and its checkedOn date.
    The tool never calls this script. Exit codes: 0 nothing to review, 1 error, 2 rules to review.

.EXAMPLE
    pwsh -File .\Tools\SmartM365-IntuneAssessmentDesign-CheckSources.ps1

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param([ValidateRange(1, 16)][int]$ThrottleLimit = 8)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'SmartM365.IntuneAssessmentDesign.Catalog.psm1')

$rules = (Get-IadRuleSet).Rules
$pages = @($rules.source.url | Select-Object -Unique) | ForEach-Object -ThrottleLimit $ThrottleLimit -Parallel {
    $page = [pscustomobject]@{ Url = $_; Updated = ''; Address = ''; Problem = '' }
    try {
        if (-not $_.StartsWith('https://learn.microsoft.com/')) { throw 'not a Microsoft Learn page' }
        $answer = Invoke-WebRequest -Method GET -Uri ($_ + $(if ($_.Contains('?')) { '&' } else { '?' }) + 'accept=text/markdown') -TimeoutSec 30 -MaximumRetryCount 2 -RetryIntervalSec 3
        $text = if ($answer.Content -is [byte[]]) { [Text.Encoding]::UTF8.GetString($answer.Content) } else { [string]$answer.Content }
        if ($text -match '(?m)^updated_at:\s*(\d{4}-\d{2}-\d{2})') { $page.Updated = $Matches[1] } else { $page.Problem = 'page not found, or without a date' }
        if ($text -match '(?m)^canonicalUrl:\s*(\S+)') { $page.Address = $Matches[1] }
    }
    catch { $page.Problem = $_.Exception.Message }
    $page
}
$review = @(foreach ($rule in $rules) {
        $page = $pages | Where-Object Url -CEQ $rule.source.url
        $cause = if ($page.Problem) { $page.Problem } elseif ($page.Updated -cne $rule.source.pageUpdated) { "page updated on $($page.Updated)" } elseif ($page.Address -and $page.Address.TrimEnd('/') -ne ($rule.source.url -replace '\?.*$', '').TrimEnd('/')) { "moved to $($page.Address)" } else { '' }
        if ($cause) { [pscustomobject]@{ Rule = $rule.id; Written = $rule.source.pageUpdated; Cause = $cause; Url = $rule.source.url } }
    })
'{0} rules, {1} pages read, {2} rule(s) to review' -f $rules.Count, @($pages).Count, $review.Count
if ($review.Count -gt 0) { $review | ForEach-Object { '{0} ({1}): {2}' -f $_.Rule, $_.Written, $_.Cause; '    ' + $_.Url }; exit 2 }
exit 0
