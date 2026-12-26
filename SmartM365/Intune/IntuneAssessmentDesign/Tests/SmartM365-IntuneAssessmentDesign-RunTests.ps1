#Requires -Version 7.5
<#
.SYNOPSIS
    Runs the offline tests, each file in its own process, at the same time.

.DESCRIPTION
    No tenant and no network. Needs Pester 5 or later. Set IAD_OPENXML_SDK to the folder of the Open
    XML SDK to add its validation; without it, this one test is skipped and counted as such.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param([string[]]$Name = @('Engine', 'Types', 'Tenant', 'Graph', 'Collection', 'Documents', 'Anonymize', 'IbrSource', 'Rules', 'Safety', 'Gui', 'GuiSmoke', 'CommandLine', 'CommandLineRefusal'))
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$Name = @($Name | ForEach-Object { $_ -split ',' } | Where-Object { $_ })
foreach ($item in $Name) { if (-not (Test-Path -LiteralPath (Join-Path $PSScriptRoot "$item.Tests.ps1"))) { throw "Unknown test file: $item" } }
$results = $Name | ForEach-Object -ThrottleLimit 8 -Parallel {
    $file = Join-Path $using:PSScriptRoot "$_.Tests.ps1"
    $code = "Import-Module Pester -MinimumVersion 5.0; `$c = New-PesterConfiguration; `$c.Run.Path = '$($file.Replace("'", "''"))'; `$c.Run.PassThru = `$true; `$c.Output.Verbosity = 'None'; `$r = Invoke-Pester -Configuration `$c; [ordered]@{ passed = `$r.PassedCount; failed = `$r.FailedCount + `$r.FailedBlocksCount + `$r.FailedContainersCount; skipped = `$r.SkippedCount; errors = @(`$r.Failed | ForEach-Object { `$_.ExpandedPath + ' : ' + (`$_.ErrorRecord | Out-String) }) + @(`$r.FailedContainers + `$r.FailedBlocks | Where-Object { `$_ } | ForEach-Object { `$_.ErrorRecord | Out-String }) } | ConvertTo-Json -Compress -Depth 4"
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -NonInteractive -Command $code 2>&1 | Out-String
    $line = ($text -split "`r?`n" | Where-Object { $_.StartsWith('{"passed"') } | Select-Object -Last 1)
    $result = if ($line) { $line | ConvertFrom-Json } else { [pscustomobject]@{ passed = 0; failed = 1; skipped = 0; errors = @($text) } }
    [pscustomobject]@{ Name = $_; Passed = $result.passed; Failed = $(if ($result.passed -eq 0 -and $result.failed -eq 0) { 1 } else { $result.failed }); Skipped = $result.skipped; Seconds = [Math]::Round($clock.Elapsed.TotalSeconds, 1); Errors = @($result.errors) }
}
$results | Sort-Object Name | Format-Table Name, Passed, Failed, Skipped, Seconds -AutoSize | Out-String | Write-Output
$results | ForEach-Object { $_.Errors } | ForEach-Object { $text = ([string]$_ -replace '\s+', ' '); if ($text.Length -gt 900) { $text.Substring(0, 900) + ' ...' } else { $text } } | Write-Output
$failed = ($results | Measure-Object Failed -Sum).Sum
'{0} passed, {1} failed, {2} skipped' -f ($results | Measure-Object Passed -Sum).Sum, $failed, ($results | Measure-Object Skipped -Sum).Sum
if ($failed -gt 0) { exit 1 }
