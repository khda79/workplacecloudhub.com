#Requires -Version 7.5
<#
.SYNOPSIS
    Runs the Smart Intune Backup & Recovery Pester tests (offline: no Graph request is sent).

.VERSION
    0.1.0

.EXAMPLE
    pwsh -NoProfile -ExecutionPolicy Bypass -File .\Tests\SmartM365-IntuneBackupRecovery-RunTests.ps1
#>
[CmdletBinding()]
param(
    [ValidateSet('None', 'Normal', 'Detailed', 'Diagnostic')][string]$Output = 'Normal'
)

$ErrorActionPreference = 'Stop'
$pester = Get-Module -ListAvailable -Name Pester | Where-Object { $_.Version -ge [version]'5.0.0' } | Sort-Object Version -Descending | Select-Object -First 1
if (-not $pester) {
    throw 'Pester 5 or later is required. Install it with: Install-Module Pester -MinimumVersion 5.0.0 -Scope CurrentUser -SkipPublisherCheck'
}
Import-Module $pester.Path -Force

$configuration = New-PesterConfiguration
$configuration.Run.Path = $PSScriptRoot
$configuration.Run.Exit = $true
$configuration.Output.Verbosity = $Output
Invoke-Pester -Configuration $configuration
