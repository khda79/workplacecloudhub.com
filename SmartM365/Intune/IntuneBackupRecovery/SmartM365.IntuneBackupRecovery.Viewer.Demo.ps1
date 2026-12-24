#Requires -Version 7.5
<#
.SYNOPSIS
    Writes the fictional backups of the viewer demonstration into a temporary folder.

.DESCRIPTION
    Started by the viewer with -Demo, in its own process: the viewer itself never runs a backup and
    never has a Graph transport. The tenant is simulated from the anonymized test fixture; no
    request leaves the computer. Writes three backups: encrypted with secrets, not encrypted, and
    not encrypted with one damaged file.

.VERSION
    0.4.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Folder,
    [Parameter(Mandatory = $true)][string]$DemoText
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ((Split-Path -Path (Split-Path -Path $Folder -Parent) -Leaf) -notlike 'SmartM365-IBR-Demo-*') { throw 'The demonstration writes only in its own temporary folder.' }
foreach ($file in 'Core', 'Catalog', 'Graph') { Import-Module (Join-Path $PSScriptRoot "SmartM365.IntuneBackupRecovery.$file.psm1") -Force }
Import-Module (Join-Path $PSScriptRoot 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Force
foreach ($file in 'Protection', 'Backup') { Import-Module (Join-Path $PSScriptRoot "SmartM365.IntuneBackupRecovery.$file.psm1") -Force }
Set-IbrLogSink -Sink { param($line, $level) [void]$line; [void]$level } -Console $false
Set-IbrLogPath -Path ''
Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
. (Join-Path $PSScriptRoot 'SmartM365.IntuneBackupRecovery.Demo.ps1')

$catalog = Import-IbrCatalog -Path (Join-Path $PSScriptRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
$tenant = $script:IbrDemoTenants['Demo-Contoso']
$common = @{ Catalog = $catalog; Types = @(Select-IbrCatalogType -Catalog $catalog); BackupRoot = $Folder; TenantId = $tenant.TenantId; TenantDisplayName = $tenant.DisplayName }
$now = [datetime]::UtcNow

# The simulated tenant refuses one list: these two backups are incomplete.
Initialize-IbrFakeWritableGraph
$damaged = Invoke-IbrBackup @common -Timestamp $now.AddDays(-14)
$file = @(Get-ChildItem -LiteralPath (Join-Path $damaged.Path 'CompliancePolicy') -Filter '*.json' | Where-Object Name -NotLike '*.assignments.json')[0].FullName
[IO.File]::AppendAllText($file, ' ')
[void](Invoke-IbrBackup @common -Timestamp $now.AddDays(-7))

Initialize-IbrDemoTenant
[void](Connect-IbrDemoTenant -Name 'Demo-Contoso')
$password = [Security.SecureString]::new()
foreach ($character in $DemoText.ToCharArray()) { $password.AppendChar($character) }
[void](Invoke-IbrBackup @common -Timestamp $now -Protection (New-IbrPasswordProtection -Password $password) -IncludeSecrets)
