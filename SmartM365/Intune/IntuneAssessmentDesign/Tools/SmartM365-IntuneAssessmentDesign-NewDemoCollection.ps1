#Requires -Version 7.5
<#
.SYNOPSIS
    Writes the fictitious Contoso collection used to try Smart Intune Assessment & Design.

.DESCRIPTION
    No network call and no tenant: the data comes from Tests\Fixtures\ContosoSource.json. With a
    password or a certificate, an encrypted archive (.iadenc) is written instead of a folder.

.EXAMPLE
    pwsh -File .\Tools\SmartM365-IntuneAssessmentDesign-NewDemoCollection.ps1 -Path C:\Temp\Contoso

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Security.SecureString]$ArchivePassword,
    [string]$CertificateThumbprint
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$root = Split-Path -Path $PSScriptRoot -Parent
foreach ($name in 'Core', 'Protection', 'Collect') { Import-Module (Join-Path $root "SmartM365.IntuneAssessmentDesign.$name.psm1") }

$protection = if ($CertificateThumbprint) { New-IadCertificateProtection -Thumbprint $CertificateThumbprint } elseif ($ArchivePassword) { New-IadPasswordProtection -Password $ArchivePassword } else { $null }
$target = Assert-IadOutputFolder -Path $Path
if ($null -ne $protection -and -not (Test-IadArchivePath -Path $target)) { $target += '.iadenc' }
$source = Read-IadJsonFile -Path (Join-Path $root 'Tests\Fixtures\ContosoSource.json')
Write-IadLog ('Fictitious collection written: {0}' -f (New-IadCollection -Source $source -Path $target -Protection $protection))
