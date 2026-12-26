#Requires -Version 7.5
<#
.SYNOPSIS
    Writes a fictitious collection, Contoso or Fabrikam, used to try Smart Intune Assessment & Design.

.DESCRIPTION
    No network call and no tenant: the data comes from the folder Demo. With a
    password or a certificate, an encrypted archive (.iadenc) is written instead of a folder.

.EXAMPLE
    pwsh -File .\Tools\SmartM365-IntuneAssessmentDesign-NewDemoCollection.ps1 -Path C:\Temp\Contoso

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Path,
    [ValidateSet('Contoso', 'Fabrikam')][string]$Name = 'Contoso',
    [Security.SecureString]$ArchivePassword,
    [string]$CertificateThumbprint
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$root = Split-Path -Path $PSScriptRoot -Parent
foreach ($module in 'Core', 'Protection', 'Collect') { Import-Module (Join-Path $root "SmartM365.IntuneAssessmentDesign.$module.psm1") }

$protection = if ($CertificateThumbprint) { New-IadCertificateProtection -Thumbprint $CertificateThumbprint } elseif ($ArchivePassword) { New-IadPasswordProtection -Password $ArchivePassword } else { $null }
$target = Assert-IadOutputFolder -Path $Path
if ($null -ne $protection -and -not (Test-IadArchivePath -Path $target)) { $target += '.iadenc' }
$source = Read-IadJsonFile -Path (Join-Path $root "Demo\${Name}Source.json")
Write-IadLog ('Fictitious collection written: {0}' -f (New-IadCollection -Source $source -Path $target -Protection $protection))
