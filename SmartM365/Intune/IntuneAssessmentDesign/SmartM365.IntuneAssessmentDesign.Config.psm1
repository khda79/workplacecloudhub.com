#Requires -Version 7.5
<#
.SYNOPSIS
    Configuration file of Smart Intune Assessment & Design: tenant profiles.

.DESCRIPTION
    SmartM365-IntuneAssessmentDesign.config.json, next to the tool, is created empty on first use and
    is never committed. Profiles are typed in it, or copied once from a file the user chooses.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

function Get-IadConfigPath { return (Join-Path $PSScriptRoot 'SmartM365-IntuneAssessmentDesign.config.json') }

function ConvertTo-IadTenantProfile {
    # Keeps the known fields only: a write setting of another tool is never copied.
    param([Parameter(Mandatory = $true)][string]$Name, [Parameter(Mandatory = $true)][psobject]$Source)
    if ($Name -cnotmatch '^[A-Za-z0-9][A-Za-z0-9_-]{0,39}$') { throw (New-IadException -Message "Tenant profile name '$Name' is not valid.") }
    $environment = [string](Get-IadObjectPropertyOrDefault $Source 'Environment' '')
    # A profile that does not say what it is gets the strict rules.
    if ($environment -notin 'Test', 'Production') { $environment = 'Production' }
    $mode = [string](Get-IadObjectPropertyOrDefault $Source 'AuthMode' 'Delegated')
    if ($mode -notin 'Certificate', 'Delegated') { throw (New-IadException -Message "Tenant profile '$Name': AuthMode must be Certificate or Delegated.") }
    return [pscustomobject][ordered]@{
        Name = $Name; Environment = $environment; AuthMode = $mode
        TenantId = [string](Get-IadObjectPropertyOrDefault $Source 'TenantId' '')
        ClientId = [string](Get-IadObjectPropertyOrDefault $Source 'ClientId' '')
        CertificateThumbprint = [string](Get-IadObjectPropertyOrDefault $Source 'CertificateThumbprint' '')
        RequireEncryption = ($environment -eq 'Production' -or [bool](Get-IadObjectPropertyOrDefault $Source 'RequireEncryption' $false))
    }
}

function Get-IadConfiguration {
    <#
    .SYNOPSIS
        Reads the configuration; creates it without any profile when it does not exist.
    #>
    param([string]$Path = (Get-IadConfigPath))
    if (-not (Test-Path -LiteralPath $Path)) { Save-IadJsonFile -Path $Path -InputObject ([ordered]@{ schemaVersion = 1; tenants = [ordered]@{} }) }
    $config = Read-IadJsonFile -Path $Path
    if ((Get-IadObjectPropertyOrDefault $config 'schemaVersion' 0) -ne 1 -or $null -eq $config.PSObject.Properties['tenants']) { throw (New-IadException -Message 'The configuration file is not valid.') }
    return $config
}

function Get-IadTenantProfile {
    param([Parameter(Mandatory = $true)][string]$Name, [string]$Path = (Get-IadConfigPath))
    $config = Get-IadConfiguration -Path $Path
    $entry = $config.tenants.PSObject.Properties[$Name]
    if ($null -eq $entry) { throw (New-IadException -Message "Tenant profile '$Name' does not exist in the configuration.") }
    return (ConvertTo-IadTenantProfile -Name $entry.Name -Source $entry.Value)
}

function Import-IadTenantProfile {
    <#
    .SYNOPSIS
        Copies profiles once from a file that has a "Tenants" list. No link is kept with that file.
        An existing profile is not replaced without -Force. Returns the names copied.
    #>
    param([Parameter(Mandatory = $true)][string]$SourcePath, [string[]]$Name, [switch]$Force, [string]$Path = (Get-IadConfigPath))
    $tenants = Get-IadObjectPropertyOrDefault (Read-IadJsonFile -Path $SourcePath) 'Tenants' $null
    if ($null -eq $tenants) { throw (New-IadException -Message 'This file has no tenant profile.') }
    $config = Get-IadConfiguration -Path $Path
    $wanted = if ($Name) { $Name } else { [string[]]@($tenants.PSObject.Properties | ForEach-Object { $_.Name }) }
    $copied = foreach ($item in $wanted) {
        $entry = $tenants.PSObject.Properties[$item]
        if ($null -eq $entry) { throw (New-IadException -Message "The file has no tenant profile '$item'.") }
        if ($config.tenants.PSObject.Properties[$item] -and -not $Force) { Write-IadLog "Tenant profile '$item' already exists: not replaced." -Level WARN; continue }
        $new = ConvertTo-IadTenantProfile -Name $item -Source $entry.Value | Select-Object -ExcludeProperty Name
        $config.tenants | Add-Member -NotePropertyName $item -NotePropertyValue $new -Force
        $item
    }
    Save-IadJsonFile -Path $Path -InputObject $config
    return , [string[]]@($copied)
}
Export-ModuleMember -Function Get-IadConfigPath, Get-IadConfiguration, Get-IadTenantProfile, Import-IadTenantProfile
