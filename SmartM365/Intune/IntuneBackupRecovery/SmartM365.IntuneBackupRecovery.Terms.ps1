#Requires -Version 7.5
<#
.SYNOPSIS
    Terms of use of Smart Intune Backup & Recovery: text, version and recorded acceptance.

.DESCRIPTION
    Dot-sourced by the backup and restore window and by the command line. The acceptance is a small
    file of the Windows user, on this computer only; nothing is sent. It never replaces the
    confirmations of a restore, a resume or a rollback: it comes in addition.

    When TERMS-OF-USE.md changes in substance, change its version and $script:IbrTermsVersion
    together: everyone is then asked again. A test compares the two.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

$script:IbrTermsVersion = '1.0'

function Get-IbrTermsVersion { return $script:IbrTermsVersion }

function Get-IbrTermsText {
    <#
    .SYNOPSIS
        Text of the terms for a window, without the Markdown marks.
    #>
    param([Parameter(Mandatory = $true)][string]$AppRoot)
    $path = Join-Path $AppRoot 'TERMS-OF-USE.md'
    $text = if (Test-Path -LiteralPath $path -PathType Leaf) { [IO.File]::ReadAllText($path) } else { '' }
    if ($text -notmatch ('(?m)^Version {0} ' -f [regex]::Escape($script:IbrTermsVersion))) { throw "The file 'TERMS-OF-USE.md' is missing or damaged. Copy the complete application folder again." }
    return ($text -replace "`r", '' -replace '(?m)^#+\s+', '' -replace '\*\*|`', '' -replace '(?m)^- ', '  -  ').Trim()
}

function Get-IbrTermsAcceptancePath {
    return (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SmartM365\IntuneBackupRecovery\terms-of-use.json')
}

function Test-IbrTermsAccepted {
    <#
    .SYNOPSIS
        True when this Windows user accepted this version of the terms. An unreadable file means no.
    #>
    param([string]$Path = (Get-IbrTermsAcceptancePath))
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    try { return ([string]([IO.File]::ReadAllText($Path) | ConvertFrom-Json -AsHashtable)['version'] -ceq $script:IbrTermsVersion) }
    catch { return $false }
}

function Save-IbrTermsAcceptance {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([string]$Path = (Get-IbrTermsAcceptancePath))
    if (-not $PSCmdlet.ShouldProcess($Path, 'Record the acceptance of the terms of use')) { return }
    [void][IO.Directory]::CreateDirectory((Split-Path -Path $Path -Parent))
    [IO.File]::WriteAllText($Path, (ConvertTo-Json -InputObject ([ordered]@{ version = $script:IbrTermsVersion; acceptedUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture) })))
}
