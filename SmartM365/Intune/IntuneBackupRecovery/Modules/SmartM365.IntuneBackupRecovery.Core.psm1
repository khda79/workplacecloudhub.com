#Requires -Version 7.5
<#
.SYNOPSIS
    Core helpers for Smart Intune Backup & Recovery: logging, local configuration,
    tenant profiles, JSON files, object paths, file names and hashes.

.DESCRIPTION
    This module performs no network call. JSON is always parsed with
    ConvertFrom-Json -DateKind String so Graph timestamps are kept byte for byte
    instead of being converted to DateTime values and re-serialized differently.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

$script:IbrToolInfo = [pscustomobject]@{
    ToolName            = 'Smart Intune Backup & Recovery'
    ToolVersion         = '1.0.0'
    BackupSchemaVersion = 3
}

$script:IbrLogState = @{
    Path    = ''
    Sink    = $null
    Console = $true
}

#region Tool information

function Get-IbrToolInfo {
    [CmdletBinding()]
    param()
    return $script:IbrToolInfo
}

#endregion

#region Logging

function Format-IbrLogLines {
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [AllowEmptyString()][string]$Message = '',
        [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO',
        [datetime]$Timestamp = (Get-Date)
    )

    $stamp = $Timestamp.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)
    $prefix = if ($Level -eq 'INFO') { $stamp } else { '{0} [{1}]' -f $stamp, $Level }
    return @([regex]::Split([string]$Message, '\r?\n') | ForEach-Object { '{0} {1}' -f $prefix, $_ })
}

function Set-IbrLogSink {
    <#
    .SYNOPSIS
        Registers a scriptblock that receives every formatted log line (GUI log panel).
    #>
    [CmdletBinding()]
    param(
        [AllowNull()][scriptblock]$Sink,
        [bool]$Console = ($null -eq $Sink)
    )

    $script:IbrLogState.Sink = $Sink
    $script:IbrLogState.Console = $Console
}

function Set-IbrLogPath {
    [CmdletBinding()]
    param([AllowEmptyString()][string]$Path)
    $script:IbrLogState.Path = $Path
}

function Get-IbrLogPath {
    [CmdletBinding()]
    param()
    return [string]$script:IbrLogState.Path
}

function Initialize-IbrLog {
    <#
    .SYNOPSIS
        Creates the log directory, archives the previous log and keeps the newest archives.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Directory,
        [string]$BaseName = 'SmartM365-IntuneBackupRecovery',
        [ValidateRange(1, 1000)][int]$MaxFiles = 10
    )

    [IO.Directory]::CreateDirectory($Directory) | Out-Null
    $logPath = Join-Path -Path $Directory -ChildPath ($BaseName + '.log')
    if (Test-Path -LiteralPath $logPath -PathType Leaf) {
        $current = Get-Item -LiteralPath $logPath
        if ($current.Length -gt 0) {
            $archive = Join-Path -Path $Directory -ChildPath ('{0}-{1}.log' -f $BaseName, (Get-Date -Format 'yyyyMMdd-HHmmss'))
            if (Test-Path -LiteralPath $archive) {
                $archive = Join-Path -Path $Directory -ChildPath ('{0}-{1}-{2}.log' -f $BaseName, (Get-Date -Format 'yyyyMMdd-HHmmss'), ([guid]::NewGuid().ToString('N').Substring(0, 8)))
            }
            Move-Item -LiteralPath $logPath -Destination $archive
        }
    }

    $archives = @(Get-ChildItem -LiteralPath $Directory -Filter ($BaseName + '-*.log') -File | Sort-Object LastWriteTime -Descending)
    if ($archives.Count -gt $MaxFiles) {
        $archives | Select-Object -Skip $MaxFiles | Remove-Item -Force -ErrorAction SilentlyContinue
    }

    Set-IbrLogPath -Path $logPath
    return $logPath
}

function Write-IbrLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true, Position = 0)][AllowEmptyString()][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO',
        # Writes only to the log file (technical details such as stack traces).
        [switch]$FileOnly
    )

    $lines = Format-IbrLogLines -Message $Message -Level $Level
    $path = [string]$script:IbrLogState.Path
    if (-not [string]::IsNullOrWhiteSpace($path)) {
        $text = ($lines -join "`r`n") + "`r`n"
        for ($attempt = 1; $attempt -le 3; $attempt++) {
            try {
                [IO.File]::AppendAllText($path, $text, [Text.UTF8Encoding]::new($false))
                break
            }
            catch [IO.IOException] {
                Start-Sleep -Milliseconds (50 * $attempt)
            }
            catch {
                Write-Verbose ("Unable to write log file '{0}': {1}" -f $path, $_.Exception.Message)
                break
            }
        }
    }

    if ($FileOnly) { return }
    if ($null -ne $script:IbrLogState.Sink) {
        foreach ($line in $lines) {
            try { & $script:IbrLogState.Sink $line $Level } catch { Write-Verbose $_.Exception.Message }
        }
    }
    if ($script:IbrLogState.Console) {
        foreach ($line in $lines) { Microsoft.PowerShell.Utility\Write-Host $line }
    }
}

#endregion

#region JSON files

function ConvertFrom-IbrJson {
    <#
    .SYNOPSIS
        Parses JSON text without converting ISO timestamps to DateTime values.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Json)

    if ([string]::IsNullOrWhiteSpace($Json)) { return $null }
    return (ConvertFrom-Json -InputObject $Json -DateKind String -Depth 100 -NoEnumerate -ErrorAction Stop)
}

function ConvertTo-IbrJson {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)][AllowNull()]$InputObject,
        [switch]$Compress
    )
    return (ConvertTo-Json -InputObject $InputObject -Depth 100 -Compress:$Compress)
}

function Copy-IbrJsonValue {
    [CmdletBinding()]
    param([AllowNull()]$Value)

    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return $Value }
    return (ConvertFrom-IbrJson -Json (ConvertTo-IbrJson -InputObject $Value))
}

function Read-IbrJsonFile {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)

    try {
        return (ConvertFrom-IbrJson -Json ([IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)))
    }
    catch {
        throw ("Invalid JSON file '{0}': {1}" -f $Path, $_.Exception.Message)
    }
}

function Save-IbrJsonFile {
    <#
    .SYNOPSIS
        Writes JSON (UTF-8 without BOM) through a temporary file, so a reader never sees a partial file.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][AllowNull()]$InputObject
    )

    $directory = Split-Path -Path $Path -Parent
    if ($directory) { [IO.Directory]::CreateDirectory($directory) | Out-Null }
    $json = ConvertTo-IbrJson -InputObject $InputObject
    if ($PSCmdlet.ShouldProcess($Path, 'Write JSON file')) {
        $temporary = $Path + '.tmp'
        [IO.File]::WriteAllText($temporary, $json + "`r`n", [Text.UTF8Encoding]::new($false))
        Move-Item -LiteralPath $temporary -Destination $Path -Force
    }
}

#endregion

#region Configuration

function Merge-IbrObjectFromTemplate {
    <#
    .SYNOPSIS
        Adds properties missing from Target using Template, recursively, without
        overwriting existing values. Returns the dotted paths of added keys.

    .DESCRIPTION
        Properties named in DictionaryProperties hold user-keyed entries (tenant
        profiles). Their first template entry is the schema of every existing entry;
        template entries are only copied when the target has none.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter(Mandatory = $true)][psobject]$Target,
        [Parameter(Mandatory = $true)][psobject]$Template,
        [string]$Path = '',
        [string[]]$DictionaryProperties = @('Tenants')
    )

    $added = [Collections.Generic.List[string]]::new()
    foreach ($property in $Template.PSObject.Properties) {
        $name = $property.Name
        $childPath = if ($Path) { '{0}.{1}' -f $Path, $name } else { $name }
        $existing = $Target.PSObject.Properties[$name]
        if ($null -eq $existing) {
            $Target | Add-Member -NotePropertyName $name -NotePropertyValue (Copy-IbrJsonValue $property.Value)
            $added.Add($childPath)
            continue
        }

        $templateValue = $property.Value
        $targetValue = $existing.Value
        if ($templateValue -isnot [Management.Automation.PSCustomObject] -or $targetValue -isnot [Management.Automation.PSCustomObject]) { continue }

        if ($name -in $DictionaryProperties) {
            $entries = @($targetValue.PSObject.Properties)
            $prototypes = @($templateValue.PSObject.Properties)
            if ($entries.Count -eq 0) {
                foreach ($prototype in $prototypes) {
                    $targetValue | Add-Member -NotePropertyName $prototype.Name -NotePropertyValue (Copy-IbrJsonValue $prototype.Value)
                    $added.Add(('{0}.{1}' -f $childPath, $prototype.Name))
                }
                continue
            }
            if ($prototypes.Count -eq 0 -or $prototypes[0].Value -isnot [Management.Automation.PSCustomObject]) { continue }
            foreach ($entry in $entries) {
                if ($entry.Value -is [Management.Automation.PSCustomObject]) {
                    foreach ($key in (Merge-IbrObjectFromTemplate -Target $entry.Value -Template $prototypes[0].Value -Path ('{0}.{1}' -f $childPath, $entry.Name) -DictionaryProperties $DictionaryProperties)) { $added.Add($key) }
                }
            }
            continue
        }

        foreach ($key in (Merge-IbrObjectFromTemplate -Target $targetValue -Template $templateValue -Path $childPath -DictionaryProperties $DictionaryProperties)) { $added.Add($key) }
    }
    return [string[]]$added.ToArray()
}

function Import-IbrConfiguration {
    <#
    .SYNOPSIS
        Loads the local configuration, creating it from the committed template when missing
        and adding keys missing from the template without overwriting local values.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$ConfigPath,
        [Parameter(Mandatory = $true)][string]$TemplatePath
    )

    if (-not (Test-Path -LiteralPath $TemplatePath -PathType Leaf)) { throw "Configuration template not found: $TemplatePath" }
    $template = Read-IbrJsonFile -Path $TemplatePath

    if (-not (Test-Path -LiteralPath $ConfigPath -PathType Leaf)) {
        Copy-Item -LiteralPath $TemplatePath -Destination $ConfigPath -ErrorAction Stop
        Write-IbrLog "Created local configuration from template: $ConfigPath"
        return (Read-IbrJsonFile -Path $ConfigPath)
    }

    $config = Read-IbrJsonFile -Path $ConfigPath
    $added = @(Merge-IbrObjectFromTemplate -Target $config -Template $template)
    if ($added.Count -gt 0) {
        Save-IbrJsonFile -Path $ConfigPath -InputObject $config -Confirm:$false
        Write-IbrLog ("Configuration keys added from template: {0}" -f ($added -join ', '))
    }
    return $config
}

function Resolve-IbrPath {
    <#
    .SYNOPSIS
        Expands {{AppRoot}}, {{MyDocuments}} (Documents folder of the current user, wherever Windows
        keeps it) and environment variables, and roots relative paths on BaseDirectory.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [AllowEmptyString()][AllowNull()][string]$Path,
        [Parameter(Mandatory = $true)][string]$BaseDirectory
    )

    if ([string]::IsNullOrWhiteSpace($Path)) { return '' }
    $expanded = $Path.Replace('{{AppRoot}}', $BaseDirectory)
    if ($expanded.Contains('{{MyDocuments}}')) {
        $documents = [Environment]::GetFolderPath('MyDocuments')
        # A service account may have no Documents folder.
        if (-not $documents) { $documents = [Environment]::GetFolderPath('LocalApplicationData') }
        $expanded = $expanded.Replace('{{MyDocuments}}', $documents)
    }
    $expanded = [Environment]::ExpandEnvironmentVariables($expanded)
    if (-not [IO.Path]::IsPathRooted($expanded)) { $expanded = Join-Path -Path $BaseDirectory -ChildPath $expanded }
    return [IO.Path]::GetFullPath($expanded)
}

function Test-IbrPathInside {
    <#
    .SYNOPSIS
        Returns $true when Path is Parent or a folder below Parent.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][string]$Parent)

    $child = [IO.Path]::GetFullPath($Path).TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar
    $root = [IO.Path]::GetFullPath($Parent).TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar
    return $child.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)
}

function Test-IbrGuid {
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowEmptyString()][string]$Value)
    $parsed = [guid]::Empty
    return [guid]::TryParse([string]$Value, [ref]$parsed)
}

function Test-IbrIdentifierGuid {
    <#
    .SYNOPSIS
        Returns why a value is not a usable GUID identifier, or an empty string when it is.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowEmptyString()][string]$Value)

    if ($Value -notmatch '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$') { return 'not a GUID in the form 00000000-0000-0000-0000-000000000000.' }
    if (@($Value.Replace('-', '').ToLowerInvariant().ToCharArray() | Select-Object -Unique).Count -le 2) { return 'placeholder GUID.' }
    return ''
}

function Test-IbrTenantIdentifier {
    <#
    .SYNOPSIS
        Returns why a TenantId is unusable (not a GUID or a domain, or a placeholder), or an empty string.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowEmptyString()][string]$Value)

    $text = ([string]$Value).Trim()
    if (-not $text) { return 'empty value.' }
    if ($text -match '[<>{}\[\]\s]' -or $text -match '^(x+|\?+|tenant[-_ ]?id|your[-_ ].*|changeme|todo|tbd|placeholder|none|null)$') { return 'placeholder value.' }
    if ($text -match '^[0-9a-fA-F-]{36}$') { $issue = Test-IbrIdentifierGuid -Value $text; if ($issue) { return $issue } else { return '' } }
    if ($text -notmatch '^(?=.{4,253}$)([A-Za-z0-9]([A-Za-z0-9-]{0,61}[A-Za-z0-9])?\.)+[A-Za-z]{2,63}$') { return 'expected a tenant GUID or a domain such as tenant.onmicrosoft.com.' }
    $labels = $text.ToLowerInvariant().Split('.')
    if ($labels[-1] -in @('example', 'test', 'invalid', 'localhost') -or @($labels | Where-Object { $_ -in @('contoso', 'fabrikam', 'northwindtraders', 'adventure-works', 'example', 'yourtenant', 'tenant') }).Count -gt 0) {
        return 'fictional or documentation domain.'
    }
    return ''
}

function Get-IbrTenantProfile {
    <#
    .SYNOPSIS
        Returns the validated tenant profile selected by -Tenant.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Config,
        [Parameter(Mandatory = $true)][string]$Tenant
    )

    $tenants = $Config.PSObject.Properties['Tenants']
    if ($null -eq $tenants -or $null -eq $tenants.Value) { throw 'Configuration error: the Tenants section is missing.' }
    $entry = $tenants.Value.PSObject.Properties[$Tenant]
    if ($null -eq $entry) {
        throw ("Configuration error: tenant profile '{0}' was not found. Known profiles: {1}" -f $Tenant, (@($tenants.Value.PSObject.Properties.Name) -join ', '))
    }

    $value = $entry.Value
    $read = { param($name) $property = $value.PSObject.Properties[$name]; if ($null -eq $property -or $null -eq $property.Value) { '' } else { ([string]$property.Value).Trim() } }
    $tenantId = & $read 'TenantId'
    $clientId = & $read 'ClientId'
    $thumbprint = (& $read 'CertificateThumbprint').Replace(' ', '').ToUpperInvariant()
    $authMode = & $read 'AuthMode'
    $signIn = & $read 'DelegatedSignIn'
    if (-not $signIn) { $signIn = 'Auto' }
    $environment = & $read 'Environment'

    if ($authMode -notin @('Delegated', 'Certificate')) { throw ("Configuration error: tenant '{0}' AuthMode must be Delegated or Certificate." -f $Tenant) }
    if ($signIn -notin @('Auto', 'Wam', 'Browser', 'DeviceCode')) { throw ("Configuration error: tenant '{0}' DelegatedSignIn must be Auto, Wam, Browser or DeviceCode." -f $Tenant) }
    # A profile without an explicit environment is treated as Production: the safe default for future writes.
    if (-not $environment) { $environment = 'Production' }
    if ($environment -notin @('Test', 'Production')) { throw ("Configuration error: tenant '{0}' Environment must be Test or Production." -f $Tenant) }
    if (-not $tenantId) { throw ("Configuration error: tenant '{0}' requires TenantId (GUID or primary domain)." -f $Tenant) }
    $tenantIssue = Test-IbrTenantIdentifier -Value $tenantId
    if ($tenantIssue) { throw ("Configuration error: tenant '{0}' TenantId '{1}' is invalid: {2}" -f $Tenant, $tenantId, $tenantIssue) }
    if ($authMode -eq 'Certificate') {
        foreach ($required in @(@('ClientId', $clientId), @('CertificateThumbprint', $thumbprint))) {
            if (-not $required[1]) { throw ("Configuration error: tenant '{0}' uses certificate authentication and requires {1}." -f $Tenant, $required[0]) }
        }
    }
    if ($authMode -eq 'Delegated' -and $signIn -eq 'Browser' -and -not $clientId) {
        throw ("Configuration error: tenant '{0}' uses DelegatedSignIn=Browser, which requires the ClientId of your own app registration." -f $Tenant)
    }
    if ($clientId) {
        $clientIssue = Test-IbrIdentifierGuid -Value $clientId
        if ($clientIssue) { throw ("Configuration error: tenant '{0}' ClientId '{1}' is invalid: {2}" -f $Tenant, $clientId, $clientIssue) }
    }
    if ($thumbprint -and $thumbprint -notmatch '^[0-9A-F]{40}$') { throw ("Configuration error: tenant '{0}' CertificateThumbprint must contain 40 hexadecimal characters." -f $Tenant) }
    $usage = & $read 'Usage'
    if (-not $usage) { $usage = 'BackupAndRestore' }
    if ($usage -notin @('BackupOnly', 'BackupAndRestore')) { throw ("Configuration error: tenant '{0}' Usage must be BackupOnly or BackupAndRestore." -f $Tenant) }
    $requireEncryptionText = & $read 'RequireEncryption'
    $requireEncryption = $false
    if ($requireEncryptionText -and -not [bool]::TryParse($requireEncryptionText, [ref]$requireEncryption)) { throw ("Configuration error: tenant '{0}' RequireEncryption must be true or false." -f $Tenant) }
    $backupEncryption = & $read 'BackupEncryption'
    if ($backupEncryption -and $backupEncryption -notin @('None', 'Password', 'Certificate')) { throw ("Configuration error: tenant '{0}' BackupEncryption must be None, Password or Certificate." -f $Tenant) }
    if ($requireEncryption -and $backupEncryption -eq 'None') { throw ("Configuration error: tenant '{0}' requires encrypted backups (RequireEncryption): BackupEncryption cannot be None." -f $Tenant) }
    # Opt-in of the live validation campaigns: an application (certificate) sign-in that may write to a test tenant.
    $allowCertificateWriteText = & $read 'AllowCertificateWrite'
    $allowCertificateWrite = $false
    if ($allowCertificateWriteText -and -not [bool]::TryParse($allowCertificateWriteText, [ref]$allowCertificateWrite)) { throw ("Configuration error: tenant '{0}' AllowCertificateWrite must be true or false." -f $Tenant) }
    if ($allowCertificateWrite -and ($authMode -ne 'Certificate' -or $environment -ne 'Test' -or $usage -ne 'BackupAndRestore' -or -not (Test-IbrGuid $tenantId))) { throw ("Configuration error: tenant '{0}' AllowCertificateWrite=true needs AuthMode=Certificate, Environment=Test, Usage=BackupAndRestore and a TenantId that is a GUID." -f $Tenant) }
    $intuneRelease = & $read 'IntuneServiceRelease'
    if ($intuneRelease -and $intuneRelease -notmatch '^\d{4}$') { throw ("Configuration error: tenant '{0}' IntuneServiceRelease must have 4 digits (Tenant status of the Intune admin center, for example 2611)." -f $Tenant) }
    $intuneReleaseChecked = & $read 'IntuneServiceReleaseCheckedUtc'
    $intuneReleaseCheckedDate = [datetime]::MinValue
    if ($intuneReleaseChecked -and -not [datetime]::TryParse($intuneReleaseChecked, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$intuneReleaseCheckedDate)) { throw ("Configuration error: tenant '{0}' IntuneServiceReleaseCheckedUtc must be a date (yyyy-MM-dd)." -f $Tenant) }
    if ($intuneReleaseChecked -and -not $intuneRelease) { throw ("Configuration error: tenant '{0}' IntuneServiceReleaseCheckedUtc needs IntuneServiceRelease." -f $Tenant) }
    $warningText = & $read 'CertificateExpiryWarningDays'
    $warningDays = 30
    if ($warningText -and (-not [int]::TryParse($warningText, [ref]$warningDays) -or $warningDays -lt 0 -or $warningDays -gt 365)) { throw ("Configuration error: tenant '{0}' CertificateExpiryWarningDays must be a number of days from 0 to 365." -f $Tenant) }

    return [pscustomobject]@{
        Name                  = $Tenant
        TenantId              = $tenantId
        TenantIdKind          = if (Test-IbrGuid $tenantId) { 'Guid' } else { 'Domain' }
        AuthMode              = $authMode
        DelegatedSignIn       = $signIn
        ClientId              = $clientId
        CertificateThumbprint = $thumbprint
        CertificateExpiryWarningDays = $warningDays
        Environment           = $environment
        # BackupOnly: a source tenant that is never written (no plan, restore or rollback; the
        # Graph session is read only whatever the sign-in mode).
        Usage                 = $usage
        RequireEncryption     = $requireEncryption
        # Live validation campaigns only (Test-IbrApplicationWriteAllowed); the command line and the window never write with a certificate.
        AllowCertificateWrite = $allowCertificateWrite
        # Default encryption of this profile's backups ('' = Backup.Encryption of the configuration).
        BackupEncryption      = $backupEncryption
        # Intune service release entered by hand (Tenant status page); '' = Unknown. Checked date: when it was read there.
        IntuneServiceRelease  = $intuneRelease
        IntuneServiceReleaseCheckedUtc = $(if ($intuneReleaseChecked) { $intuneReleaseCheckedDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture) } else { '' })
        Description          = & $read 'Description'
    }
}

function ConvertTo-IbrInteractiveProfile {
    <#
    .SYNOPSIS
        Copy of a tenant profile that signs in interactively with the account of an administrator, without
        its app registration: the application id and the certificate are not used. The tenant, the
        environment, the usage (BackupOnly) and the encryption rules stay those of the profile.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$TenantProfile)
    $copy = $TenantProfile.PSObject.Copy()
    foreach ($pair in @(@('AuthMode', 'Delegated'), @('DelegatedSignIn', 'Wam'), @('ClientId', ''), @('CertificateThumbprint', ''), @('AllowCertificateWrite', $false))) { $copy | Add-Member -NotePropertyName $pair[0] -NotePropertyValue $pair[1] -Force }
    return $copy
}

function Get-IbrTenantProfileUsage {
    <#
    .SYNOPSIS
        Usage of a tenant profile: BackupOnly or BackupAndRestore (the default).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$TenantProfile)
    $property = $TenantProfile.PSObject.Properties['Usage']
    if ($null -eq $property -or -not [string]$property.Value) { return 'BackupAndRestore' }
    return [string]$property.Value
}

function Test-IbrTenantProfileEncryptionRequired {
    <#
    .SYNOPSIS
        True when backups of this tenant profile must be encrypted: RequireEncryption=true.
        A Production profile without it is encrypted by default; a backup without encryption
        needs an explicit acceptance of the risks (Assert-IbrUnencryptedBackup).
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][psobject]$TenantProfile)
    $property = $TenantProfile.PSObject.Properties['RequireEncryption']
    return ($null -ne $property -and [bool]$property.Value)
}

function Get-IbrUnencryptedBackupRisk {
    <#
    .SYNOPSIS
        Risks of a backup without encryption, shown before they are accepted (window and command line).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param()
    'Anyone who can open the backup folder can read the whole configuration: scripts, security policies, network names, groups and assignments.'
    'A script or a policy can contain a password that somebody wrote in it: it is then readable too.'
    'If the folder is synchronized (OneDrive, for example), shared or copied, each copy is readable as well.'
    'A deliberate change of the files cannot be detected, and a restore would send it to Intune.'
}

function Assert-IbrUnencryptedBackup {
    <#
    .SYNOPSIS
        Refuses a backup without encryption when the profile forbids it (RequireEncryption), or when
        the tenant is a Production one and the risks were not accepted for this run.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$TenantProfile, [switch]$Accepted)
    if (Test-IbrTenantProfileEncryptionRequired -TenantProfile $TenantProfile) { throw ("Tenant profile '{0}' requires encrypted backups (RequireEncryption is true in the configuration): choose Password or Certificate encryption." -f $TenantProfile.Name) }
    $environment = $TenantProfile.PSObject.Properties['Environment']
    # A profile without an environment counts as Production.
    $production = $null -eq $environment -or [string]$environment.Value -ne 'Test'
    if ($production -and -not $Accepted) { throw ("Tenant profile '{0}' is a Production tenant: a backup without encryption needs -AcceptUnencryptedBackup, once its risks are accepted. {1}" -f $TenantProfile.Name, (@(Get-IbrUnencryptedBackupRisk) -join ' ')) }
    Write-IbrLog ("Backup without encryption, tenant profile '{0}'{1}. {2}" -f $TenantProfile.Name, $(if ($Accepted) { ', risks accepted' } else { '' }), (@(Get-IbrUnencryptedBackupRisk) -join ' ')) -Level WARN
}

function Resolve-IbrBackupEncryption {
    <#
    .SYNOPSIS
        Encryption of a new backup: the requested kind (-Encryption or the window), else the
        BackupEncryption of the tenant profile, else Backup.Encryption, else None. A profile
        that requires encryption never gets None: an explicit None is refused. For it and for a
        Production profile, a None that only comes from the configuration default becomes Password
        (asked at run time, never stored). An explicit None of a Production profile is returned:
        the risks must then be accepted (Assert-IbrUnencryptedBackup).
    #>
    [CmdletBinding()]
    param(
        [psobject]$Config,
        [Parameter(Mandatory = $true)][psobject]$TenantProfile,
        [string]$Requested = ''
    )
    $source = 'Default'
    $kind = 'None'
    $profileKind = $TenantProfile.PSObject.Properties['BackupEncryption']
    $backupSection = if ($null -ne $Config -and $null -ne $Config.PSObject.Properties['Backup']) { $Config.Backup } else { $null }
    $configKind = if ($null -ne $backupSection -and $null -ne $backupSection.PSObject.Properties['Encryption']) { [string]$backupSection.Encryption } else { '' }
    if ($Requested) { $kind = $Requested; $source = 'Requested' }
    elseif ($null -ne $profileKind -and [string]$profileKind.Value) { $kind = [string]$profileKind.Value; $source = 'Profile' }
    elseif ($configKind) { $kind = $configKind; $source = 'Configuration' }
    if ($kind -notin @('None', 'Password', 'Certificate')) { throw "Configuration error: Backup.Encryption must be None, Password or Certificate (found '$kind')." }
    $required = Test-IbrTenantProfileEncryptionRequired -TenantProfile $TenantProfile
    $explicit = $source -in @('Requested', 'Profile')
    if ($required -and $explicit -and $kind -eq 'None') { Assert-IbrUnencryptedBackup -TenantProfile $TenantProfile }
    $environment = $TenantProfile.PSObject.Properties['Environment']
    if ($kind -eq 'None' -and -not $explicit -and ($required -or $null -eq $environment -or [string]$environment.Value -ne 'Test')) {
        $kind = 'Password'
        $source = 'Required'
    }
    return [pscustomobject]@{ Kind = $kind; Source = $source; Required = $required }
}

function Test-IbrTenantProfileWritable {
    <#
    .SYNOPSIS
        Returns an empty string when restore and rollback may write to this tenant profile, or
        the reason they may not.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$TenantProfile)
    if ((Get-IbrTenantProfileUsage -TenantProfile $TenantProfile) -eq 'BackupOnly') { return ("Tenant profile '{0}' is BackupOnly: it is a backup source and is never written (no plan, restore or rollback)." -f $TenantProfile.Name) }
    if ([string]$TenantProfile.AuthMode -ne 'Delegated') { return ("Tenant profile '{0}' signs in with a certificate, which is read only: restore and rollback need an administrator who signs in (AuthMode=Delegated, or an interactive sign-in)." -f $TenantProfile.Name) }
    return ''
}

function Test-IbrApplicationWriteAllowed {
    <#
    .SYNOPSIS
        Returns an empty string when an application (certificate) sign-in may write to this tenant
        profile, or the reason it may not. Used by the live validation campaigns only.
    .DESCRIPTION
        Needs AllowCertificateWrite=true, AuthMode=Certificate, Environment=Test, Usage=BackupAndRestore,
        a TenantId GUID equal to ConfirmTenant and a ClientId. Refused when a Production or BackupOnly
        profile of the configuration targets the same tenant, or names its tenant by domain (it cannot
        be proved to be another tenant).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)][psobject]$TenantProfile,
        [Parameter(Mandatory = $true)][psobject]$Config,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$ConfirmTenant
    )
    $name = [string]$TenantProfile.Name
    $optIn = $TenantProfile.PSObject.Properties['AllowCertificateWrite']
    if ([string]$TenantProfile.AuthMode -ne 'Certificate') { return ("Tenant profile '{0}' does not sign in with a certificate." -f $name) }
    if ((Get-IbrTenantProfileUsage -TenantProfile $TenantProfile) -eq 'BackupOnly') { return ("Tenant profile '{0}' is BackupOnly: it is never written." -f $name) }
    if ([string]$TenantProfile.Environment -ne 'Test') { return ("Tenant profile '{0}' is not Environment=Test: an application sign-in never writes to it." -f $name) }
    if ($null -eq $optIn -or $optIn.Value -isnot [bool] -or -not $optIn.Value) { return ("Tenant profile '{0}' signs in with a certificate, which is read only: AllowCertificateWrite is not true." -f $name) }
    $target = [guid]::Empty
    $confirmed = [guid]::Empty
    if (-not [guid]::TryParse([string]$TenantProfile.TenantId, [ref]$target) -or $target -eq [guid]::Empty) { return ("Tenant profile '{0}' needs a TenantId that is a GUID before an application sign-in may write." -f $name) }
    if (-not [guid]::TryParse($ConfirmTenant, [ref]$confirmed) -or $confirmed -ne $target) { return ("Tenant profile '{0}' targets tenant {1}, not the confirmed tenant {2}." -f $name, $target, $(if ($ConfirmTenant) { $ConfirmTenant } else { '(none)' })) }
    if (Test-IbrIdentifierGuid -Value ([string]$TenantProfile.ClientId)) { return ("Tenant profile '{0}' needs a valid ClientId before an application sign-in may write." -f $name) }
    $tenants = $Config.PSObject.Properties['Tenants']
    if ($null -eq $tenants -or $null -eq $tenants.Value) { return 'The configuration has no Tenants section: the protected tenants are unknown.' }
    foreach ($entryName in @($tenants.Value.PSObject.Properties.Name)) {
        try { $entry = Get-IbrTenantProfile -Config $Config -Tenant $entryName }
        catch { return ("Tenant profile '{0}' cannot be read, so the protected tenants are unknown: {1}" -f $entryName, $_.Exception.Message) }
        if ($entry.Environment -ne 'Production' -and $entry.Usage -ne 'BackupOnly') { continue }
        $protected = [guid]::Empty
        if (-not [guid]::TryParse([string]$entry.TenantId, [ref]$protected)) { return ("Protected profile '{0}' names its tenant by domain: give its TenantId as a GUID, so it can be told from the write target." -f $entryName) }
        if ($protected -eq $target) { return ("Tenant profile '{0}' targets the tenant of the protected profile '{1}' (Production or BackupOnly): never written." -f $name, $entryName) }
    }
    return ''
}

#endregion

#region Object paths

# Segments of the paths already split: the same few paths are read on every object of a backup.
$script:IbrPathSegments = [Collections.Hashtable]::new([StringComparer]::Ordinal)

function Split-IbrObjectPath {
    <#
    .SYNOPSIS
        Splits a catalog path such as 'a.b[].c' or '@odata.type' into segments.
    #>
    [CmdletBinding()]
    [OutputType([object[]])]
    param([Parameter(Mandatory = $true)][string]$Path)

    $segments = [Collections.Generic.List[object]]::new()
    foreach ($match in [regex]::Matches($Path, '@odata\.[A-Za-z]+(\[\])?|[^.]+')) {
        $token = $match.Value
        $isArray = $token.EndsWith('[]')
        $name = if ($isArray) { $token.Substring(0, $token.Length - 2) } else { $token }
        if (-not $name) { throw "Invalid object path '$Path'." }
        $segments.Add([pscustomobject]@{ Name = $name; IsArray = $isArray })
    }
    if ($segments.Count -eq 0) { throw "Invalid object path '$Path'." }
    return $segments.ToArray()
}

function Get-IbrPathValue {
    <#
    .SYNOPSIS
        Returns every existing value at a catalog path, with its concrete path (a.b[0].c).
        Missing properties and null intermediate values return nothing.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowNull()]$InputObject,
        [Parameter(Mandatory = $true)][string]$Path
    )

    $segments = $script:IbrPathSegments[$Path]
    if ($null -eq $segments) { $segments = @(Split-IbrObjectPath -Path $Path); if ($script:IbrPathSegments.Count -lt 5000) { $script:IbrPathSegments[$Path] = $segments } }
    $current = [Collections.Generic.List[object]]::new()
    $current.Add([pscustomobject]@{ Value = $InputObject; Path = '' })

    foreach ($segment in $segments) {
        $next = [Collections.Generic.List[object]]::new()
        foreach ($node in $current) {
            if ($null -eq $node.Value -or $node.Value -is [string] -or $node.Value -is [ValueType]) { continue }
            $property = $node.Value.PSObject.Properties[$segment.Name]
            if ($null -eq $property) { continue }
            $childPath = if ($node.Path) { '{0}.{1}' -f $node.Path, $segment.Name } else { $segment.Name }
            if ($segment.IsArray) {
                if ($null -eq $property.Value) { continue }
                $index = 0
                foreach ($element in @($property.Value)) {
                    $next.Add([pscustomobject]@{ Value = $element; Path = ('{0}[{1}]' -f $childPath, $index) })
                    $index++
                }
            }
            else {
                $next.Add([pscustomobject]@{ Value = $property.Value; Path = $childPath })
            }
        }
        $current = $next
    }
    return $current.ToArray()
}

function Split-IbrConcretePath {
    <#
    .SYNOPSIS
        Splits a concrete path such as 'a.b[0].c' or 'roleScopeTagIds[1]' into property names
        and array indexes, in order.
    #>
    [CmdletBinding()]
    [OutputType([object[]])]
    param([Parameter(Mandatory = $true)][string]$Path)

    $steps = [Collections.Generic.List[object]]::new()
    foreach ($match in [regex]::Matches($Path, '@odata\.[A-Za-z]+|\[(\d+)\]|[^.\[\]]+')) {
        if ($match.Groups[1].Success) { $steps.Add([pscustomobject]@{ Index = [int]$match.Groups[1].Value; Name = '' }) }
        else { $steps.Add([pscustomobject]@{ Index = -1; Name = $match.Value }) }
    }
    if ($steps.Count -eq 0) { throw "Invalid concrete path '$Path'." }
    return $steps.ToArray()
}

function Set-IbrPathValue {
    <#
    .SYNOPSIS
        Sets the value at a concrete path (as returned by Get-IbrPathValue). The path must exist,
        except its last property, which is added when missing. Returns $true when the value was set.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory = $true)]$InputObject,
        [Parameter(Mandatory = $true)][string]$Path,
        [AllowNull()]$Value
    )

    $steps = @(Split-IbrConcretePath -Path $Path)
    $current = $InputObject
    for ($index = 0; $index -lt $steps.Count - 1; $index++) {
        $step = $steps[$index]
        if ($null -eq $current) { return $false }
        if ($step.Index -ge 0) {
            if ($current -isnot [Collections.IList] -or $step.Index -ge $current.Count) { return $false }
            $current = $current[$step.Index]
        }
        else {
            if ($current -is [string] -or $current -is [ValueType]) { return $false }
            $property = $current.PSObject.Properties[$step.Name]
            if ($null -eq $property) { return $false }
            $current = $property.Value
        }
    }
    $last = $steps[-1]
    if ($null -eq $current) { return $false }
    if ($last.Index -ge 0) {
        if ($current -isnot [Collections.IList] -or $last.Index -ge $current.Count) { return $false }
        $current[$last.Index] = $Value
        return $true
    }
    if ($current -is [string] -or $current -is [ValueType]) { return $false }
    if ($current.PSObject.Properties[$last.Name]) { $current.($last.Name) = $Value }
    else { $current | Add-Member -NotePropertyName $last.Name -NotePropertyValue $Value }
    return $true
}

function Remove-IbrObjectProperty {
    <#
    .SYNOPSIS
        Removes properties (catalog path syntax, 'a.b[].c') from an object in place.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory = $true)]$InputObject, [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Path)

    foreach ($entry in $Path) {
        if (-not $entry) { continue }
        $segments = @(Split-IbrObjectPath -Path $entry)
        $parents = @([pscustomobject]@{ Value = $InputObject; Path = '' })
        if ($segments.Count -gt 1) {
            $parentPath = ($segments[0..($segments.Count - 2)] | ForEach-Object { if ($_.IsArray) { $_.Name + '[]' } else { $_.Name } }) -join '.'
            $parents = @(Get-IbrPathValue -InputObject $InputObject -Path $parentPath)
        }
        $last = $segments[-1].Name
        foreach ($parent in $parents) {
            $target = $parent.Value
            if ($null -eq $target -or $target -is [string] -or $target -is [ValueType]) { continue }
            if ($target.PSObject.Properties[$last] -and $PSCmdlet.ShouldProcess($entry, 'Remove property')) { $target.PSObject.Properties.Remove($last) }
        }
    }
}

function Get-IbrPropertyText {
    <#
    .SYNOPSIS
        Returns the value at a simple path as a string, or an empty string.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()]$InputObject, [Parameter(Mandatory = $true)][string]$Path)

    $segments = $script:IbrPathSegments[$Path]
    if ($null -eq $segments) { $segments = @(Split-IbrObjectPath -Path $Path); if ($script:IbrPathSegments.Count -lt 5000) { $script:IbrPathSegments[$Path] = $segments } }
    # Same result as Get-IbrPathValue, without its lists: this runs several times for every object of an opened backup.
    $value = $InputObject
    foreach ($segment in $segments) {
        if ($segment.IsArray) {
            $values = @(Get-IbrPathValue -InputObject $InputObject -Path $Path)
            if ($values.Count -eq 0 -or $null -eq $values[0].Value) { return '' }
            return [string]$values[0].Value
        }
        if ($null -eq $value -or $value -is [string] -or $value -is [ValueType]) { return '' }
        $property = $value.PSObject.Properties[$segment.Name]
        if ($null -eq $property) { return '' }
        $value = $property.Value
    }
    if ($null -eq $value) { return '' }
    return [string]$value
}

function Get-IbrNameProperty {
    <#
    .SYNOPSIS
        Property that holds the name of an Intune object. A company portal profile is named by
        profileName; its displayName is the organization name shown to the users.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()]$InputObject)
    foreach ($name in @('profileName', 'displayName')) { if ($null -ne $InputObject -and $null -ne $InputObject.PSObject.Properties[$name]) { return $name } }
    return 'name'
}

function Get-IbrObjectDisplayName {
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()]$InputObject)

    foreach ($name in @('profileName', 'displayName', 'name', 'fileName')) {
        $text = Get-IbrPropertyText -InputObject $InputObject -Path $name
        if ($text) { return $text }
    }
    return (Get-IbrPropertyText -InputObject $InputObject -Path 'id')
}

#endregion

#region Files

function Get-IbrSafeFileName {
    <#
    .SYNOPSIS
        Returns a file-name-safe version of Name, shortened to MaxLength characters.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [AllowEmptyString()][AllowNull()][string]$Name,
        [ValidateRange(8, 200)][int]$MaxLength = 60
    )

    $text = ([string]$Name).Normalize([Text.NormalizationForm]::FormD)
    $builder = [Text.StringBuilder]::new()
    foreach ($character in $text.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($character) -eq [Globalization.UnicodeCategory]::NonSpacingMark) { continue }
        if ($character -match '[A-Za-z0-9._-]') { [void]$builder.Append($character) } else { [void]$builder.Append('_') }
    }
    $safe = [regex]::Replace($builder.ToString(), '_{2,}', '_').Trim('_', '.', ' ')
    if (-not $safe) { $safe = 'unnamed' }
    if ($safe.Length -gt $MaxLength) { $safe = $safe.Substring(0, $MaxLength).TrimEnd('_', '.') }
    if ($safe -match '^(CON|PRN|AUX|NUL|COM\d|LPT\d)$') { $safe = '_' + $safe }
    return $safe
}

function Get-IbrFileSha256 {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Path)
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToUpperInvariant()
}

function Get-IbrRelativePath {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Root, [Parameter(Mandatory = $true)][string]$Path)
    return [IO.Path]::GetRelativePath($Root, $Path).Replace('\', '/')
}

#endregion

#region Backup content

# The files of a backup, read from its folder or from an archive opened in memory. Files gives, for the
# relative path of each file ('/' separators, any case), its full path (folder) or its zip entry (archive).

function New-IbrBackupContent {
    param([Parameter(Mandatory = $true)][string]$Root)
    return [pscustomobject]@{ Root = $Root; InMemory = $false; Files = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase); Names = [Collections.Generic.List[string]]::new(); Archive = $null; Buffer = $null; Sizes = @{}; Json = @{}; JsonSize = 0L; Parsed = @{} }
}

# A file up to this size is read at once; the JSON files already read are kept up to the second limit.
$script:IbrContentReadLimit = 16MB
$script:IbrContentKeepLimit = 256MB
# From this number of files, the files are read, hashed and parsed by several threads.
$script:IbrContentParallelFrom = 400
$script:IbrContentThreads = [Math]::Min(4, [Environment]::ProcessorCount)
# Runs in a thread, without any module. Only a parsed object is returned: a file that is not a JSON
# object goes back as it was read, and is parsed (or refused) like in a small backup.
$script:IbrContentWorker = @'
param($Files, $Wipe, $Results)
foreach ($file in $Files) {
    try {
        # Not '$bytes = if ...': the bytes would go one by one through the pipeline, ten times slower.
        if ($null -ne $file.Bytes) { $bytes = $file.Bytes } else { $bytes = [IO.File]::ReadAllBytes($file.Path) }
        $result = [pscustomobject]@{ Name = $file.Name; Hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)); Parsed = $null; Bytes = $null }
        if ($file.Json) {
            try {
                $text = [IO.StreamReader]::new([IO.MemoryStream]::new($bytes), [Text.Encoding]::UTF8).ReadToEnd()
                $value = ConvertFrom-Json -InputObject $text -DateKind String -Depth 100 -NoEnumerate -ErrorAction Stop
                if ($value -is [Management.Automation.PSCustomObject]) { $result.Parsed = $value }
            }
            catch { $result.Parsed = $null }
            if ($null -eq $result.Parsed) { $result.Bytes = $bytes }
        }
        if ($Wipe -and $null -eq $result.Bytes) { [Array]::Clear($bytes) }
        $Results[$file.Name] = $result
    }
    catch { continue }
}
'@

function Get-IbrFolderContent {
    <#
    .SYNOPSIS
        Lists once the files of a backup folder, hidden files included. Nothing is read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    $content = New-IbrBackupContent -Root $Path
    $prefix = $Path.TrimEnd('\', '/') + '\'
    foreach ($file in @(Get-ChildItem -LiteralPath $Path -File -Recurse -Force)) {
        $full = $file.FullName
        $relative = if ($full.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { $full.Substring($prefix.Length).Replace('\', '/') } else { Get-IbrRelativePath -Root $Path -Path $full }
        $content.Names.Add($relative)
        $content.Files[$relative] = $full
        $content.Sizes[$relative] = $file.Length
    }
    return $content
}

function Get-IbrContentFile {
    <#
    .SYNOPSIS
        Returns the file at a relative path (full path or zip entry), or nothing when it does not
        exist or is outside the backup.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Content, [Parameter(Mandatory = $true)][AllowEmptyString()][string]$RelativePath)
    $file = $null
    if ($Content.Files.TryGetValue($RelativePath, [ref]$file)) { return $file }
    # Another spelling of the path ('a\b', 'a/./b').
    $full = Join-Path $Content.Root $RelativePath
    if (-not (Test-IbrPathInside -Path $full -Parent $Content.Root)) { return $null }
    if ($Content.Files.TryGetValue((Get-IbrRelativePath -Root $Content.Root -Path $full), [ref]$file)) { return $file }
    if (-not $Content.InMemory -and (Test-Path -LiteralPath $full -PathType Leaf)) { return $full }
    return $null
}

function Read-IbrContentParallel {
    <#
    .SYNOPSIS
        Reads, hashes and parses the files of a backup with several threads. Fills Hash and the
        parsed objects of the content. A file missing from Hash was not read: the caller reads it.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Content, [Parameter(Mandatory = $true)][AllowEmptyString()][string[]]$RelativePath, [Parameter(Mandatory = $true)]$Hash)
    $names = [Collections.Generic.List[string]]::new()
    foreach ($name in $RelativePath) { if ($Content.Sizes.ContainsKey($name) -and $Content.Sizes[$name] -le $script:IbrContentReadLimit) { $names.Add($name) } }
    $pool = [runspacefactory]::CreateRunspacePool(1, $script:IbrContentThreads)
    $active = [Collections.Generic.Queue[object]]::new()
    try {
        $pool.Open()
        $next = 0
        while ($next -lt $names.Count -or $active.Count -gt 0) {
            if ($next -lt $names.Count -and $active.Count -lt 2 * $script:IbrContentThreads) {
                $files = [Collections.Generic.List[object]]::new()
                for ($end = [Math]::Min($next + 200, $names.Count); $next -lt $end; $next++) {
                    $name = $names[$next]
                    $file = $Content.Files[$name]
                    $bytes = $null
                    # The entries of a zip are read by one thread only.
                    if ($Content.InMemory) { $bytes = Read-IbrContentEntry -Entry $file; $file = '' }
                    $files.Add([pscustomobject]@{ Name = $name; Path = $file; Bytes = $bytes; Json = $name.EndsWith('.json', [StringComparison]::OrdinalIgnoreCase) })
                }
                $results = @{}
                $worker = [powershell]::Create()
                $worker.RunspacePool = $pool
                [void]$worker.AddScript($script:IbrContentWorker).AddArgument($files).AddArgument($Content.InMemory).AddArgument($results)
                $active.Enqueue([pscustomobject]@{ Worker = $worker; Handle = $worker.BeginInvoke(); Results = $results })
                continue
            }
            # Short waits: an opening that is stopped by the window stops here.
            while (-not $active.Peek().Handle.AsyncWaitHandle.WaitOne(200)) { continue }
            $done = $active.Dequeue()
            try {
                [void]$done.Worker.EndInvoke($done.Handle)
                foreach ($result in $done.Results.Values) {
                    $Hash[$result.Name] = $result.Hash
                    if ($null -ne $result.Parsed) { $Content.Parsed[$result.Name] = $result.Parsed }
                    elseif ($null -ne $result.Bytes) { $Content.Json[$result.Name] = $result.Bytes; $Content.JsonSize += $result.Bytes.Length }
                }
            }
            finally { $done.Worker.Dispose() }
        }
    }
    catch { Write-Verbose ('Backup files read by one thread: {0}' -f $_.Exception.Message) }
    finally {
        foreach ($left in $active) { $left.Worker.Stop(); $left.Worker.Dispose() }
        $pool.Dispose()
    }
}

function Read-IbrContentEntry {
    param([Parameter(Mandatory = $true)]$Entry)
    $bytes = [byte[]]::new($Entry.Length)
    $stream = $Entry.Open()
    try { $stream.ReadExactly($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
    return , $bytes
}

function Get-IbrContentSha256 {
    <#
    .SYNOPSIS
        Returns the SHA256 of files of a backup, by relative path; an empty text for a file that
        cannot be read. With -KeepJson the JSON files read here are kept: what is loaded afterwards
        is what was checked, and no file is read twice.
    #>
    [OutputType([Collections.Generic.Dictionary[string, string]])]
    param([Parameter(Mandatory = $true)][psobject]$Content, [Parameter(Mandatory = $true)][AllowEmptyCollection()][AllowEmptyString()][string[]]$RelativePath, [switch]$KeepJson)
    $hashes = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::OrdinalIgnoreCase)
    if ($KeepJson -and $RelativePath.Count -ge $script:IbrContentParallelFrom -and $script:IbrContentThreads -gt 1) { Read-IbrContentParallel -Content $Content -RelativePath $RelativePath -Hash $hashes }
    foreach ($name in $RelativePath) {
        if ($hashes.ContainsKey($name)) { continue }
        $file = Get-IbrContentFile -Content $Content -RelativePath $name
        if ($null -eq $file) { continue }
        $hash = ''
        try {
            $bytes = $null
            if ($Content.Sizes.ContainsKey($name) -and $Content.Sizes[$name] -le $script:IbrContentReadLimit) {
                if ($Content.InMemory) { $bytes = Read-IbrContentEntry -Entry $file } else { $bytes = [IO.File]::ReadAllBytes($file) }
                $hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
                if ($KeepJson -and $name.EndsWith('.json', [StringComparison]::OrdinalIgnoreCase) -and ($Content.JsonSize + $bytes.Length) -le $script:IbrContentKeepLimit) { $Content.Json[$name] = $bytes; $Content.JsonSize += $bytes.Length }
                elseif ($Content.InMemory) { [Array]::Clear($bytes) }
            }
            else {
                $stream = if ($file -is [string]) { [IO.File]::OpenRead($file) } else { $file.Open() }
                try { $hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($stream)) } finally { $stream.Dispose() }
            }
        }
        catch { $hash = '' }
        $hashes[$name] = $hash
    }
    return , $hashes
}

function Read-IbrContentJson {
    <#
    .SYNOPSIS
        Parses a JSON file of a backup. A file kept by Get-IbrContentSha256 is used once, then
        released (and overwritten when it comes from an encrypted archive).
    #>
    param([Parameter(Mandatory = $true)][psobject]$Content, [Parameter(Mandatory = $true)][string]$RelativePath)
    if ($Content.Parsed.ContainsKey($RelativePath)) {
        $value = $Content.Parsed[$RelativePath]
        $Content.Parsed.Remove($RelativePath)
        return $value
    }
    $File = Get-IbrContentFile -Content $Content -RelativePath $RelativePath
    if ($null -eq $File) { throw "File not found in the backup: $RelativePath" }
    if ($Content.Json.ContainsKey($RelativePath)) {
        $bytes = $Content.Json[$RelativePath]
        $Content.Json.Remove($RelativePath)
        $Content.JsonSize -= $bytes.Length
        try {
            # Like a file read from the disk: UTF-8, with or without a byte order mark.
            $reader = [IO.StreamReader]::new([IO.MemoryStream]::new($bytes), [Text.Encoding]::UTF8)
            return (ConvertFrom-IbrJson -Json $reader.ReadToEnd())
        }
        catch { throw ("Invalid JSON file '{0}': {1}" -f $(if ($File -is [string]) { $File } else { $File.FullName }), $_.Exception.Message) }
        finally { if ($Content.InMemory) { [Array]::Clear($bytes) } }
    }
    if ($File -is [string]) { return (Read-IbrJsonFile -Path $File) }
    try {
        $reader = [IO.StreamReader]::new($File.Open(), [Text.Encoding]::UTF8)
        try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
        return (ConvertFrom-IbrJson -Json $text)
    }
    catch { throw ("Invalid JSON file '{0}': {1}" -f $File.FullName, $_.Exception.Message) }
}

function Close-IbrBackupContent {
    <#
    .SYNOPSIS
        Releases an archive opened in memory and overwrites its decrypted content.
    #>
    param([AllowNull()][psobject]$Content)
    if ($null -eq $Content) { return }
    if ($null -ne $Content.Archive) { $Content.Archive.Dispose() }
    if ($null -ne $Content.Buffer) { [Security.Cryptography.CryptographicOperations]::ZeroMemory($Content.Buffer) }
    if ($Content.InMemory) { foreach ($bytes in $Content.Json.Values) { [Array]::Clear($bytes) } }
    $Content.Json.Clear()
    $Content.Parsed.Clear()
    $Content.Files.Clear()
}

#endregion

#region Intune service release

function New-IbrIntuneServiceRelease {
    <#
    .SYNOPSIS
        Intune service release metadata of a tenant (e.g. 2611, as the Tenant status page of the
        Intune admin center shows it). No documented Graph API returns it: the value is entered
        by hand (Source Manual) or Unknown. Source Graph is kept for a documented API later.
        Returns intuneServiceRelease, intuneServiceReleaseSource, intuneServiceReleaseDetectedAtUtc
        and intuneServiceReleaseStatus; an empty release gives Unknown.
    #>
    [CmdletBinding()]
    param(
        [AllowEmptyString()][string]$Release = '',
        [ValidateSet('Graph', 'Manual')][string]$Source = 'Manual',
        [datetime]$DetectedAtUtc = [datetime]::UtcNow
    )
    $Release = $Release.Trim()
    if (-not $Release) {
        return [pscustomobject][ordered]@{ intuneServiceRelease = $null; intuneServiceReleaseSource = 'Unknown'; intuneServiceReleaseDetectedAtUtc = $null; intuneServiceReleaseStatus = 'Unknown' }
    }
    if ($Release -notmatch '^\d{4}$') { throw ("Intune service release '{0}' is not valid: give the 4 digits shown in Tenant administration > Tenant status (for example 2611)." -f $Release) }
    return [pscustomobject][ordered]@{
        intuneServiceRelease              = $Release
        intuneServiceReleaseSource        = $Source
        intuneServiceReleaseDetectedAtUtc = $DetectedAtUtc.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
        intuneServiceReleaseStatus        = 'Available'
    }
}

function Test-IbrIntuneServiceRelease {
    <#
    .SYNOPSIS
        Checks the four Intune service release fields of a manifest (or of a value from
        New-IbrIntuneServiceRelease). Returns the problems found.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([AllowNull()]$InputObject)
    $problems = [Collections.Generic.List[string]]::new()
    if ($null -eq $InputObject) { return [string[]]@('Intune service release metadata is missing.') }
    $names = @('intuneServiceRelease', 'intuneServiceReleaseSource', 'intuneServiceReleaseDetectedAtUtc', 'intuneServiceReleaseStatus')
    foreach ($name in $names) { if ($null -eq $InputObject.PSObject.Properties[$name]) { $problems.Add("$name is missing.") } }
    if ($problems.Count -gt 0) { return [string[]]$problems.ToArray() }
    $release = $InputObject.intuneServiceRelease
    $source = [string]$InputObject.intuneServiceReleaseSource
    $detected = $InputObject.intuneServiceReleaseDetectedAtUtc
    $status = [string]$InputObject.intuneServiceReleaseStatus
    if ($status -notin @('Available', 'Unknown')) { $problems.Add("intuneServiceReleaseStatus '$status' must be Available or Unknown.") }
    if ($source -notin @('Graph', 'Manual', 'Unknown')) { $problems.Add("intuneServiceReleaseSource '$source' must be Graph, Manual or Unknown.") }
    if ($status -eq 'Available') {
        if ([string]$release -notmatch '^\d{4}$') { $problems.Add('intuneServiceRelease must have 4 digits when its status is Available.') }
        if ($source -eq 'Unknown') { $problems.Add('intuneServiceReleaseSource cannot be Unknown when the release is Available.') }
        $parsed = [datetime]::MinValue
        if (-not [datetime]::TryParse([string]$detected, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$parsed)) { $problems.Add('intuneServiceReleaseDetectedAtUtc must be a date when the release is Available.') }
    }
    elseif ($status -eq 'Unknown') {
        if ($null -ne $release -or $source -ne 'Unknown' -or $null -ne $detected) { $problems.Add('An Unknown Intune service release has no value, no date and the source Unknown.') }
    }
    return [string[]]$problems.ToArray()
}

function Compare-IbrIntuneServiceRelease {
    <#
    .SYNOPSIS
        Compares the Intune service release of the backup (source) with the target's. Same,
        Different or Unknown (either side not known). A difference is a warning only: it never
        blocks a restore.
    #>
    [CmdletBinding()]
    param([AllowNull()]$Source, [AllowNull()]$Target)
    $describe = {
        param($value)
        if ($null -eq $value -or [string](Get-IbrObjectPropertyOrDefaultCore $value 'intuneServiceReleaseStatus') -ne 'Available') { return [pscustomobject][ordered]@{ release = $null; source = 'Unknown'; detectedAtUtc = $null; status = 'Unknown' } }
        [pscustomobject][ordered]@{ release = [string]$value.intuneServiceRelease; source = [string]$value.intuneServiceReleaseSource; detectedAtUtc = [string]$value.intuneServiceReleaseDetectedAtUtc; status = 'Available' }
    }
    $sourceInfo = & $describe $Source
    $targetInfo = & $describe $Target
    $comparison = if ($sourceInfo.status -ne 'Available' -or $targetInfo.status -ne 'Available') { 'Unknown' } elseif ($sourceInfo.release -eq $targetInfo.release) { 'Same' } else { 'Different' }
    $message = switch ($comparison) {
        'Same' { 'Intune service release {0} in the backup and in the target.' -f $sourceInfo.release }
        'Different' { 'Intune service release differs: backup {0}, target {1}. Settings that changed between these releases may restore differently; check the restored objects. The restore is not blocked.' -f $sourceInfo.release, $targetInfo.release }
        default { 'Intune service release not compared: backup {0}, target {1}.' -f $(if ($sourceInfo.release) { $sourceInfo.release } else { 'Unknown' }), $(if ($targetInfo.release) { $targetInfo.release } else { 'Unknown' }) }
    }
    return [pscustomobject][ordered]@{ source = $sourceInfo; target = $targetInfo; comparison = $comparison; message = $message }
}

function Get-IbrObjectPropertyOrDefaultCore {
    param($InputObject, [string]$Name, $Default = $null)
    if ($null -eq $InputObject) { return $Default }
    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $property) { return $Default }
    return $property.Value
}

#endregion

Export-ModuleMember -Function @(
    'Get-IbrToolInfo',
    'Format-IbrLogLines', 'Set-IbrLogSink', 'Set-IbrLogPath', 'Get-IbrLogPath', 'Initialize-IbrLog', 'Write-IbrLog',
    'ConvertFrom-IbrJson', 'ConvertTo-IbrJson', 'Copy-IbrJsonValue', 'Read-IbrJsonFile', 'Save-IbrJsonFile',
    'Merge-IbrObjectFromTemplate', 'Import-IbrConfiguration', 'Resolve-IbrPath', 'Test-IbrPathInside',
    'Test-IbrGuid', 'Test-IbrIdentifierGuid', 'Test-IbrTenantIdentifier', 'Get-IbrTenantProfile', 'ConvertTo-IbrInteractiveProfile', 'Test-IbrTenantProfileWritable', 'Test-IbrApplicationWriteAllowed', 'Get-IbrTenantProfileUsage', 'Test-IbrTenantProfileEncryptionRequired', 'Get-IbrUnencryptedBackupRisk', 'Assert-IbrUnencryptedBackup', 'Resolve-IbrBackupEncryption',
    'Split-IbrObjectPath', 'Get-IbrPathValue', 'Get-IbrPropertyText', 'Get-IbrObjectDisplayName', 'Get-IbrNameProperty',
    'Split-IbrConcretePath', 'Set-IbrPathValue', 'Remove-IbrObjectProperty',
    'Get-IbrSafeFileName', 'Get-IbrFileSha256', 'Get-IbrRelativePath',
    'New-IbrBackupContent', 'Get-IbrFolderContent', 'Get-IbrContentFile', 'Get-IbrContentSha256', 'Read-IbrContentJson', 'Close-IbrBackupContent',
    'New-IbrIntuneServiceRelease', 'Test-IbrIntuneServiceRelease', 'Compare-IbrIntuneServiceRelease'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBm5GJj9S9RnKd0
# g65zFVLeHFmWbP1pv8/6auDjb5SOuKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
# s0Q4yPEDH+JoMA0GCSqGSIb3DQEBCwUAME4xHjAcBgNVBAMMFXdvcmtwbGFjZWNs
# b3VkaHViLmNvbTEsMCoGCSqGSIb3DQEJARYdY29udGFjdEB3b3JrcGxhY2VjbG91
# ZGh1Yi5jb20wHhcNMjYwNzEzMDgyMjM1WhcNMjkwNzEzMDgzMjI5WjBOMR4wHAYD
# VQQDDBV3b3JrcGxhY2VjbG91ZGh1Yi5jb20xLDAqBgkqhkiG9w0BCQEWHWNvbnRh
# Y3RAd29ya3BsYWNlY2xvdWRodWIuY29tMIIBojANBgkqhkiG9w0BAQEFAAOCAY8A
# MIIBigKCAYEAse6XztERSyHn9DVqj8Rdv0qjc5owqvgAIGaYxBmfiQuoM48Fo4Xt
# 1ovi9brLUtf55G4XgthNPCoanxfCRRg30IVRxaDfdPXJzYmgsM5tXlsuNU49lE7E
# PJk3+jEOgSCt8NKzmVPKpNRG0NmK0a8wm12cceYZOZlSYE0+ZtT6wy5PQQjMUqIx
# XnGjt4H0nfgZZa7D4FyARKOVg/Xr9sUq5jIn3zszvg4jjeb4b0DKJtfbHukhWc2Y
# oVFgswxVBXCWIaBnfF/cjqMfK/CaToT2trVb4hG4qcQ31s1nR4keoRaOw/vyd6ap
# rEtCsT22N/Jx0dz7fIo1tVyvIaVcHdN9LW3chn0en0OKZ6Ke1OH9wf2prl4KA6Ww
# VzrAZrOlXTAItdK7D9kKO/HeJd4PZvO53oy1LdmMGLSz3OLB9e5q7yo8rfqi5Ka9
# KzM2CrSzz1yphn/H90wz7Q2pm4FIlWdcj86A/0kmhYg+5Wqqbg1drrPXu4nEBwWN
# /dzoGtKZKHTdAgMBAAGjgZYwgZMwDgYDVR0PAQH/BAQDAgeAMBMGA1UdJQQMMAoG
# CCsGAQUFBwMDMD8GA1UdEQQ4MDaBHWNvbnRhY3RAd29ya3BsYWNlY2xvdWRodWIu
# Y29tghV3b3JrcGxhY2VjbG91ZGh1Yi5jb20wDAYDVR0TAQH/BAIwADAdBgNVHQ4E
# FgQUXIOOADQM78XfPAncirgCECedg9gwDQYJKoZIhvcNAQELBQADggGBADhZUB2R
# 5J/Jw030xodhEWeCQ0vnJRaiEsjOxuArQREKH3lCrQ3UsUVl292d6LnQUSTH/jF7
# rovEZ+JN2GQ/LCrXRaCuwCEGZKzlSEbtYWhfwDyj6GpIPq8Y4SeXyjdq4/rrI1bm
# iTK4Sq7EoBlGJuX6l2nfvx1tTioSr11FoDfllJR7EYawRj9hBFJ0gG0b2SuYZMgW
# gaDKefcnJDmOwcRNAZUII0ss8EeyANukWSkNN5ILZ+iKDpQgZxgDLPTiRguCyx45
# PI5wrVTjV/pR7IrtSIfq8UladlrSZJyyDn3NV2ATvIZ6wNxbTmPFcE0uMg/EYzwd
# Tek+CgXL3TxUKeldJM4YDWPimNBRhOPXzBDiOQIj6WNswt/KM1oDLnA00CNtciPN
# dn+dXlneMvTEUah9wyt8o8tkLpoBw+KN+Bq/K0O1qPtS7umi70l45pPiej+mwbwq
# ztcaoVD7a8ggHP1Vdp/rnafM4GtyCAE6b7U9Yzgvp1/a1kh7XffmqVhRRjCCBY0w
# ggR1oAMCAQICEA6bGI750C3n79tQ4ghAGFowDQYJKoZIhvcNAQEMBQAwZTELMAkG
# A1UEBhMCVVMxFTATBgNVBAoTDERpZ2lDZXJ0IEluYzEZMBcGA1UECxMQd3d3LmRp
# Z2ljZXJ0LmNvbTEkMCIGA1UEAxMbRGlnaUNlcnQgQXNzdXJlZCBJRCBSb290IENB
# MB4XDTIyMDgwMTAwMDAwMFoXDTMxMTEwOTIzNTk1OVowYjELMAkGA1UEBhMCVVMx
# FTATBgNVBAoTDERpZ2lDZXJ0IEluYzEZMBcGA1UECxMQd3d3LmRpZ2ljZXJ0LmNv
# bTEhMB8GA1UEAxMYRGlnaUNlcnQgVHJ1c3RlZCBSb290IEc0MIICIjANBgkqhkiG
# 9w0BAQEFAAOCAg8AMIICCgKCAgEAv+aQc2jeu+RdSjwwIjBpM+zCpyUuySE98orY
# WcLhKac9WKt2ms2uexuEDcQwH/MbpDgW61bGl20dq7J58soR0uRf1gU8Ug9SH8ae
# FaV+vp+pVxZZVXKvaJNwwrK6dZlqczKU0RBEEC7fgvMHhOZ0O21x4i0MG+4g1ckg
# HWMpLc7sXk7Ik/ghYZs06wXGXuxbGrzryc/NrDRAX7F6Zu53yEioZldXn1RYjgwr
# t0+nMNlW7sp7XeOtyU9e5TXnMcvak17cjo+A2raRmECQecN4x7axxLVqGDgDEI3Y
# 1DekLgV9iPWCPhCRcKtVgkEy19sEcypukQF8IUzUvK4bA3VdeGbZOjFEmjNAvwjX
# WkmkwuapoGfdpCe8oU85tRFYF/ckXEaPZPfBaYh2mHY9WV1CdoeJl2l6SPDgohIb
# Zpp0yt5LHucOY67m1O+SkjqePdwA5EUlibaaRBkrfsCUtNJhbesz2cXfSwQAzH0c
# lcOP9yGyshG3u3/y1YxwLEFgqrFjGESVGnZifvaAsPvoZKYz0YkH4b235kOkGLim
# dwHhD5QMIR2yVCkliWzlDlJRR3S+Jqy2QXXeeqxfjT/JvNNBERJb5RBQ6zHFynIW
# IgnffEx1P2PsIV/EIFFrb7GrhotPwtZFX50g/KEexcCPorF+CiaZ9eRpL5gdLfXZ
# qbId5RsCAwEAAaOCATowggE2MA8GA1UdEwEB/wQFMAMBAf8wHQYDVR0OBBYEFOzX
# 44LScV1kTN8uZz/nupiuHA9PMB8GA1UdIwQYMBaAFEXroq/0ksuCMS1Ri6enIZ3z
# bcgPMA4GA1UdDwEB/wQEAwIBhjB5BggrBgEFBQcBAQRtMGswJAYIKwYBBQUHMAGG
# GGh0dHA6Ly9vY3NwLmRpZ2ljZXJ0LmNvbTBDBggrBgEFBQcwAoY3aHR0cDovL2Nh
# Y2VydHMuZGlnaWNlcnQuY29tL0RpZ2lDZXJ0QXNzdXJlZElEUm9vdENBLmNydDBF
# BgNVHR8EPjA8MDqgOKA2hjRodHRwOi8vY3JsMy5kaWdpY2VydC5jb20vRGlnaUNl
# cnRBc3N1cmVkSURSb290Q0EuY3JsMBEGA1UdIAQKMAgwBgYEVR0gADANBgkqhkiG
# 9w0BAQwFAAOCAQEAcKC/Q1xV5zhfoKN0Gz22Ftf3v1cHvZqsoYcs7IVeqRq7IviH
# GmlUIu2kiHdtvRoU9BNKei8ttzjv9P+Aufih9/Jy3iS8UgPITtAq3votVs/59Pes
# MHqai7Je1M/RQ0SbQyHrlnKhSLSZy51PpwYDE3cnRNTnf+hZqPC/Lwum6fI0POz3
# A8eHqNJMQBk1RmppVLC4oVaO7KTVPeix3P0c2PR3WlxUjG/voVA9/HYJaISfb8rb
# II01YBwCA8sgsKxYoA5AY8WYIsGyWfVVa88nq2x2zm8jLfR+cWojayL/ErhULSd+
# 2DrZ8LaHlv1b0VysGMNNn3O3AamfV6peKOK5lDCCBrQwggScoAMCAQICEA3HrFcF
# /yGZLkBDIgw6SYYwDQYJKoZIhvcNAQELBQAwYjELMAkGA1UEBhMCVVMxFTATBgNV
# BAoTDERpZ2lDZXJ0IEluYzEZMBcGA1UECxMQd3d3LmRpZ2ljZXJ0LmNvbTEhMB8G
# A1UEAxMYRGlnaUNlcnQgVHJ1c3RlZCBSb290IEc0MB4XDTI1MDUwNzAwMDAwMFoX
# DTM4MDExNDIzNTk1OVowaTELMAkGA1UEBhMCVVMxFzAVBgNVBAoTDkRpZ2lDZXJ0
# LCBJbmMuMUEwPwYDVQQDEzhEaWdpQ2VydCBUcnVzdGVkIEc0IFRpbWVTdGFtcGlu
# ZyBSU0E0MDk2IFNIQTI1NiAyMDI1IENBMTCCAiIwDQYJKoZIhvcNAQEBBQADggIP
# ADCCAgoCggIBALR4MdMKmEFyvjxGwBysddujRmh0tFEXnU2tjQ2UtZmWgyxU7UNq
# EY81FzJsQqr5G7A6c+Gh/qm8Xi4aPCOo2N8S9SLrC6Kbltqn7SWCWgzbNfiR+2fk
# HUiljNOqnIVD/gG3SYDEAd4dg2dDGpeZGKe+42DFUF0mR/vtLa4+gKPsYfwEu7EE
# bkC9+0F2w4QJLVSTEG8yAR2CQWIM1iI5PHg62IVwxKSpO0XaF9DPfNBKS7Zazch8
# NF5vp7eaZ2CVNxpqumzTCNSOxm+SAWSuIr21Qomb+zzQWKhxKTVVgtmUPAW35xUU
# FREmDrMxSNlr/NsJyUXzdtFUUt4aS4CEeIY8y9IaaGBpPNXKFifinT7zL2gdFpBP
# 9qh8SdLnEut/GcalNeJQ55IuwnKCgs+nrpuQNfVmUB5KlCX3ZA4x5HHKS+rqBvKW
# xdCyQEEGcbLe1b8Aw4wJkhU1JrPsFfxW1gaou30yZ46t4Y9F20HHfIY4/6vHespY
# MQmUiote8ladjS/nJ0+k6MvqzfpzPDOy5y6gqztiT96Fv/9bH7mQyogxG9QEPHrP
# V6/7umw052AkyiLA6tQbZl1KhBtTasySkuJDpsZGKdlsjg4u70EwgWbVRSX1Wd4+
# zoFpp4Ra+MlKM2baoD6x0VR4RjSpWM8o5a6D8bpfm4CLKczsG7ZrIGNTAgMBAAGj
# ggFdMIIBWTASBgNVHRMBAf8ECDAGAQH/AgEAMB0GA1UdDgQWBBTvb1NK6eQGfHrK
# 4pBW9i/USezLTjAfBgNVHSMEGDAWgBTs1+OC0nFdZEzfLmc/57qYrhwPTzAOBgNV
# HQ8BAf8EBAMCAYYwEwYDVR0lBAwwCgYIKwYBBQUHAwgwdwYIKwYBBQUHAQEEazBp
# MCQGCCsGAQUFBzABhhhodHRwOi8vb2NzcC5kaWdpY2VydC5jb20wQQYIKwYBBQUH
# MAKGNWh0dHA6Ly9jYWNlcnRzLmRpZ2ljZXJ0LmNvbS9EaWdpQ2VydFRydXN0ZWRS
# b290RzQuY3J0MEMGA1UdHwQ8MDowOKA2oDSGMmh0dHA6Ly9jcmwzLmRpZ2ljZXJ0
# LmNvbS9EaWdpQ2VydFRydXN0ZWRSb290RzQuY3JsMCAGA1UdIAQZMBcwCAYGZ4EM
# AQQCMAsGCWCGSAGG/WwHATANBgkqhkiG9w0BAQsFAAOCAgEAF877FoAc/gc9EXZx
# ML2+C8i1NKZ/zdCHxYgaMH9Pw5tcBnPw6O6FTGNpoV2V4wzSUGvI9NAzaoQk97fr
# PBtIj+ZLzdp+yXdhOP4hCFATuNT+ReOPK0mCefSG+tXqGpYZ3essBS3q8nL2UwM+
# NMvEuBd/2vmdYxDCvwzJv2sRUoKEfJ+nN57mQfQXwcAEGCvRR2qKtntujB71WPYA
# gwPyWLKu6RnaID/B0ba2H3LUiwDRAXx1Neq9ydOal95CHfmTnM4I+ZI2rVQfjXQA
# 1WSjjf4J2a7jLzWGNqNX+DF0SQzHU0pTi4dBwp9nEC8EAqoxW6q17r0z0noDjs6+
# BFo+z7bKSBwZXTRNivYuve3L2oiKNqetRHdqfMTCW/NmKLJ9M+MtucVGyOxiDf06
# VXxyKkOirv6o02OoXN4bFzK0vlNMsvhlqgF2puE6FndlENSmE+9JGYxOGLS/D284
# NHNboDGcmWXfwXRy4kbu4QFhOm0xJuF2EZAOk5eCkhSxZON3rGlHqhpB/8MluDez
# ooIs8CVnrpHMiD2wL40mm53+/j7tFaxYKIqL0Q4ssd8xHZnIn/7GELH3IdvG2XlM
# 9q7WP/UwgOkw/HQtyRN62JK4S1C8uw3PdBunvAZapsiI5YKdvlarEvf8EA+8hcpS
# M9LHJmyrxaFtoza2zNaQ9k+5t1wwggbtMIIE1aADAgECAhAIT9wzT35FTtvDD4/5
# khg1MA0GCSqGSIb3DQEBCwUAMGkxCzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdp
# Q2VydCwgSW5jLjFBMD8GA1UEAxM4RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3Rh
# bXBpbmcgUlNBNDA5NiBTSEEyNTYgMjAyNSBDQTEwHhcNMjYwODA1MDAwMDAwWhcN
# MzcxMTA0MjM1OTU5WjBjMQswCQYDVQQGEwJVUzEXMBUGA1UEChMORGlnaUNlcnQs
# IEluYy4xOzA5BgNVBAMTMkRpZ2lDZXJ0IFNIQTI1NiBSU0E0MDk2IFRpbWVzdGFt
# cCBSZXNwb25kZXIgMjAyNiAxMIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKC
# AgEAtnum8sn+zUr41JtMZbP9OMYw+HwJDpG5xkIu/lqcfNYmMX81YmsUiHLbh9yk
# peWBGKTLhYBrAN9Tdg/QEzG32XcObmgIblnr0CoQ3WSAeDZ6nH6X6VkFyYkJw3QB
# JREwvm4UhLzSxmwPA7cFKRTEOMsmEEj6qJk/dqLEAL+oQYuOwE2UuiX1Vnul8YRe
# IyWd4kgLn9gq6LNXM0UplkR6jL/QHxmb6fMoGBJYbnaUI7XD6cKDpekK2SVMld4i
# DbzeHDtOaaxldH5IxuNusQ69nd8/ZXEiB5Hbxj3RlK13cX1W4DlFXKdv/CEhM8Cj
# 1vvlmvhNroyPdRGbbpBlgyf8Wdu5N6ByhFwURn0U6ozlPoxN22v+fviUhP+6DR54
# 7OZnpBMWDfei1f5sVGwiiW/KQTWOK97g+4RJpPzPNV4VYMAwO2jM2Aty2QYPVmOQ
# TJm0msuXnJrSbl2gf9JylpkJlWXqk1Q4LJsxz+TELoQCZIljbgvTJgoPU2R12ydv
# 8i1UqL/adelA0y7U9Pmmtbze9Xx3rtajC5SzQd1jgfwAwsa90v9YcSPdmeoyoBBA
# /27cCL237l5DTYYPDLQ4ON3OLTGWnvRb6jDrf/T75gMRfUzSLCBQfBusm9+mSWRl
# C/Df6S/e9Q8i13CuhzOT2Jx+V/nlbXM4QoBwlUAhelwwJT0CAwEAAaOCAZUwggGR
# MAwGA1UdEwEB/wQCMAAwHQYDVR0OBBYEFBTJY4owLtRK+26U8+bjQH717M3iMB8G
# A1UdIwQYMBaAFO9vU0rp5AZ8esrikFb2L9RJ7MtOMA4GA1UdDwEB/wQEAwIHgDAW
# BgNVHSUBAf8EDDAKBggrBgEFBQcDCDCBlQYIKwYBBQUHAQEEgYgwgYUwJAYIKwYB
# BQUHMAGGGGh0dHA6Ly9vY3NwLmRpZ2ljZXJ0LmNvbTBdBggrBgEFBQcwAoZRaHR0
# cDovL2NhY2VydHMuZGlnaWNlcnQuY29tL0RpZ2lDZXJ0VHJ1c3RlZEc0VGltZVN0
# YW1waW5nUlNBNDA5NlNIQTI1NjIwMjVDQTEuY3J0MF8GA1UdHwRYMFYwVKBSoFCG
# Tmh0dHA6Ly9jcmwzLmRpZ2ljZXJ0LmNvbS9EaWdpQ2VydFRydXN0ZWRHNFRpbWVT
# dGFtcGluZ1JTQTQwOTZTSEEyNTYyMDI1Q0ExLmNybDAgBgNVHSAEGTAXMAgGBmeB
# DAEEAjALBglghkgBhv1sBwEwDQYJKoZIhvcNAQELBQADggIBAI3FOmEenVIK35ms
# CYB+fShAsWvSYvLBItoNdAgQ2jIqrGsVsluXMJU/+mRebBc52s6lbKAvOVPXaizm
# KkMLLflEEKDZQx4CkS2t8aHPjkXha3hYZ010htFa3dhNgmalH5vuWvh3tTCf4frT
# S7gPtGc4Z/xaPhQ2AB1mR8eEe/WbH0RWHvVIl6VwQ3+g5FKNfN2N/DWJkf13w2H+
# 2GfqEfbd35Ww8CvoYBjLNIDTadcPWdgsjsiOaK/7EsKJgLjUNIVgvcaFOLLQ/Glr
# A+0ZHJoFUbOr5SJN8zykPspXIXlpDJY/gqFUZRROeab9GVgmhbdOJcD/63RhxPah
# FUGbckRONqMe6DYAv6/mOG0pWd3cPStsdcS7buj5DyniwRY8yooMH6ptx5vpP/pZ
# zBPBeZD2U4IsthyxB5Jaa8qrOkB5z160TXiM5ADMspZ0TfD9MJoq0tFpFPssKRFh
# WeEDYPvcUuN7U7lvcdHl4ezQ3NT/7Ffs1sR1yh/LRbdZ3B3Vc6q2WmD8mDC0p9kz
# l2o73iVtS946IkEj7FkRsZGww1teYxERROC745xrtjvcw9ZyyUjHZWGRIpJeMNsP
# quCDf0fkyHtB+J4AiNZqCQk23rxh+KbpyMTNVKItJ5l92Svl20U9NbqMBOVYl1h5
# 4NEYLJq1/xHWFKPNK903zJZA9P2DMYIFvjCCBboCAQEwYjBOMR4wHAYDVQQDDBV3
# b3JrcGxhY2VjbG91ZGh1Yi5jb20xLDAqBgkqhkiG9w0BCQEWHWNvbnRhY3RAd29y
# a3BsYWNlY2xvdWRodWIuY29tAhAebu87xzjhs0Q4yPEDH+JoMA0GCWCGSAFlAwQC
# AQUAoIGEMBgGCisGAQQBgjcCAQwxCjAIoAKAAKECgAAwGQYJKoZIhvcNAQkDMQwG
# CisGAQQBgjcCAQQwHAYKKwYBBAGCNwIBCzEOMAwGCisGAQQBgjcCARUwLwYJKoZI
# hvcNAQkEMSIEIDd4mSpDcaeKvUoxe4VMDnMVEZQ/tNBzGAXhBF36ydb/MA0GCSqG
# SIb3DQEBAQUABIIBgD2yiTHsQFbD7/RLJG1jg1kjSylEEjPfvUdUf6HeWZPZ6AXA
# zW57n/WRRIzpRl6/2pNuPccL4SrLAnGMB4SkhA+4oQFIVF1IcJTS1s5kmC2m9vwI
# DaRpEmuXmEYji4ZgGzabzeGwMjeLmaultY9nksu6knUh1USXh0wiG4QhHRSjnYWF
# EXDgCD8SY8ElaDMWuklmpnyCkUnGiVXpQwT36B6ODQ5BsPD7kCnyMtoMf1ngdgit
# mWSokJPP0HpddlSBoPNi2CmjIDqsfVCM5T6JZo2hnAfU2zKsnD2pQ3++yFaSlqkZ
# ZXreJ0KsWYo6YZ5FbMoVK/xFwlfVYXzfpqWu76DAC3iVIPj+uH+SGLYCPNhtFbX8
# nxUGLe2M9eCCQNtD1UMnllpxMICh4H8W3U6flu8YQIzrqkH3RAf5U4tTx7xFR50O
# /v7lsRv7Wv8YxtB1rWBOkPr+P8Ybcv3dFJWZEFkytkt43TK575crid9tSyQU6nCr
# UZsmtbaxLNM4F/Jxk6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjUxOTU0
# NTlaMC8GCSqGSIb3DQEJBDEiBCDl9nDSRCUAOL5dpLbQiaIBHH+jgZX/1UjQMfqV
# u5iHnzANBgkqhkiG9w0BAQEFAASCAgBk6GpO3ThHrA4s/M35jWHL3oieR7L3n4Zq
# axGBxcKKMKiaQeav0xqna+qRsG/QL7IC+ym+8aUnlExY0hfoFX+wWHCXQPnosjrx
# g5FtvdiQGkdWLjhfWVqsFvMCHt6npoYuOAuT/oe3JoxpeASZAnUqrXM5cNakPlZ6
# XWE113WgupMrzyDbMBC/yNu6nmMvDojtIEnf43k61c8LZD+2dU8kDggWXAewFKi1
# 2hq2c6xecTVPZmPIYgxtD7Yn+O83GuOkHUgKAxrDXPqejL5gEEqkaZ/Oc6omRs/i
# Po9qoN/dN3jfGQyh+cQ3/IFbTNI2Ah1ltKhsRU2fa2nqym3Dtp4kY25LDVEJ/oD5
# aBDD49Z9gBS3S2O9KbaxCqkr/bFaAgrG5zvF/Rv72FDM1gO1ldxq0v6sS/PV2c86
# zOwCK8AQCulFQl6VkWsLsOwzBeOZxkknHe/5Krav/C3jNYMacaktTlswGj+CfFLr
# aHlRi+RItB6JObe/OhQ6N8r06N+RYpxr0nsnq51qH/3l7qjWO/6A2MX3jkc37f9a
# DZViAORzIngY9lTeQiRvDo+pZRLVpE3yjoTmJ5GAuBaKSVtiNCUtSBEUtIWd1whf
# ujv1mjnLTF5Qj5JwOtxlQHu06ZDNF4p7yfYSMrW9r8v1+Iogn/46DDbgU7P4g2aD
# ugFw4td2pQ==
# SIG # End signature block
