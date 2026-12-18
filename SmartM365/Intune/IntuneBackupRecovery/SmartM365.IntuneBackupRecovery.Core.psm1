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
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

$script:IbrToolInfo = [pscustomobject]@{
    ToolName            = 'Smart Intune Backup & Recovery'
    ToolVersion         = '0.1.0'
    BackupSchemaVersion = 1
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
        Expands {{AppRoot}} and environment variables, and roots relative paths on BaseDirectory.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [AllowEmptyString()][AllowNull()][string]$Path,
        [Parameter(Mandatory = $true)][string]$BaseDirectory
    )

    if ([string]::IsNullOrWhiteSpace($Path)) { return '' }
    $expanded = [Environment]::ExpandEnvironmentVariables($Path.Replace('{{AppRoot}}', $BaseDirectory))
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

    return [pscustomobject]@{
        Name                  = $Tenant
        TenantId              = $tenantId
        TenantIdKind          = if (Test-IbrGuid $tenantId) { 'Guid' } else { 'Domain' }
        AuthMode              = $authMode
        DelegatedSignIn       = $signIn
        ClientId              = $clientId
        CertificateThumbprint = $thumbprint
        Environment           = $environment
    }
}

#endregion

#region Object paths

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

    $segments = @(Split-IbrObjectPath -Path $Path)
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

function Get-IbrPropertyText {
    <#
    .SYNOPSIS
        Returns the value at a simple path as a string, or an empty string.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()]$InputObject, [Parameter(Mandatory = $true)][string]$Path)

    $values = @(Get-IbrPathValue -InputObject $InputObject -Path $Path)
    if ($values.Count -eq 0 -or $null -eq $values[0].Value) { return '' }
    return [string]$values[0].Value
}

function Get-IbrObjectDisplayName {
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()]$InputObject)

    foreach ($name in @('displayName', 'name', 'fileName')) {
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

Export-ModuleMember -Function @(
    'Get-IbrToolInfo',
    'Format-IbrLogLines', 'Set-IbrLogSink', 'Set-IbrLogPath', 'Get-IbrLogPath', 'Initialize-IbrLog', 'Write-IbrLog',
    'ConvertFrom-IbrJson', 'ConvertTo-IbrJson', 'Copy-IbrJsonValue', 'Read-IbrJsonFile', 'Save-IbrJsonFile',
    'Merge-IbrObjectFromTemplate', 'Import-IbrConfiguration', 'Resolve-IbrPath', 'Test-IbrPathInside',
    'Test-IbrGuid', 'Test-IbrIdentifierGuid', 'Test-IbrTenantIdentifier', 'Get-IbrTenantProfile',
    'Split-IbrObjectPath', 'Get-IbrPathValue', 'Get-IbrPropertyText', 'Get-IbrObjectDisplayName',
    'Get-IbrSafeFileName', 'Get-IbrFileSha256', 'Get-IbrRelativePath'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAG1p9iL85HjrjV
# 8LA0BYqOXAuZRtGC92Nj/VqvzbKTk6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDZYf8iBJXve+YwX7YU0t1BLOkW6XoFABeaFuq7fT11BMA0GCSqG
# SIb3DQEBAQUABIIBgBtR+8kKQEz6V/IIkcMoD6aRDqUZUzhJZkx5Ete2jvqIgPoI
# B1k46d1QA7uK8p59LNKV5rA6Ak04RP0YsSp2KfRwPjhHYXTy/RegRRJtwTpMD1pF
# GpT/Y+Wy4/mLw9EzKpCEvDv72sAuLaugFIlVCvgYsAhCJbwfBIVK9xqGVGWqTcTJ
# wQDhBno6VYKRrOHbpHOoJs4XZvBncmadfXSMCHSzwLxhnsz7J/8uo2JNz4Dgq4Dj
# /AnwizSEqL7Iq4BSSW0ENZcCem7qU53JqtOKeKgBlSF5kcaw+ebvQdpwsWYukfZO
# /uDn9fiMHnMQIlqj7rtqQkqHMn5A0TVk7XidkV/sYQgifNuslxcIv/+YO+fBvrH3
# eGb+R6Lz68gTVubwzKGspQR2mOBJNKPxdItMlVvmnXH5FzvDRDf4oG9THQq30Flf
# lsD3PUcyjK/tMnvrRYnghLpkZjAqhpXVMhhMTH/S9YNSur+KN3Fv5TCoPl1wY+yd
# +fRaE8uNv1e9zCA8PaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMTgwOTIx
# MzhaMC8GCSqGSIb3DQEJBDEiBCCcoBY40h8uSzIjyTRuVb7OUKC2Nz8jyyPmX1MZ
# /N3ilTANBgkqhkiG9w0BAQEFAASCAgAGhT70rm8VtcoSTJ3qYnU4z6EJSxxCEh3a
# TPg6f1cc56+fKIi85Zs6Js4djxMVngHsX9XiE9XO8MpT3/83qf8be/uXse3RL6ow
# xnmZ7hZVpw8YX5wYWFgn1te8DN0wKRpP56Dkgyr9NfVlZ9hVMkbSkWcXfq1TgAHY
# TFy2tDlkLQQISdrGXvFMVz1XmH2WRNyYsubE/oUB+4HcaS1pdhkH45D5MeUkIdQ8
# I1IBKdK8Tweas4BVcMzmXmYSHtRN5YriJAuLDMN/BS0FN+fYKU7j7o+rT9foBM6e
# jZoF8k4Xxb1uQp8HjYIzZ51O/1Mfp7h7AjXxoh39zlpqWPHcDI+H+zmVP54d3Pkl
# QsZQHbIHKiIZaUrgyTdMfGYxClGJyqei4FBAP9Dq/C74l9ld6AfwyAWh82jwJ3lu
# HwMZAj64QTU7RLet/06HREXSjRaaH2GF41YmmDBM8tfOHcnFZBTpbc9i/kfteFcy
# AajuN/pVijxCYoY0CN7oEsE2XGHdHQcY36oKUXVx0ezBlvxxAcrNYXWRQ5HfqK1b
# Qu3a+XxCMgeS+R7PatQt8MTrTf8cJdD7qdH+8F80nAqElLiVisrC2o40z4V7dqtc
# IqF0H6VvU6AYoRRRlBkW+nTzlyI4/yEXNzNVTyHTfN66ftpYBWJhoPAbBgCZZZy5
# KK+0o5+o3w==
# SIG # End signature block
