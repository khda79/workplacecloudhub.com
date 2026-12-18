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
