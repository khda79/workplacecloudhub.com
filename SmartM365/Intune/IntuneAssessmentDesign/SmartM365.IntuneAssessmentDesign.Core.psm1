#Requires -Version 7.5
<#
.SYNOPSIS
    Core helpers of Smart Intune Assessment & Design: log, JSON files, object paths, file names,
    hashes, content of a collection and check of the output folder.

.DESCRIPTION
    This module makes no network call. JSON is read with ConvertFrom-Json -DateKind String, so the
    timestamps of Microsoft Graph are kept as they are.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

$script:IadToolInfo = [pscustomobject]@{
    ToolName                = 'Smart Intune Assessment & Design'
    ToolVersion             = '0.6.0'
    CollectionSchemaVersion = 1
    AssessmentSchemaVersion = 1
    DecisionSchemaVersion   = 1
}

$script:IadLogState = @{ Path = ''; Sink = $null; Console = $true }

# Segments of the paths already split: the same few paths are read on every object.
$script:IadPathSegments = [Collections.Hashtable]::new([StringComparer]::Ordinal)

function Get-IadToolInfo {
    [CmdletBinding()]
    param()
    return $script:IadToolInfo
}
function Format-IadLogLines {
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

function Set-IadLogSink {
    <#
    .SYNOPSIS
        Registers a scriptblock that receives every formatted log line (GUI log panel).
    #>
    [CmdletBinding()]
    param(
        [AllowNull()][scriptblock]$Sink,
        [bool]$Console = ($null -eq $Sink)
    )

    $script:IadLogState.Sink = $Sink
    $script:IadLogState.Console = $Console
}

function Set-IadLogPath {
    [CmdletBinding()]
    param([AllowEmptyString()][string]$Path)
    $script:IadLogState.Path = $Path
}

function Get-IadLogPath {
    [CmdletBinding()]
    param()
    return [string]$script:IadLogState.Path
}

function Initialize-IadLog {
    <#
    .SYNOPSIS
        Creates the log directory, archives the previous log and keeps the newest archives.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Directory,
        [string]$BaseName = 'SmartM365-IntuneAssessmentDesign',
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

    Set-IadLogPath -Path $logPath
    return $logPath
}

function Write-IadLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true, Position = 0)][AllowEmptyString()][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO',
        # Writes only to the log file (technical details such as stack traces).
        [switch]$FileOnly
    )

    $lines = Format-IadLogLines -Message $Message -Level $Level
    $path = [string]$script:IadLogState.Path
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
    if ($null -ne $script:IadLogState.Sink) {
        foreach ($line in $lines) {
            try { & $script:IadLogState.Sink $line $Level } catch { Write-Verbose $_.Exception.Message }
        }
    }
    if ($script:IadLogState.Console) {
        foreach ($line in $lines) { Microsoft.PowerShell.Utility\Write-Host $line }
    }
}

function ConvertFrom-IadJson {
    <#
    .SYNOPSIS
        Parses JSON text without converting ISO timestamps to DateTime values.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Json)

    if ([string]::IsNullOrWhiteSpace($Json)) { return $null }
    return (ConvertFrom-Json -InputObject $Json -DateKind String -Depth 100 -NoEnumerate -ErrorAction Stop)
}

function ConvertTo-IadJson {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)][AllowNull()]$InputObject,
        [switch]$Compress
    )
    return (ConvertTo-Json -InputObject $InputObject -Depth 100 -Compress:$Compress)
}

function Copy-IadJsonValue {
    [CmdletBinding()]
    param([AllowNull()]$Value)

    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return $Value }
    return (ConvertFrom-IadJson -Json (ConvertTo-IadJson -InputObject $Value))
}

function Read-IadJsonFile {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)

    try {
        return (ConvertFrom-IadJson -Json ([IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)))
    }
    catch {
        throw ("Invalid JSON file '{0}': {1}" -f $Path, $_.Exception.Message)
    }
}

function Save-IadJsonFile {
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
    $json = ConvertTo-IadJson -InputObject $InputObject
    if ($PSCmdlet.ShouldProcess($Path, 'Write JSON file')) {
        $temporary = $Path + '.tmp'
        [IO.File]::WriteAllText($temporary, $json + "`r`n", [Text.UTF8Encoding]::new($false))
        Move-Item -LiteralPath $temporary -Destination $Path -Force
    }
}

function Test-IadPathInside {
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

function Split-IadObjectPath {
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

function Get-IadPathValue {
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

    $segments = $script:IadPathSegments[$Path]
    if ($null -eq $segments) { $segments = @(Split-IadObjectPath -Path $Path); if ($script:IadPathSegments.Count -lt 5000) { $script:IadPathSegments[$Path] = $segments } }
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

function ConvertTo-IadUtcDate {
    <#
    .SYNOPSIS
        Reads a date written by Graph. Returns nothing when it is empty, never set or not valid.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Value)
    $date = [datetime]::MinValue
    if (-not $Value -or -not [datetime]::TryParse($Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]'AssumeUniversal, AdjustToUniversal', [ref]$date)) { return $null }
    if ($date.Year -lt 1900) { return $null }
    return $date
}

function Get-IadPropertyText {
    <#
    .SYNOPSIS
        Returns the value at a simple path as a string, or an empty string.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()]$InputObject, [Parameter(Mandatory = $true)][string]$Path)

    $segments = $script:IadPathSegments[$Path]
    if ($null -eq $segments) { $segments = @(Split-IadObjectPath -Path $Path); if ($script:IadPathSegments.Count -lt 5000) { $script:IadPathSegments[$Path] = $segments } }
    # Same result as Get-IadPathValue, without its lists: this runs several times for every object of an opened collection.
    $value = $InputObject
    foreach ($segment in $segments) {
        if ($segment.IsArray) {
            $values = @(Get-IadPathValue -InputObject $InputObject -Path $Path)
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

function Get-IadObjectDisplayName {
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()]$InputObject)

    foreach ($name in @('profileName', 'displayName', 'name', 'fileName', 'tokenName', 'skuPartNumber', 'machineName')) {
        $text = Get-IadPropertyText -InputObject $InputObject -Path $name
        if ($text) { return $text }
    }
    return (Get-IadPropertyText -InputObject $InputObject -Path 'id')
}

function Get-IadSafeFileName {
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

function Get-IadFileSha256 {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Path)
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToUpperInvariant()
}

function Get-IadRelativePath {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Root, [Parameter(Mandatory = $true)][string]$Path)
    return [IO.Path]::GetRelativePath($Root, $Path).Replace('\', '/')
}

#region Content of a collection

# A file up to this size is read at once; the JSON files already read are kept up to the second limit.
$script:IadContentReadLimit = 16MB
$script:IadContentKeepLimit = 256MB
# From this number of files, the files are read, hashed and parsed by several threads.
$script:IadContentParallelFrom = 400
$script:IadContentThreads = [Math]::Min(4, [Environment]::ProcessorCount)
# Runs in a thread, without any module. Only a parsed object is returned: a file that is not a JSON
# object goes back as it was read, and is parsed (or refused) like in a small collection.
$script:IadContentWorker = @'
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

function New-IadCollectionContent {
    param([Parameter(Mandatory = $true)][string]$Root)
    return [pscustomobject]@{ Root = $Root; InMemory = $false; Files = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase); Names = [Collections.Generic.List[string]]::new(); Archive = $null; Buffer = $null; Sizes = @{}; Json = @{}; JsonSize = 0L; Parsed = @{} }
}

function Get-IadFolderContent {
    <#
    .SYNOPSIS
        Lists once the files of a collection folder, hidden files included. Nothing is read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    $content = New-IadCollectionContent -Root $Path
    $prefix = $Path.TrimEnd('\', '/') + '\'
    foreach ($file in @(Get-ChildItem -LiteralPath $Path -File -Recurse -Force)) {
        $full = $file.FullName
        $relative = if ($full.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { $full.Substring($prefix.Length).Replace('\', '/') } else { Get-IadRelativePath -Root $Path -Path $full }
        $content.Names.Add($relative)
        $content.Files[$relative] = $full
        $content.Sizes[$relative] = $file.Length
    }
    return $content
}

function Get-IadContentFile {
    <#
    .SYNOPSIS
        Returns the file at a relative path (full path or zip entry), or nothing when it does not
        exist or is outside the collection.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Content, [Parameter(Mandatory = $true)][AllowEmptyString()][string]$RelativePath)
    $file = $null
    if ($Content.Files.TryGetValue($RelativePath, [ref]$file)) { return $file }
    # Another spelling of the path ('a\b', 'a/./b').
    $full = Join-Path $Content.Root $RelativePath
    if (-not (Test-IadPathInside -Path $full -Parent $Content.Root)) { return $null }
    if ($Content.Files.TryGetValue((Get-IadRelativePath -Root $Content.Root -Path $full), [ref]$file)) { return $file }
    if (-not $Content.InMemory -and (Test-Path -LiteralPath $full -PathType Leaf)) { return $full }
    return $null
}

function Read-IadContentParallel {
    <#
    .SYNOPSIS
        Reads, hashes and parses the files of a collection with several threads. Fills Hash and the
        parsed objects of the content. A file missing from Hash was not read: the caller reads it.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Content, [Parameter(Mandatory = $true)][AllowEmptyString()][string[]]$RelativePath, [Parameter(Mandatory = $true)]$Hash)
    $names = [Collections.Generic.List[string]]::new()
    foreach ($name in $RelativePath) { if ($Content.Sizes.ContainsKey($name) -and $Content.Sizes[$name] -le $script:IadContentReadLimit) { $names.Add($name) } }
    $pool = [runspacefactory]::CreateRunspacePool(1, $script:IadContentThreads)
    $active = [Collections.Generic.Queue[object]]::new()
    try {
        $pool.Open()
        $next = 0
        while ($next -lt $names.Count -or $active.Count -gt 0) {
            if ($next -lt $names.Count -and $active.Count -lt 2 * $script:IadContentThreads) {
                $files = [Collections.Generic.List[object]]::new()
                for ($end = [Math]::Min($next + 200, $names.Count); $next -lt $end; $next++) {
                    $name = $names[$next]
                    $file = $Content.Files[$name]
                    $bytes = $null
                    # The entries of a zip are read by one thread only.
                    if ($Content.InMemory) { $bytes = Read-IadContentEntry -Entry $file; $file = '' }
                    $files.Add([pscustomobject]@{ Name = $name; Path = $file; Bytes = $bytes; Json = $name.EndsWith('.json', [StringComparison]::OrdinalIgnoreCase) })
                }
                $results = @{}
                $worker = [powershell]::Create()
                $worker.RunspacePool = $pool
                [void]$worker.AddScript($script:IadContentWorker).AddArgument($files).AddArgument($Content.InMemory).AddArgument($results)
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
    catch { Write-Verbose ('Collection files read by one thread: {0}' -f $_.Exception.Message) }
    finally {
        foreach ($left in $active) { $left.Worker.Stop(); $left.Worker.Dispose() }
        $pool.Dispose()
    }
}

function Read-IadContentEntry {
    param([Parameter(Mandatory = $true)]$Entry)
    $bytes = [byte[]]::new($Entry.Length)
    $stream = $Entry.Open()
    try { $stream.ReadExactly($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
    return , $bytes
}

function Get-IadContentSha256 {
    <#
    .SYNOPSIS
        Returns the SHA256 of files of a collection, by relative path; an empty text for a file that
        cannot be read. With -KeepJson the JSON files read here are kept: what is loaded afterwards
        is what was checked, and no file is read twice.
    #>
    [OutputType([Collections.Generic.Dictionary[string, string]])]
    param([Parameter(Mandatory = $true)][psobject]$Content, [Parameter(Mandatory = $true)][AllowEmptyCollection()][AllowEmptyString()][string[]]$RelativePath, [switch]$KeepJson)
    $hashes = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::OrdinalIgnoreCase)
    if ($KeepJson -and $RelativePath.Count -ge $script:IadContentParallelFrom -and $script:IadContentThreads -gt 1) { Read-IadContentParallel -Content $Content -RelativePath $RelativePath -Hash $hashes }
    foreach ($name in $RelativePath) {
        if ($hashes.ContainsKey($name)) { continue }
        $file = Get-IadContentFile -Content $Content -RelativePath $name
        if ($null -eq $file) { continue }
        $hash = ''
        try {
            $bytes = $null
            if ($Content.Sizes.ContainsKey($name) -and $Content.Sizes[$name] -le $script:IadContentReadLimit) {
                if ($Content.InMemory) { $bytes = Read-IadContentEntry -Entry $file } else { $bytes = [IO.File]::ReadAllBytes($file) }
                $hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
                if ($KeepJson -and $name.EndsWith('.json', [StringComparison]::OrdinalIgnoreCase) -and ($Content.JsonSize + $bytes.Length) -le $script:IadContentKeepLimit) { $Content.Json[$name] = $bytes; $Content.JsonSize += $bytes.Length }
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

function Read-IadContentJson {
    <#
    .SYNOPSIS
        Parses a JSON file of a collection. A file kept by Get-IadContentSha256 is used once, then
        released (and overwritten when it comes from an encrypted archive).
    #>
    param([Parameter(Mandatory = $true)][psobject]$Content, [Parameter(Mandatory = $true)][string]$RelativePath)
    if ($Content.Parsed.ContainsKey($RelativePath)) {
        $value = $Content.Parsed[$RelativePath]
        $Content.Parsed.Remove($RelativePath)
        return $value
    }
    $File = Get-IadContentFile -Content $Content -RelativePath $RelativePath
    if ($null -eq $File) { throw "File not found in the collection: $RelativePath" }
    if ($Content.Json.ContainsKey($RelativePath)) {
        $bytes = $Content.Json[$RelativePath]
        $Content.Json.Remove($RelativePath)
        $Content.JsonSize -= $bytes.Length
        try {
            # Like a file read from the disk: UTF-8, with or without a byte order mark.
            $reader = [IO.StreamReader]::new([IO.MemoryStream]::new($bytes), [Text.Encoding]::UTF8)
            return (ConvertFrom-IadJson -Json $reader.ReadToEnd())
        }
        catch { throw ("Invalid JSON file '{0}': {1}" -f $(if ($File -is [string]) { $File } else { $File.FullName }), $_.Exception.Message) }
        finally { if ($Content.InMemory) { [Array]::Clear($bytes) } }
    }
    if ($File -is [string]) { return (Read-IadJsonFile -Path $File) }
    try {
        $reader = [IO.StreamReader]::new($File.Open(), [Text.Encoding]::UTF8)
        try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
        return (ConvertFrom-IadJson -Json $text)
    }
    catch { throw ("Invalid JSON file '{0}': {1}" -f $File.FullName, $_.Exception.Message) }
}

function Close-IadCollectionContent {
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

function Get-IadObjectPropertyOrDefault {
    param($Object, [string]$Name, $Default)
    if ($null -eq $Object) { return $Default }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return $Default }
    return $property.Value
}

#region Assessment and Design

function New-IadException {
    <#
    .SYNOPSIS
        Exception that carries the exit code of the command line: 1 error, 2 incomplete, 3 sign-in, 4 collection
        or archive, 5 refused for safety.
    #>
    param([Parameter(Mandatory = $true)][string]$Message, [ValidateSet(1, 2, 3, 4, 5)][int]$ExitCode = 1)
    $exception = [InvalidOperationException]::new($Message)
    $exception.Data['IadExitCode'] = $ExitCode
    return $exception
}

function Test-IadPlaintextAllowed {
    <#
    .SYNOPSIS
        Only a tenant declared Test or Demo may be written without encryption. Anything else,
        unknown or missing included, is handled like production.
    #>
    [OutputType([bool])]
    param([AllowNull()]$Tenant)
    return ((Get-IadPropertyText -InputObject $Tenant -Path 'environment') -cin 'Test', 'Demo')
}
function Get-IadTextSha256 {
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Text)
    return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($Text)))
}

function Assert-IadOutputFolder {
    <#
    .SYNOPSIS
        Refuses an output folder inside a Git repository or inside the tool, and warns when the
        folder is synchronized or on a network share. Returns the full path.
    #>
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Path)
    $full = [IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($Path))
    if (Test-IadPathInside -Path $full -Parent $PSScriptRoot) { throw (New-IadException -ExitCode 5 -Message "The output folder must be outside the folder of the tool: $full") }
    $folder = $full
    while ($folder) {
        if (Test-Path -LiteralPath (Join-Path $folder '.git')) { throw (New-IadException -ExitCode 5 -Message "The output folder is inside a Git repository, where a tenant configuration could be published: $full") }
        $folder = [IO.Path]::GetDirectoryName($folder)
    }
    $synchronized = @($env:OneDrive, $env:OneDriveCommercial, $env:OneDriveConsumer | Where-Object { $_ } | Select-Object -Unique)
    foreach ($root in $synchronized) { if (Test-IadPathInside -Path $full -Parent $root) { Write-IadLog -Level WARN "The output folder is synchronized by OneDrive: $full"; break } }
    $drive = [IO.Path]::GetPathRoot($full)
    if ($full.StartsWith('\\') -or ($drive -match '^[A-Za-z]:' -and [IO.DriveInfo]::new($drive).DriveType -eq [IO.DriveType]::Network)) { Write-IadLog -Level WARN "The output folder is on a network share: $full" }
    return $full
}

#endregion

Export-ModuleMember -Function *-Iad*
