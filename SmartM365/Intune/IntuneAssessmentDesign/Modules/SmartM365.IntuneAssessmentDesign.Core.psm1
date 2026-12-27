#Requires -Version 7.5
<#
.SYNOPSIS
    Core helpers of Smart Intune Assessment & Design: log, JSON files, object paths, file names,
    hashes, content of a collection and check of the output folder.

.DESCRIPTION
    This module makes no network call. JSON is read with ConvertFrom-Json -DateKind String, so the
    timestamps of Microsoft Graph are kept as they are.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

$script:IadToolInfo = [pscustomobject]@{
    ToolName                = 'Smart Intune Assessment & Design'
    ToolVersion             = '1.0.0'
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

$script:IadProgressSink = $null

function Set-IadProgressSink {
    <#
    .SYNOPSIS
        Registers a scriptblock that receives the progress of a long operation (window).
    #>
    [CmdletBinding()]
    param([AllowNull()][scriptblock]$Sink)
    $script:IadProgressSink = $Sink
}

function Start-IadProgress {
    <#
    .SYNOPSIS
        Announces the steps of a long operation, in their order. Without a sink, nothing happens.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string[]]$Step)
    if ($null -ne $script:IadProgressSink) { & $script:IadProgressSink ([pscustomobject]@{ Plan = $Step; Step = ''; Index = 0; Count = 0; Detail = '' }) }
}

function Write-IadProgress {
    <#
    .SYNOPSIS
        Says which step is running and, inside it, which item out of how many.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Step, [int]$Index = 0, [int]$Count = 0, [AllowEmptyString()][string]$Detail = '')
    if ($null -ne $script:IadProgressSink) { & $script:IadProgressSink ([pscustomobject]@{ Plan = $null; Step = $Step; Index = $Index; Count = $Count; Detail = $Detail }) }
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
        [switch]$FileOnly,
        # Shown, never written to the log file: names of the tenant and results of its assessment.
        [switch]$ConsoleOnly
    )

    $lines = Format-IadLogLines -Message $Message -Level $Level
    $path = [string]$script:IadLogState.Path
    if (-not $ConsoleOnly -and -not [string]::IsNullOrWhiteSpace($path)) {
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
        unknown or missing included, is handled like production: a person must accept the risks first
        (New-IadPlaintextAcceptance). The acceptance is kept with the tenant in the files.
    #>
    [OutputType([bool])]
    param([AllowNull()]$Tenant)
    if ((Get-IadPropertyText -InputObject $Tenant -Path 'environment') -cin 'Test', 'Demo') { return $true }
    return [bool]((Get-IadPropertyText -InputObject $Tenant -Path 'plaintextAcceptance.acceptedBy') -and (Get-IadPropertyText -InputObject $Tenant -Path 'plaintextAcceptance.acceptedAt'))
}

function Get-IadPlaintextRisk {
    <#
    .SYNOPSIS
        Risks of files without encryption, shown before they are accepted. One text for each risk.
    #>
    [OutputType([string[]])]
    param([AllowEmptyString()][string]$Path = '')
    'Anyone who can open the folder can read the configuration of the tenant: policies, applications, groups, exclusions and security gaps.'
    'This information helps an attacker to prepare an attack against the organization.'
    'Copies, backups, search indexes and synchronized folders hold the same readable content. Deleting the file here does not delete them.'
    'Encrypting later does not protect the copies that already exist.'
    if ($Path) { foreach ($notice in @(Get-IadFolderNotice -Path $Path)) { 'For the folder chosen now: ' + $notice } }
}

function New-IadPlaintextAcceptance {
    <#
    .SYNOPSIS
        Records that a person read the risks and accepts files without encryption. Written in the log,
        in the collection and in the assessment.
    #>
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Creates an object in memory only.')]
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Author)
    if ([string]::IsNullOrWhiteSpace($Author)) { throw (New-IadException -ExitCode 5 -Message 'The name of the person who accepts the risks is required.') }
    Write-IadLog -Level WARN ('Files without encryption: the risks were shown and accepted by {0}.' -f $Author.Trim())
    return [pscustomobject]@{ acceptedBy = $Author.Trim(); acceptedAt = (Get-Date -Format 'yyyy-MM-ddTHH:mm:sszzz') }
}

function Set-IadPlaintextAcceptance {
    # Puts the acceptance on the tenant of a file, or removes the one of an earlier file.
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Changes an object in memory only.')]
    param([Parameter(Mandatory = $true)]$Tenant, [AllowNull()]$Acceptance)
    if ($null -ne $Acceptance) { $Tenant | Add-Member -NotePropertyName plaintextAcceptance -NotePropertyValue $Acceptance -Force }
    elseif ($Tenant.PSObject.Properties['plaintextAcceptance']) { $Tenant.PSObject.Properties.Remove('plaintextAcceptance') }
}

function Get-IadFolderNotice {
    <#
    .SYNOPSIS
        Says when a folder leaves this computer: synchronized by OneDrive, or on a network share.
    #>
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][string]$Path)
    # Two OneDrive accounts can be connected and the variables name one of them only: the name of the folder counts too.
    $known = @($env:OneDrive, $env:OneDriveCommercial, $env:OneDriveConsumer | Where-Object { $_ } | Where-Object { Test-IadPathInside -Path $Path -Parent $_ })
    if ($known.Count -gt 0 -or @($Path -split '[\\/]' | Where-Object { $_ -match '^OneDrive( - .+)?$' }).Count -gt 0) { "the folder is synchronized by OneDrive, so the files are also copied to the cloud: $Path" }
    $drive = [IO.Path]::GetPathRoot($Path)
    if ($Path.StartsWith('\\') -or ($drive -match '^[A-Za-z]:' -and [IO.DriveInfo]::new($drive).DriveType -eq [IO.DriveType]::Network)) { "the folder is on a network share, where other persons can have access: $Path" }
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
    if (Test-IadPathInside -Path $full -Parent (Split-Path $PSScriptRoot -Parent)) { throw (New-IadException -ExitCode 5 -Message "The output folder must be outside the folder of the tool: $full") }
    $folder = $full
    while ($folder) {
        if (Test-Path -LiteralPath (Join-Path $folder '.git')) { throw (New-IadException -ExitCode 5 -Message "The output folder is inside a Git repository, where a tenant configuration could be published: $full") }
        $folder = [IO.Path]::GetDirectoryName($folder)
    }
    foreach ($notice in @(Get-IadFolderNotice -Path $full)) { Write-IadLog -Level WARN ('Output folder: ' + $notice) }
    return $full
}

#endregion

Export-ModuleMember -Function *-Iad*

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB5Pco59n5uJFwL
# ktkz8L+5D/kIzlb2QPb5I6fdDBE8e6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIAOYF3OyjtFi5lqh0WGqAJt4i/UBK8cCUzg377w6oHq5MA0GCSqG
# SIb3DQEBAQUABIIBgAZIT46WRwqaWCyAL/2sAzVvxxkGG1lnaiBMB0rLfs4y18Z6
# 7xJzaESM0m/m8HwxVlr9TYFRdRgHcsO4r3KtACigL1nT2xIFZ7ugE6k7iXILomDm
# LpKkyB5D3rIUkUmAvqY2e2QO/WLw+rOepP4K4eoEU0FfK54qDLvL4u0XKQ1xM9vp
# TraUqNwqn2WYQhb/KRn1dzKy6W8y8xZoFkDD7T7ti7Ay4WvsrUrc2gSpOfrEG5lN
# RAc7ssb8mkMwLFqcC/AbsMag/fooFfsOVs2RJXh9Am8kin/PATfWdRxDf4TyErpw
# etvg8tJZruTQxwy6MnQbFoj9YlpDcjo0CULP0rwUEIhFvPxhnn4qBLKmaKH52jlL
# 6V+TbuwSDGxIoFSDDgBo8bZx8NUD1H94kbnu3LubYYW53+99TYTFkbOd0EY902ea
# kJdc2HY/mmCGDk7tv6XXACwc4+lmjRXdtG/HDnSZ8Mgp1Ig88slI7sty5MflkEee
# My02bivejEnwXKFTL6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTE5
# MzRaMC8GCSqGSIb3DQEJBDEiBCB8sdcZZVN6tCRgibEqdLSwEU355gZzMEDxp/pY
# V/U66jANBgkqhkiG9w0BAQEFAASCAgCoUqwCdZfdBUXZXvwV9cg5SwZdaOGak0uM
# X0ZWez2kL+1To3WavnN/o8ZgnnaEl76fQbit+DR06RHysKZSuu2V+r2uTkgYPBev
# NG2BSiXbNnipT8wzNWxCr2cNZhe4XJ3FitEtwJaoyO/6Bo02HtnA/JHeAYhkVP6K
# JRe/IIPd6E4V/Zq9U/1teBstgKiSS98b9HDrleZFlFPW6alhmAp01t9BD8PCN/Qz
# L/JIchnDGeixRkrVe2uFktE5PCxR3mKiho4d9fJ/s57gImC4S7yaTxiULhRRrYQZ
# xvkRlbT+Dh98ZDqR4+HmTxyG7/ZcW0dSnmjgPYjnnDEPOo9Vc4cSdK8vm675YkRL
# wV1MU67J+g910GBeMoMW/SZfwrnId4YtfAwhR1i0qQzfLwP5trCNWZu1Wc1O6Y5I
# bi2HFFbQLa7Ein8Q4EZnnc2++kJ90R9QeX0Juj9eFtpqmiUyfiC0m7XApOYPIWwD
# U2SvO5gGW+NO1qudjNBbqWyVZ46bLYwNMbiCQ2i5GfDlZA5Qkj0LbOEFHrJONeWN
# oX3qnOYnhSWuEE7sarWxF5EOt0WrBrmWc+uvqrCOSrEbi0RDO5bHN0JzDrPODKAu
# 4XkKu64Z19svmdVEab3jftTEle6bmExTpKFd+zRKp6h1PInPRjVxNYZEZyte3Ycg
# ypp+ojsq4g==
# SIG # End signature block
