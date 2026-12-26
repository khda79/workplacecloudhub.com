#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - seal of the restore runs.

.DESCRIPTION
    A run folder (plan, journal, state files, mapping, report) decides what a resume writes and
    what a rollback deletes or puts back. The seal shows whether it changed since the tool wrote it:
      - each journal line carries an HMAC-SHA256 of the line and of the seal of the line before: a
        line that is changed, added, removed in the middle or moved breaks the chain;
      - seal.json holds the SHA-256 of the other files and the number of journal lines, with its own HMAC.
    The key is random, made at the first sealed run, one for each Windows account, and protected by
    Windows (DPAPI, current user). No value of an object is in a seal.

    States: Valid; Altered (never resumed nor rolled back); Unsealed (older run, or a run continued
    without its key); OtherKey (made by another Windows account or on another computer). Unsealed and
    OtherKey are written only after Approve-IbrUnsealedRun.

    The runs sealed here are listed next to the key (HMAC of their id): a run of this list whose seal was
    removed, or replaced by one that cannot be checked, is Altered.

    Limits: a program that runs as the same Windows user can use the same key, and a complete older copy
    of a run folder is still valid. The HTML report is not sealed.

    Nothing is sealed nor checked until Initialize-IbrRunSeal is called by the entry point.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local

$script:IbrSealName = 'seal.json'
$script:IbrSealJournal = 'journal.jsonl'
$script:IbrSealPlan = 'plan.json'
$script:IbrSealSchema = 1
$script:IbrSealStart = '0' * 64
$script:IbrSealLine = [regex]::new('^(?<body>\{.*),"seal":"(?<seal>[0-9A-F]{64})"\}$', 'CultureInvariant')
$script:IbrSealKeyPath = ''
$script:IbrSealKey = $null
$script:IbrSealApproved = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)

#region Key

function Initialize-IbrRunSeal {
    <#
    .SYNOPSIS
        Turns the seal on for this process. The key file is read when it is needed and made only when
        a run is sealed for the first time. An empty path means the default one.
    #>
    [CmdletBinding()]
    param([AllowEmptyString()][string]$KeyPath = '')
    $script:IbrSealKeyPath = if ($KeyPath) { $KeyPath } else { Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SmartM365\IntuneBackupRecovery\run-seal.key' }
    $script:IbrSealKey = $null
    $script:IbrSealApproved.Clear()
}

function Get-IbrSealKey {
    <#
    .SYNOPSIS
        Key of this Windows account, or $null when there is none (or, with -Create, makes it). A key
        that Windows cannot open is never overwritten: it is kept aside.
    #>
    param([switch]$Create)
    if (-not $script:IbrSealKeyPath) { return $null }
    if ($null -ne $script:IbrSealKey) { return $script:IbrSealKey }
    Add-Type -AssemblyName System.Security.Cryptography.ProtectedData
    for ($attempt = 1; $attempt -le 2; $attempt++) {
        if (Test-Path -LiteralPath $script:IbrSealKeyPath -PathType Leaf) {
            try {
                $bytes = [Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String([IO.File]::ReadAllText($script:IbrSealKeyPath).Trim()), $null, 'CurrentUser')
                if ($bytes.Length -ne 32) { throw 'Unexpected key length.' }
                $script:IbrSealKey = [pscustomobject]@{ Bytes = $bytes; Id = [Convert]::ToHexString([Security.Cryptography.HMACSHA256]::HashData($bytes, [Text.Encoding]::UTF8.GetBytes('IBR key id'))).Substring(0, 16) }
                return $script:IbrSealKey
            }
            catch {
                Write-IbrLog ('The key of the run seals cannot be opened by this Windows account: {0}' -f $_.Exception.Message) -Level WARN
                if (-not $Create) { return $null }
                Move-Item -LiteralPath $script:IbrSealKeyPath -Destination ('{0}.unusable-{1}' -f $script:IbrSealKeyPath, [datetime]::UtcNow.ToString('yyyyMMddHHmmssfff', [Globalization.CultureInfo]::InvariantCulture))
            }
        }
        if (-not $Create) { return $null }
        [void][IO.Directory]::CreateDirectory((Split-Path -Path $script:IbrSealKeyPath -Parent))
        $temporary = '{0}.{1}.tmp' -f $script:IbrSealKeyPath, [guid]::NewGuid().ToString('N')
        [IO.File]::WriteAllText($temporary, [Convert]::ToBase64String([Security.Cryptography.ProtectedData]::Protect([Security.Cryptography.RandomNumberGenerator]::GetBytes(32), $null, 'CurrentUser')))
        # Another window can make it at the same time: the first one wins, and its key is read.
        try { [IO.File]::Move($temporary, $script:IbrSealKeyPath, $false) } catch [IO.IOException] { Remove-Item -LiteralPath $temporary -Force }
    }
    throw 'The key of the run seals could not be made.'
}

#endregion

#region Values

function Get-IbrSealHash {
    param([Parameter(Mandatory = $true)]$Key, [Parameter(Mandatory = $true)][string]$Text)
    return [Convert]::ToHexString([Security.Cryptography.HMACSHA256]::HashData($Key.Bytes, [Text.Encoding]::UTF8.GetBytes($Text)))
}

function Get-IbrSealFileHash {
    param([Parameter(Mandatory = $true)][string]$Path)
    return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([IO.File]::ReadAllBytes($Path)))
}

function Get-IbrSealDocumentHash {
    param([Parameter(Mandatory = $true)]$Key, [string]$RunId, [int]$Entries, [string]$Last, [Collections.IDictionary]$File)
    $names = [string[]]@($File.Keys)
    [Array]::Sort($names, [StringComparer]::Ordinal)
    return (Get-IbrSealHash -Key $Key -Text ((@('IBR-RUN-SEAL', $script:IbrSealSchema, $RunId, $Key.Id, $Entries, $Last) + @($names | ForEach-Object { '{0} {1}' -f $File[$_], $_ })) -join "`n"))
}

function Get-IbrSealLineHash {
    param([Parameter(Mandatory = $true)]$Key, [string]$RunId, [string]$Previous, [string]$Body)
    return (Get-IbrSealHash -Key $Key -Text ("IBR-RUN-LINE`n{0}`n{1}`n{2}" -f $RunId, $Previous, $Body))
}

function Get-IbrSealRunMark {
    param([Parameter(Mandatory = $true)]$Key, [string]$RunId)
    return (Get-IbrSealHash -Key $Key -Text ("IBR-SEALED-RUN`n{0}" -f $RunId))
}

function Get-IbrSealListPath { return ($script:IbrSealKeyPath + '.runs') }

function Test-IbrSealedHere {
    # True when this Windows account sealed the run: whatever its folder says now, it had a seal.
    param([string]$RunId)
    $key = Get-IbrSealKey
    if ($null -eq $key -or -not (Test-Path -LiteralPath (Get-IbrSealListPath) -PathType Leaf)) { return $false }
    return ((Get-IbrSealRunMark -Key $key -RunId $RunId) -cin [IO.File]::ReadAllLines((Get-IbrSealListPath)))
}

function Add-IbrSealedRun {
    param([Parameter(Mandatory = $true)]$Key, [string]$RunId)
    for ($attempt = 1; $attempt -le 4; $attempt++) {
        try { [IO.File]::AppendAllText((Get-IbrSealListPath), (Get-IbrSealRunMark -Key $Key -RunId $RunId) + "`n"); return }
        catch { if ($attempt -eq 4) { Write-IbrLog ('The run {0} could not be added to the list of the sealed runs: {1}' -f $RunId, $_.Exception.Message) -Level WARN } else { Start-Sleep -Milliseconds (100 * $attempt) } }
    }
}

#endregion

#region Check

function Test-IbrRunSeal {
    <#
    .SYNOPSIS
        State of the seal of a run folder, with its reason. Reads only. -JournalOnly checks the plan and
        the journal, not the state files.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder, [switch]$JournalOnly)
    $runId = Split-Path -Path $RunFolder -Leaf
    $result = {
        param($State, $Message, [switch]$Lost)
        # A seal that was removed or replaced does not make a run sealed here an older run or the run of somebody else.
        if ($Lost -and (Test-IbrSealedHere -RunId $runId)) { $State = 'Altered'; $Message = 'it was sealed by this Windows account and its seal was removed or replaced.' }
        [pscustomobject]@{ State = $State; Message = $Message; RunId = $runId; Entries = 0; Last = $script:IbrSealStart; Files = @{} }
    }
    $sealPath = Join-Path $RunFolder $script:IbrSealName
    $journalPath = Join-Path $RunFolder $script:IbrSealJournal
    # Read before the journal, which a run in progress writes first: it can only be late.
    $sealText = if (Test-Path -LiteralPath $sealPath -PathType Leaf) { [IO.File]::ReadAllText($sealPath) } else { $null }
    $lines = @(if (Test-Path -LiteralPath $journalPath -PathType Leaf) { [IO.File]::ReadAllLines($journalPath) | Where-Object { $_.Trim() } })
    if ($null -eq $sealText) {
        if (@($lines | Where-Object { $script:IbrSealLine.IsMatch($_) }).Count) { return (& $result 'Altered' 'its journal is sealed but seal.json is missing.') }
        return (& $result 'Unsealed' 'it has no seal: it was made by an earlier version.' -Lost)
    }
    try {
        $seal = $sealText | ConvertFrom-Json -AsHashtable
        if ([int]$seal['schema'] -gt $script:IbrSealSchema) { return (& $result 'OtherKey' 'its seal was made by a later version.' -Lost) }
        # Continued without its key: what was sealed before is still checked with the key.
        $ended = [string]$seal['status'] -eq 'Ended'
        $files = $seal['files']
        if ($files -isnot [Collections.IDictionary] -or -not $seal['keyId'] -or -not $seal['seal']) { throw 'incomplete' }
        $entries = [int]$seal['entries']
    }
    catch { return (& $result 'Altered' 'seal.json is damaged.') }
    $key = Get-IbrSealKey
    if ($null -eq $key -or $key.Id -cne [string]$seal['keyId']) { return (& $result 'OtherKey' 'it was sealed by another Windows account or on another computer: the seal cannot be checked here.' -Lost) }
    if ([string]$seal['runId'] -cne $runId) { return (& $result 'Altered' 'its seal is the one of another run.') }
    if ((Get-IbrSealDocumentHash -Key $key -RunId $runId -Entries $entries -Last ([string]$seal['last']) -File $files) -cne [string]$seal['seal']) { return (& $result 'Altered' 'seal.json was changed.') }

    # The journal can be ahead of seal.json (interruption between the two writes), never behind.
    $previous = $script:IbrSealStart
    $count = 0
    $lineNumber = 0
    $reached = $entries -eq 0
    $snapshots = [Collections.Generic.List[string]]::new()
    foreach ($line in $lines) {
        $lineNumber++
        $match = $script:IbrSealLine.Match($line)
        if (-not $match.Success) {
            # An interrupted write leaves a line that is not JSON: every reader ignores it. A readable line without a seal was added.
            $readable = $true
            try { [void](ConvertFrom-IbrJson -Json $line) } catch { $readable = $false }
            if ($readable -and $ended) { break }
            if ($readable) { return (& $result 'Altered' ('journal line {0} is not sealed.' -f $lineNumber)) }
            continue
        }
        $body = $match.Groups['body'].Value + '}'
        if ((Get-IbrSealLineHash -Key $key -RunId $runId -Previous $previous -Body $body) -cne $match.Groups['seal'].Value) { return (& $result 'Altered' ('journal line {0} was changed, added or moved, or a line before it is missing.' -f $lineNumber)) }
        $previous = $match.Groups['seal'].Value
        $count++
        if ($count -eq $entries) { $reached = $previous -ceq [string]$seal['last'] }
        $entry = ConvertFrom-IbrJson -Json $body
        if ($entry.PSObject.Properties['snapshotFile'] -and $entry.snapshotFile) { $snapshots.Add([string]$entry.snapshotFile) }
    }
    if ($count -lt $entries) { return (& $result 'Altered' ('the journal has {0} line(s) instead of {1}: the end is missing.' -f $count, $entries)) }
    if (-not $reached) { return (& $result 'Altered' 'the journal is not the one of seal.json.') }

    foreach ($name in $files.Keys) {
        if ($JournalOnly -and $name -cne $script:IbrSealPlan) { continue }
        # Written again by a resume without the key.
        if ($ended -and $name -cin @('mapping.json', 'report.json')) { continue }
        $path = Join-Path $RunFolder $name
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return (& $result 'Altered' ('{0} is missing.' -f $name)) }
        if ((Get-IbrSealFileHash -Path $path) -cne [string]$files[$name]) { return (& $result 'Altered' ('{0} was changed.' -f $name)) }
    }
    if ($ended) { return (& $result 'Unsealed' 'its seal was ended: it was continued without its key, and what was added then cannot be checked.') }
    # A file written just before an interruption can be missing from seal.json: not a change, but not proved either.
    $expected = @($script:IbrSealPlan) + $(if ($JournalOnly) { @() } else { @('mapping.json', 'report.json' | Where-Object { Test-Path -LiteralPath (Join-Path $RunFolder $_) -PathType Leaf }) + @($snapshots) })
    foreach ($name in $expected) { if (-not $files.Contains($name)) { return (& $result 'Unsealed' ('{0} is not in its seal: the run was interrupted while it was written.' -f $name)) } }

    $valid = & $result 'Valid' 'nothing changed since the tool wrote it.'
    $valid.Entries = $count; $valid.Last = $previous; $valid.Files = $files
    return $valid
}

function Assert-IbrRunSeal {
    <#
    .SYNOPSIS
        Stops when a run folder changed after it was written. Other states are returned, and logged when
        the seal could not be checked. Does nothing until the seal is turned on.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder)
    if (-not $script:IbrSealKeyPath) { return $null }
    $check = Test-IbrRunSeal -RunFolder $RunFolder
    if ($check.State -eq 'Altered') { throw ('The run {0} changed after the tool wrote it: {1} It is not resumed nor rolled back, and nothing was written. Check the objects in Intune by hand.' -f $check.RunId, $check.Message) }
    if ($check.State -ne 'Valid') { Write-IbrLog ('Run {0} without a valid seal: {1}' -f $check.RunId, $check.Message) -Level WARN }
    return $check
}

function Approve-IbrUnsealedRun {
    <#
    .SYNOPSIS
        Accepts, for this process, to continue a run whose seal cannot be checked. Called only after the
        person was told so. Never applies to a run that changed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder)
    [void]$script:IbrSealApproved.Add((Resolve-Path -LiteralPath $RunFolder -ErrorAction Stop).ProviderPath.TrimEnd('\', '/'))
}

function Test-IbrRunSealEnabled { return [bool]$script:IbrSealKeyPath }

#endregion

#region Text kept with the runs (imported register)

function Protect-IbrSealedText {
    # Seal of a text for this Windows account. Name says what the text is: it cannot take the place of another.
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Name, [Parameter(Mandatory = $true)][string]$Text)
    if (-not $script:IbrSealKeyPath) { throw 'The seal is not turned on: nothing was kept.' }
    $key = Get-IbrSealKey -Create
    return [pscustomobject]@{ KeyId = $key.Id; Seal = (Get-IbrSealHash -Key $key -Text ("IBR-TEXT`n{0}`n{1}" -f $Name, $Text)) }
}

function Test-IbrSealedText {
    # Valid, Altered, or OtherKey (sealed by another account, or the seal is off).
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Name, [AllowEmptyString()][string]$Text, [AllowEmptyString()][string]$KeyId, [AllowEmptyString()][string]$Seal)
    $key = Get-IbrSealKey
    if ($null -eq $key -or $key.Id -cne $KeyId) { return 'OtherKey' }
    return $(if ((Get-IbrSealHash -Key $key -Text ("IBR-TEXT`n{0}`n{1}" -f $Name, $Text)) -ceq $Seal) { 'Valid' } else { 'Altered' })
}

#endregion

#region Writing

function Open-IbrRunSeal {
    <#
    .SYNOPSIS
        Seal to continue while a run folder is written, or $null. A new run is sealed. A run without a
        valid seal is never sealed afterwards: that would approve what it holds; a seal that cannot be
        continued is ended, so that its journal does not look altered later.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder, [switch]$New)
    $runId = Split-Path -Path $RunFolder -Leaf
    $sealPath = Join-Path $RunFolder $script:IbrSealName
    if ($New) {
        if (-not $script:IbrSealKeyPath) { return $null }
        # A recovery is never stopped because Windows refuses the key: the run is then without a seal, and it says so.
        try { $key = Get-IbrSealKey -Create } catch { Write-IbrLog ('This run has no seal: {0}' -f $_.Exception.Message) -Level WARN; return $null }
        $seal = [pscustomobject]@{ Folder = $RunFolder; RunId = $runId; Key = $key; Entries = 0; Last = $script:IbrSealStart; Files = @{} }
        Add-IbrSealedRun -Key $key -RunId $runId
        Add-IbrSealedFile -Seal $seal -Name $script:IbrSealPlan
        return $seal
    }
    if ($script:IbrSealKeyPath) {
        $check = Assert-IbrRunSeal -RunFolder $RunFolder
        if ($check.State -eq 'Valid') { return [pscustomobject]@{ Folder = $RunFolder; RunId = $runId; Key = (Get-IbrSealKey); Entries = $check.Entries; Last = $check.Last; Files = $check.Files } }
        if (-not $script:IbrSealApproved.Contains($RunFolder.TrimEnd('\', '/'))) { throw ('The run {0} has no seal that can be checked, and this was not accepted: {1} Nothing was written.' -f $runId, $check.Message) }
    }
    if (Test-Path -LiteralPath $sealPath -PathType Leaf) {
        # The seal is kept in the file, so that its owner can still check what it covers.
        $document = Read-IbrJsonFile -Path $sealPath
        if ([string]$document.status -ne 'Ended') {
            $document.status = 'Ended'
            Save-IbrJsonFile -Path $sealPath -InputObject $document -Confirm:$false
        }
    }
    return $null
}

function Save-IbrRunSeal {
    # A seal that is late is not a change of the run: it must never turn a write that succeeded into a failure.
    param([Parameter(Mandatory = $true)][psobject]$Seal)
    $document = [pscustomobject][ordered]@{
        schema = $script:IbrSealSchema; status = 'Sealed'; runId = $Seal.RunId; keyId = $Seal.Key.Id; entries = $Seal.Entries; last = $Seal.Last; files = [pscustomobject]$Seal.Files
        seal   = (Get-IbrSealDocumentHash -Key $Seal.Key -RunId $Seal.RunId -Entries $Seal.Entries -Last $Seal.Last -File $Seal.Files)
    }
    for ($attempt = 1; $attempt -le 4; $attempt++) {
        try { Save-IbrJsonFile -Path (Join-Path $Seal.Folder $script:IbrSealName) -InputObject $document -Confirm:$false -ErrorAction Stop; return }
        catch { if ($attempt -eq 4) { Write-IbrLog ('seal.json could not be updated, the next write tries again: {0}' -f $_.Exception.Message) -Level WARN } else { Start-Sleep -Milliseconds (100 * $attempt) } }
    }
}

function Protect-IbrSealedLine {
    # Journal line with its seal; the caller writes it, then calls Save-IbrRunSeal.
    param([Parameter(Mandatory = $true)][psobject]$Seal, [Parameter(Mandatory = $true)][string]$Line)
    $Seal.Last = Get-IbrSealLineHash -Key $Seal.Key -RunId $Seal.RunId -Previous $Seal.Last -Body $Line
    $Seal.Entries++
    return ('{0},"seal":"{1}"}}' -f $Line.Substring(0, $Line.Length - 1), $Seal.Last)
}

function Add-IbrSealedFile {
    param([AllowNull()][psobject]$Seal, [Parameter(Mandatory = $true)][string]$Name)
    if ($null -eq $Seal) { return }
    $Seal.Files[$Name] = Get-IbrSealFileHash -Path (Join-Path $Seal.Folder $Name)
    Save-IbrRunSeal -Seal $Seal
}

function Remove-IbrSealedFile {
    # Before a sealed file is replaced: an interruption then leaves a file that is not sealed, not one that looks changed.
    param([AllowNull()][psobject]$Seal, [Parameter(Mandatory = $true)][string[]]$Name)
    if ($null -eq $Seal) { return }
    $held = @($Name | Where-Object { $Seal.Files.Contains($_) })
    if (-not $held.Count) { return }
    foreach ($entry in $held) { $Seal.Files.Remove($entry) }
    Save-IbrRunSeal -Seal $Seal
}

#endregion

Export-ModuleMember -Function @(
    'Initialize-IbrRunSeal', 'Test-IbrRunSealEnabled', 'Test-IbrRunSeal', 'Assert-IbrRunSeal', 'Approve-IbrUnsealedRun', 'Open-IbrRunSeal', 'Save-IbrRunSeal',
    'Protect-IbrSealedLine', 'Add-IbrSealedFile', 'Remove-IbrSealedFile', 'Protect-IbrSealedText', 'Test-IbrSealedText'
)
