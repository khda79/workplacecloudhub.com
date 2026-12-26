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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDtwgWzYAzMqr75
# df7fVBuL8ZsMk+LJoGndBADKfzaYJaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIOcrbNGlUJtLMt9lmTU7rUFRlU06+AAjyGyx/E1n3jaDMA0GCSqG
# SIb3DQEBAQUABIIBgIXISd/uoxkWM6MYG3h+h7+hvimjtnpY6Rks9LAJsh2EV3Nn
# D+WqEhD/juKslQB+MQ0yLA4FnXmxX2fSTo+gMDXediinCJIiiYhs6k+aVyoqfH0P
# d4SDQ10KLmHHGq8ZXOL+aOl9zI5VR/6L8ZmkUNLeAV3eaMNCbGpSl94rRoeieEkc
# HFe/KoXgcBHG4Cg5Lh3/bUX+LgUw0+mZOjvIza/hcKBCUkNumOqAfaEYhH3za5HG
# IolgrWR9JIQhMwUOX7e28+T5L7yuFpjYGlc9QsQHejg3sxbeY58EF6Fx7NztWd1d
# qNq92sUgQiG2vHeQywILx78FL2F9ZTXxJfMK52ahpJisuFtZNumzUiQdfhrBWe6a
# GJsPIRmBzG8MoAqXiWwY97P9EZwlr5WlistNt5zJ/d0C82gZKindf/1PuqfR/IAy
# KO60NUVNB+64J1w+wsg9NHtTbPa/yCiBv0LgivwvmULwi/agMGg1e0l4SB9C88Ew
# RTDcIkBhQJaCCPG73KGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTJaMC8GCSqGSIb3DQEJBDEiBCDoVJZbJadQG86Veu/lj+hQeE3EWtxDZanc4hLz
# udxY7zANBgkqhkiG9w0BAQEFAASCAgAkBFDc87TrgPSazCP8VetuOyIYt7odYda8
# idCHWyeCL4OQUyCF+1FBYi108hysmjFnR97FVIlk1An/9yetmGsZ5N2ymCIEXvEv
# rqV6NpodZ6ri4od/Ep1ARUl0m7IFyQDHogp/CgpEA4LOZb+slnBRk8dzICHIji8k
# D7CfAjd7mCCw+MzCh3p89tL0L43UdxUS97RIkeJklzMs3zHx8jJgJXEE4/dJm5yN
# UiL94uO3nd0koms6POQemjF3ROtIRwNgsu7Gz0i0/uf7/TMP20zr0kRj78ya3v0y
# hsYWexAJGP4Zs/ZGUkGTabVKYXMv6OgBNbUCmnLIrrQMpi+yCA2mJwF5aacx62Xr
# W6xntu9ije5xhgoqHul31CObGimXyDMXdkN9jg7KJ6BYyhUYx+wxiZpMZW88i80p
# 01brXvcY/wkJE4p4OIq4UJ0jtkZ8bhj/LcUPq7K/DEAUmIWSIPioSeuxoZmJkYz0
# 6BZLlaW9/QZDOC34iw4vPzlSbsGiByG5xqrDlNqMPzdRBfVJbfV7QjPFmm4i4lrM
# KDoPx19rzPfOYY0fOl1sfc5RzWME4doguqUIgWtjiHsFd+id4cTcI1sbbYJeVi+Q
# qZTE0o35tW8kxC2SU9i9xrw7tJh4ot5ukLjuf/i1LIClvFb1/OTAc+lXfV1dry1S
# aJ8ydJOKtg==
# SIG # End signature block
