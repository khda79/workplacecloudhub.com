#Requires -Version 7.5
<#
.SYNOPSIS
    Opens a backup for the viewer: offline, read only, and without its secret values.

.DESCRIPTION
    Dot-sourced by the viewer and by its background runspace, after Gui.Masking.ps1 and
    Viewer.Menu.ps1. The engine opens and checks the backup; this file then keeps only what the
    viewer shows. Three rules:
    - no request: the Graph transport is replaced by one that refuses everything;
    - no write in a backup: files are only read. An encrypted archive is extracted by the engine to
      a temporary folder, which it overwrites and removes before the backup is shown;
    - no secret value: recognized secrets are replaced before the backup is handed to the window.
      Scripts and custom values stay in memory, hidden until "Show content" is asked for.

.VERSION
    0.4.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

$script:IbrViewerModuleFiles = @(
    'SmartM365.IntuneBackupRecovery.Core.psm1', 'SmartM365.IntuneBackupRecovery.Catalog.psm1', 'SmartM365.IntuneBackupRecovery.Graph.psm1',
    'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'SmartM365.IntuneBackupRecovery.Protection.psm1', 'SmartM365.IntuneBackupRecovery.Backup.psm1',
    'SmartM365.IntuneBackupRecovery.Validate.psm1', 'SmartM365.IntuneBackupRecovery.Mapping.psm1', 'SmartM365.IntuneBackupRecovery.Restore.psm1'
)
$script:IbrViewerTempName = '^SmartM365-IBR-(Open|Verify)-[0-9a-f]{32}$'

function Disable-IbrViewerNetwork {
    <#
    .SYNOPSIS
        Refuses every Graph request of this process, reads included.
    #>
    Set-IbrGraphTransport -Transport { throw 'The backup viewer works offline: the Graph request was refused, nothing was sent.' }
    Set-IbrGraphSessionMode -Mode ReadOnly -Reason 'backup viewer' -Confirm:$false
}

function Initialize-IbrViewerEngine {
    <#
    .SYNOPSIS
        Loads the engine, blocks the network, then returns the catalog.
    #>
    param([Parameter(Mandatory = $true)][string]$AppRoot)
    foreach ($file in $script:IbrViewerModuleFiles) { Import-Module (Join-Path $AppRoot $file) -Force -Global }
    Disable-IbrViewerNetwork
    return (Import-IbrCatalog -Path (Join-Path $AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName))
}

function Get-IbrViewerProtectionKind {
    <#
    .SYNOPSIS
        What is needed to open a backup: None (folder), Password or Certificate.
    #>
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-IbrArchivePath -Path $Path)) { return 'None' }
    return [string](Read-IbrArchiveHeader -Path $Path).protection.kind
}

function Format-IbrViewerTime {
    <#
    .SYNOPSIS
        Graph or manifest time as yyyy-MM-dd HH:mm (UTC); any other text is returned as it is.
    #>
    param([AllowEmptyString()][string]$Time)
    if ($Time -match '^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2})') { return '{0} {1}' -f $Matches[1], $Matches[2] }
    return $Time
}

function Get-IbrViewerSecretState {
    <#
    .SYNOPSIS
        Secret fields of an object, by path and state. Never a value.
    #>
    param([Parameter(Mandatory = $true)]$Information, [AllowEmptyCollection()][string[]]$MaskedPath = @())
    $states = [ordered]@{}
    foreach ($entry in @(Get-IbrObjectPropertyOrDefault $Information 'secretsNotExported' @())) { if ($entry) { $states[([string]$entry -replace ' \(.*$', '')] = 'Not in the backup' } }
    foreach ($entry in @(Get-IbrObjectPropertyOrDefault $Information 'secretsIncluded' @())) { if ($entry) { $states[([string]$entry -replace ' \(.*$', '')] = 'Present, hidden' } }
    # A value replaced by the masking and listed nowhere: the backup has it. A listed path can point to its holder.
    foreach ($path in $MaskedPath) { if (-not $states.Contains($path) -and -not $states.Contains(($path -replace '\.value$', ''))) { $states[$path] = 'Present, hidden' } }
    foreach ($path in $states.Keys) { [pscustomobject]@{ Path = [string]$path; State = [string]$states[$path] } }
}

function ConvertTo-IbrViewerBackup {
    <#
    .SYNOPSIS
        Backup as shown by the viewer, from the source opened by the engine: rows for the lists and
        details without secret values. The source itself is not kept.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Source, [Parameter(Mandatory = $true)][psobject]$Catalog)
    $types = @{}
    $places = @{}
    foreach ($type in @($Catalog.types)) { $types[[string]$type.key] = $type }
    $empty = [pscustomobject]@{}
    $rows = [Collections.Generic.List[object]]::new()
    $details = [Collections.Generic.List[object]]::new()
    foreach ($item in @($Source.Items)) {
        $problems = [Collections.Generic.List[string]]::new()
        foreach ($problem in @($item.Problems)) { $problems.Add([string]$problem) }
        $information = $null; $object = $null; $assignments = @(); $secrets = @()
        if ($null -ne $item.Envelope) {
            # Closed by default: an object that cannot be masked is listed, its content is dropped.
            try {
                if ((Get-IbrObjectPropertyOrDefault $item.Envelope 'object' $null) -isnot [Management.Automation.PSCustomObject] -or $null -eq (Get-IbrObjectPropertyOrDefault $item.Envelope 'ibr' $null)) { throw 'unexpected file content' }
                $display = Get-IbrGuiDisplayObject -Envelope $item.Envelope -ShowContent
                $maskedAssignments = @(if ($null -ne $item.Assignments -and @($item.Assignments).Count) { (Get-IbrGuiDisplayObject -Envelope ([pscustomobject]@{ ibr = $empty; object = [pscustomobject]@{ list = @($item.Assignments) } }) -ShowContent).Object.list })
                $secrets = @(Get-IbrViewerSecretState -Information $item.Envelope.ibr -MaskedPath $display.SecretPaths)
                $information = $item.Envelope.ibr; $object = $display.Object; $assignments = $maskedAssignments
            }
            catch { $information = $null; $object = $null; $assignments = @(); $secrets = @(); $problems.Add('The object cannot be shown: ' + $_.Exception.Message) }
        }
        $typeKey = [string]$item.TypeKey
        if (-not $places.ContainsKey($typeKey)) { $places[$typeKey] = Get-IbrViewerMenuPlace -TypeKey $typeKey }
        $place = $places[$typeKey]
        $type = $types[[string]$item.TypeKey]
        $limitations = @(if ($null -ne $information) { foreach ($note in @(Get-IbrObjectPropertyOrDefault $information 'limitations' @())) { if ($note) { $note } } })
        $warnings = @(if ($null -ne $information) { foreach ($note in @(Get-IbrObjectPropertyOrDefault $information 'warnings' @())) { if ($note) { $note } } })
        $missing = 0
        foreach ($secret in $secrets) { if ($secret.State -eq 'Not in the backup') { $missing++ } }
        $index = $rows.Count
        $rows.Add([pscustomobject][ordered]@{
                Index       = $index
                Menu        = $place.Menu
                SubMenu     = $place.SubMenu
                TypeKey     = [string]$item.TypeKey
                TypeName    = $(if ($null -ne $type) { [string]$type.displayName } else { [string]$item.TypeKey })
                Name        = [string]$item.DisplayName
                Id          = [string]$item.SourceId
                Description = $(if ($null -ne $object) { [string](Get-IbrObjectPropertyOrDefault $object 'description' '') } else { '' })
                Modified    = $(if ($null -ne $object) { Format-IbrViewerTime -Time ([string](Get-IbrObjectPropertyOrDefault $object 'lastModifiedDateTime' '')) } else { '' })
                Assignments = $assignments.Count
                Limited     = $limitations.Count -gt 0
                Notes       = $limitations.Count + $warnings.Count
                State       = $(if ($problems.Count) { 'Problem' } elseif ($limitations.Count) { 'Limited' } elseif ($missing) { 'Secret missing' } elseif ($warnings.Count) { 'Note' } else { '' })
                SecretsMissing = $missing
                SecretsHidden  = $secrets.Count - $missing
                Readable    = $null -ne $object
                Problems    = $problems -join ' | '
            })
        $details.Add([pscustomobject]@{
                File        = [string]$item.File
                Envelope    = $(if ($null -ne $object) { [pscustomobject]@{ ibr = $information; object = $object } } else { $null })
                Assignments = $assignments
                Secrets     = $secrets
                Problems    = $problems.ToArray()
            })
    }
    $manifest = $Source.Manifest
    return [pscustomobject]@{
        Path          = [string]$Source.Path
        Encrypted     = [bool]$Source.Encrypted
        TenantId      = [string](Get-IbrObjectPropertyOrDefault $manifest 'tenantId' '')
        TenantName    = [string](Get-IbrObjectPropertyOrDefault $manifest 'tenantDisplayName' '')
        CreatedUtc    = [string](Get-IbrObjectPropertyOrDefault $manifest 'createdUtc' '')
        Status        = [string](Get-IbrObjectPropertyOrDefault $manifest 'status' '')
        ToolVersion   = [string](Get-IbrObjectPropertyOrDefault $manifest 'toolVersion' '')
        IntuneRelease = $(if ([string](Get-IbrObjectPropertyOrDefault $manifest 'intuneServiceReleaseStatus' '') -eq 'Available') { [string]$manifest.intuneServiceRelease } else { 'Unknown' })
        SecretValues  = [int](Get-IbrObjectPropertyOrDefault $manifest 'secretValues' 0)
        Warnings      = @(Get-IbrObjectPropertyOrDefault $manifest 'warnings' @())
        TypeResults   = @(Get-IbrObjectPropertyOrDefault $manifest 'types' @())
        Unclassified  = @(Get-IbrObjectPropertyOrDefault $manifest 'unclassified' @())
        Integrity     = [pscustomobject]@{ Valid = [bool]$Source.Integrity.Valid; Errors = @($Source.Integrity.Errors); Warnings = @($Source.Integrity.Warnings); Note = [string]$Source.Integrity.Note }
        References    = $Source.References
        Rows          = $rows.ToArray()
        Details       = $details.ToArray()
    }
}

function Open-IbrViewerBackup {
    <#
    .SYNOPSIS
        Opens a backup folder or an encrypted archive. The password is released in every case,
        also when the archive cannot be opened.
    #>
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][psobject]$Catalog, [AllowNull()][Security.SecureString]$Password)
    try {
        Disable-IbrViewerNetwork
        $protection = if ($null -ne $Password) { [pscustomobject]@{ Kind = 'Password'; Password = $Password; Iterations = 0 } } else { $null }
        return (ConvertTo-IbrViewerBackup -Source (Open-IbrBackupSource -Path $Path -Catalog $Catalog -Protection $protection) -Catalog $Catalog)
    }
    finally { if ($null -ne $Password) { $Password.Dispose() } }
}

function Get-IbrViewerLeftoverFolder {
    <#
    .SYNOPSIS
        Decrypted folders left in the temporary folder by a process that was killed while it opened
        an archive. Removable tells that the folder is old enough (24 hours) not to be in use.
    #>
    param([string]$TempPath = [IO.Path]::GetTempPath(), [int]$MinimumHours = 24)
    foreach ($folder in @(Get-ChildItem -LiteralPath $TempPath -Directory -Filter 'SmartM365-IBR-*' -ErrorAction SilentlyContinue)) {
        if ($folder.Name -cnotmatch $script:IbrViewerTempName) { continue }
        $time = if ($folder.CreationTimeUtc -gt $folder.LastWriteTimeUtc) { $folder.CreationTimeUtc } else { $folder.LastWriteTimeUtc }
        [pscustomobject]@{ Path = $folder.FullName; TimeUtc = $time; Removable = $time -lt [datetime]::UtcNow.AddHours(-$MinimumHours) }
    }
}

function Remove-IbrViewerLeftoverFolder {
    <#
    .SYNOPSIS
        Overwrites and removes one leftover folder, after the confirmation given in the window. Checks
        again its name, place and age, and refuses a folder that holds a link.
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param([Parameter(Mandatory = $true)][string]$Path, [string]$TempPath = [IO.Path]::GetTempPath(), [int]$MinimumHours = 24)
    $found = @(Get-IbrViewerLeftoverFolder -TempPath $TempPath -MinimumHours $MinimumHours | Where-Object { $_.Path -eq $Path -and $_.Removable })
    if ($found.Count -ne 1) { throw "This folder is not a leftover of the tool, or it is too recent: $Path" }
    $entries = @(Get-Item -LiteralPath $Path -Force) + @(Get-ChildItem -LiteralPath $Path -Recurse -Force)
    if (@($entries | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }).Count) { throw "This folder holds a link and was not removed: $Path" }
    if ($PSCmdlet.ShouldProcess($Path, 'Overwrite and remove the decrypted files')) { Remove-IbrPlainFolder -Path $Path }
}
