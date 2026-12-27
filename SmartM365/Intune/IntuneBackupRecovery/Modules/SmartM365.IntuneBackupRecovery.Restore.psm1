#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - restore engine.

.DESCRIPTION
    Restore pipeline:
      1. Import-IbrRestoreSource: integrity check, envelopes, assignments; damaged items blocked.
      2. Target inventory and reference map (Mapping module).
      3. New-IbrRestorePlan: mode, support gate, flags, references, dependencies, order.
      4. Invoke-IbrRestorePlan: run folder, JSONL journal, pre-change snapshots, writes,
         assignments, deferred operations, post-restore validation, JSON and HTML report.
      5. Resume (-ResumeRunFolder) and rollback (Invoke-IbrRestoreRollback) from the journal.
    Modes: MissingOnly, MissingAndUpdate, Copy (new objects with a suffix, no assignments),
    AssignmentsOnly. Types whose real restore was not validated (None, ExportOnly) are
    written only to a Test target with -AllowUnvalidatedTypes. An app with content is created only when
    Enable-IbrPackageRestore was called and its package, checked completely, is in the package
    library; an existing app and its content are never changed. Nothing in the journal, the
    report or the log contains object values.

.VERSION
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Graph.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Backup.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Mapping.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Seal.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Validate.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Protection.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Packages.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Installers.psm1') -Scope Local

$script:IbrPlanSchemaVersion = 1
$script:IbrJournalName = 'journal.jsonl'
$script:IbrPlanName = 'plan.json'
$script:IbrRunMappingName = 'mapping.json'
$script:IbrReportName = 'report.json'
$script:IbrReportHtmlName = 'report.html'
$script:IbrSnapshotFolder = 'snapshot'
$script:IbrWriteActions = @('Create', 'Update', 'Assign')
# Levels whose restore was never proved on a real tenant: validation mode on a Test tenant only.
$script:IbrUnvalidatedLevels = @('None', 'ExportOnly')
# Level of the creation of an app with its package, proved on a test tenant for each kind of file (2026-12-27).
$script:IbrPackageCreateLevel = 'Partial'

#region Source

function Import-IbrRestoreSource {
    <#
    .SYNOPSIS
        Loads a backup for a restore. The whole backup is refused when its manifest cannot be
        used; an item whose files are damaged, not in the manifest or that does not pass the item
        checks is Blocked, and the others stay usable. An item whose content does not have the
        expected shape has no Envelope: nothing after this function uses it. A file that is not in
        the manifest is never read. Content gives the files of an archive opened in memory; Path is
        then only its name.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][psobject]$Catalog, [AllowNull()][psobject]$Content)

    if ($null -ne $Content) { $resolved = $Content.Root }
    else {
        $resolved = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
        if (Test-Path -LiteralPath $resolved -PathType Container) { $Content = Get-IbrFolderContent -Path $resolved }
    }
    $integrity = Test-IbrBackupIntegrity -Path $resolved -Content $Content
    if ($null -eq $integrity.Manifest) { throw ("Backup {0} cannot be used: {1}" -f $resolved, ($integrity.Errors -join ' ')) }
    if ($resolved.EndsWith('.partial')) { throw "Backup $resolved was interrupted (.partial folder) and must not be used." }
    $schemaErrors = @($integrity.Errors | Where-Object { $_ -like 'Backup schema version*' })
    if ($schemaErrors.Count -gt 0) { throw ($schemaErrors -join ' ') }
    $badFiles = [Collections.Generic.HashSet[string]]::new([string[]]@($integrity.BadFiles), [StringComparer]::OrdinalIgnoreCase)
    $listedFiles = [Collections.Generic.HashSet[string]]::new([string[]]@($integrity.ListedFiles), [StringComparer]::OrdinalIgnoreCase)

    $references = $null
    if ($Content.Files.ContainsKey('references.json') -and $listedFiles.Contains('references.json') -and -not $badFiles.Contains('references.json')) {
        try { $references = Read-IbrContentJson -Content $Content -RelativePath 'references.json' } catch { $references = $null }
        if ($references -isnot [Management.Automation.PSCustomObject]) {
            $references = $null
            Add-IbrIntegrityError -Integrity $integrity -Message 'references.json cannot be read: the names of the groups and other references are unknown.'
        }
    }

    # Secret values (only in encrypted backups made with "Include secrets"). Kept in memory only.
    $secretsByKey = @{}
    if ($Content.Files.ContainsKey('secrets.json') -and $listedFiles.Contains('secrets.json') -and -not $badFiles.Contains('secrets.json')) {
        # The message never says what was read: the file holds secret values.
        $secretEntries = $null
        try { $secretEntries = (Read-IbrContentJson -Content $Content -RelativePath 'secrets.json').items } catch { $secretEntries = $null }
        $unreadable = $secretEntries -isnot [Collections.IList]
        if (-not $unreadable) {
            foreach ($entry in $secretEntries) {
                $values = $null
                if ($entry -is [Management.Automation.PSCustomObject] -and $null -ne $entry.PSObject.Properties['secrets']) { $values = $entry.secrets }
                $valid = $values -is [Collections.IList] -and (Get-IbrPropertyText $entry 'typeKey') -and (Get-IbrPropertyText $entry 'sourceId') -and @($values | Where-Object { $_ -isnot [Management.Automation.PSCustomObject] }).Count -eq 0
                if ($valid) { $secretsByKey[('{0}|{1}' -f $entry.typeKey, $entry.sourceId)] = @($values) } else { $unreadable = $true }
            }
        }
        if ($unreadable) { Add-IbrIntegrityError -Integrity $integrity -Message 'secrets.json cannot be read completely: some secret values of the backup are not available.' }
    }

    # Object files by type folder.
    $filesByType = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($relative in $Content.Names) {
        $parts = $relative.Split('/')
        if ($parts.Count -ne 2 -or -not $parts[1].EndsWith('.json', [StringComparison]::OrdinalIgnoreCase) -or $parts[1].EndsWith('.assignments.json', [StringComparison]::OrdinalIgnoreCase)) { continue }
        if (-not $filesByType.ContainsKey($parts[0])) { $filesByType[$parts[0]] = [Collections.Generic.List[object]]::new() }
        $filesByType[$parts[0]].Add([pscustomobject]@{ Name = $parts[1]; Relative = $relative })
    }

    $items = [Collections.Generic.List[object]]::new()
    foreach ($typeResult in @($integrity.Manifest.types)) {
        $typeKey = [string]$typeResult.key
        if (-not $filesByType.ContainsKey($typeKey)) { continue }
        $type = @($Catalog.types | Where-Object { $_.key -eq $typeKey }) | Select-Object -First 1
        foreach ($file in @($filesByType[$typeKey] | Sort-Object Name)) {
            $relative = $file.Relative
            $record = [pscustomobject][ordered]@{
                Key         = ''
                TypeKey     = $typeKey
                Type        = $type
                SourceId    = ''
                DisplayName = [IO.Path]::GetFileNameWithoutExtension($file.Name)
                File        = $relative
                Envelope    = $null
                Assignments = $null
                Secrets     = $null
                Problems    = [Collections.Generic.List[string]]::new()
            }
            if (-not $listedFiles.Contains($relative)) {
                $record.Problems.Add('The file is not listed in the manifest of the backup: it is refused and was not read.')
                $record.Key = '{0}|{1}' -f $typeKey, $relative
                $items.Add($record)
                continue
            }
            $changed = $badFiles.Contains($relative)
            if ($changed) { $record.Problems.Add('The file is missing or was changed after the backup (hash mismatch).') }
            try { $record.Envelope = Read-IbrContentJson -Content $Content -RelativePath $relative }
            catch { $record.Problems.Add('The file cannot be read: ' + $_.Exception.Message) }
            if ($null -ne $record.Envelope -or $record.Problems.Count -eq 0) {
                $shapeProblems = @(Test-IbrBackupEnvelope -Envelope $record.Envelope)
                if ($shapeProblems.Count -gt 0) {
                    # Kept for the lists only: what identifies the object, when it can be read.
                    foreach ($problem in $shapeProblems) { $record.Problems.Add($problem) }
                    $record.SourceId = Get-IbrPropertyText $record.Envelope 'ibr.sourceId'
                    $name = Get-IbrPropertyText $record.Envelope 'ibr.displayName'
                    if ($name) { $record.DisplayName = $name }
                    $record.Envelope = $null
                }
            }
            if ($null -ne $record.Envelope) {
                $record.SourceId = Get-IbrPropertyText $record.Envelope 'ibr.sourceId'
                $name = Get-IbrPropertyText $record.Envelope 'ibr.displayName'
                if ($name) { $record.DisplayName = $name }
                if ($null -eq $type) { $record.Problems.Add(("Type {0} is not in this version of the catalog." -f $typeKey)) }
                else {
                    # App protection read from a typed collection (iosManagedAppProtections): Graph omits the root
                    # @odata.type of the item (every real backup, f2-wavea 2026-12-22); the collection fixes it. Set in
                    # memory only, the backup file and its hash are unchanged.
                    $object = Get-IbrObjectPropertyOrDefault $record.Envelope 'object' $null
                    $endpoint = Get-IbrPropertyText $record.Envelope 'ibr.endpoint'
                    if ([string]$type.adapter -eq 'AppProtection' -and $null -ne $object -and $endpoint -and -not (Get-IbrPropertyText $object '@odata.type')) {
                        $segment = ($endpoint.Split('?')[0].TrimEnd('/') -split '/')[-1]
                        $candidate = if ($segment -match '^[A-Za-z0-9]+s$') { '#microsoft.graph.' + $segment.Substring(0, $segment.Length - 1) } else { '' }
                        if ($candidate -and (Test-IbrCollectionODataType -Endpoint $endpoint -ODataType $candidate)) { $object | Add-Member -NotePropertyName '@odata.type' -NotePropertyValue $candidate -Force }
                    }
                    foreach ($problem in @(Test-IbrBackupItem -Envelope $record.Envelope -Type $type)) { $record.Problems.Add($problem) }
                }
                $assignmentsFile = Get-IbrPropertyText $record.Envelope 'ibr.assignmentsFile'
                if ($assignmentsFile) {
                    $assignmentsRelative = '{0}/{1}' -f $typeKey, $assignmentsFile
                    if (-not $Content.Files.ContainsKey($assignmentsRelative)) { $assignmentsRelative = Get-IbrRelativePath -Root $resolved -Path (Join-Path (Join-Path $resolved $typeKey) $assignmentsFile) }
                    if ($badFiles.Contains($assignmentsRelative)) { $record.Problems.Add('The assignments file is missing or was changed after the backup.') }
                    elseif (-not $listedFiles.Contains($assignmentsRelative)) { $record.Problems.Add('The assignments file is not listed in the manifest of the backup: it is refused and was not read.') }
                    else {
                        try {
                            $assignments = (Read-IbrContentJson -Content $Content -RelativePath $assignmentsRelative).assignments
                            if ($assignments -isnot [Collections.IList]) { throw 'it does not hold a list of assignments.' }
                            foreach ($assignment in $assignments) {
                                if ($assignment -isnot [Management.Automation.PSCustomObject] -or $null -eq $assignment.PSObject.Properties['target'] -or $assignment.target -isnot [Management.Automation.PSCustomObject]) { throw 'it holds an assignment without a target.' }
                            }
                            $record.Assignments = @($assignments)
                        }
                        catch { $record.Problems.Add('The assignments file cannot be read: ' + $_.Exception.Message) }
                    }
                }
            }
            # The id read in a changed file is not trusted: the file name is the key, so it cannot take the place of another object.
            $record.Key = '{0}|{1}' -f $typeKey, $(if ($record.SourceId -and -not $changed) { $record.SourceId } else { $relative })
            if ($secretsByKey.ContainsKey($record.Key)) { $record.Secrets = $secretsByKey[$record.Key] }
            $items.Add($record)
        }
    }
    Update-IbrSettingReference -Item $items
    [void](Update-IbrBackupSchema -Manifest $integrity.Manifest -Envelope @($items | ForEach-Object Envelope | Where-Object { $null -ne $_ }))
    return [pscustomobject]@{
        Path       = $resolved
        Manifest   = $integrity.Manifest
        Integrity  = $integrity
        References = $references
        Items      = $items.ToArray()
    }
}

function Add-IbrIntegrityError {
    # A file whose hash is right but whose content cannot be used: reported with the integrity check.
    param([Parameter(Mandatory = $true)][psobject]$Integrity, [Parameter(Mandatory = $true)][string]$Message)
    $Integrity.Errors = @($Integrity.Errors) + @($Message)
    $Integrity.Valid = $false
}

function Write-IbrItemFinding {
    # One line per object that cannot be used: the hashes of the backup can all be right.
    param([AllowEmptyCollection()][object[]]$Item)
    foreach ($entry in @($Item | Where-Object { $_.Problems.Count -gt 0 })) { Write-IbrLog ('Object blocked, it cannot be used (the others can): {0}: {1}' -f $entry.File, (@($entry.Problems) -join ' ')) -Level WARN }
}

function Write-IbrIntegrityFinding {
    param([Parameter(Mandatory = $true)][psobject]$Integrity)
    foreach ($message in @($Integrity.Warnings)) { Write-IbrLog $message -Level WARN }
    foreach ($message in @($Integrity.Errors)) { Write-IbrLog $message -Level ERROR }
    if (-not $Integrity.Valid) { Write-IbrLog 'The backup does not pass its integrity check: the objects concerned are blocked, the others can be restored.' -Level WARN }
}

function Open-IbrBackupSource {
    <#
    .SYNOPSIS
        Loads a backup folder or an encrypted archive for a restore, a comparison or the explorer.
        An archive is authenticated, then read in memory: no plaintext file is written. Only a very
        large one is extracted to a temporary folder, overwritten and removed before the function
        returns. Path stays the archive path; Encrypted tells which kind was opened. The findings of the integrity check
        are logged, for the command line and the window.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][psobject]$Catalog, [AllowNull()][psobject]$Protection)
    if (-not (Test-IbrArchivePath -Path $Path)) {
        $source = Import-IbrRestoreSource -Path $Path -Catalog $Catalog
        $source | Add-Member -NotePropertyName Encrypted -NotePropertyValue $false -Force
        Write-IbrIntegrityFinding -Integrity $source.Integrity
        Write-IbrItemFinding -Item $source.Items
        return $source
    }
    $archive = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
    $temp = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IBR-Open-' + [guid]::NewGuid().ToString('N'))
    $folder = Join-Path $temp ([IO.Path]::GetFileNameWithoutExtension($archive))
    $content = $null
    try {
        $content = Open-IbrArchiveContent -Path $archive -Protection $Protection
        if ($null -ne $content) { $source = Import-IbrRestoreSource -Path $archive -Catalog $Catalog -Content $content }
        else {
            [void](Expand-IbrEncryptedBackup -Path $archive -Protection $Protection -Destination $folder -Confirm:$false)
            $source = Import-IbrRestoreSource -Path $folder -Catalog $Catalog
        }
        $source.Path = $archive
        $source | Add-Member -NotePropertyName Encrypted -NotePropertyValue $true -Force
        Write-IbrLog ("Encrypted backup opened: {0} ({1} objects)" -f $archive, @($source.Items).Count)
        Write-IbrIntegrityFinding -Integrity $source.Integrity
        Write-IbrItemFinding -Item $source.Items
        return $source
    }
    finally {
        Close-IbrBackupContent -Content $content
        if (Test-Path -LiteralPath $temp) { Remove-IbrPlainFolder -Path $temp }
    }
}

#endregion

#region Plan

function Enable-IbrPackageRestore {
    <#
    .SYNOPSIS
        Allows a restore of this backup to create the apps (Win32, MSI, MSIX, macOS, iOS, Android) whose package is in the package library.
        Without this call, an app with content is never created. Only the objects of the source in memory
        change, never the catalog: each app gets the entry of its package (Package), or the reason why it
        cannot be created. An app is created with its package or not at all; an existing app only gets its
        assignments. The package itself is read and checked by the plan, then again before the creation.
        Returns the number of apps that have a saved package.
    #>
    [CmdletBinding()]
    [OutputType([int])]
    param([Parameter(Mandatory = $true)][psobject]$Source, [Parameter(Mandatory = $true)][string]$StoreRoot, [AllowNull()][psobject]$Protection)
    $entries = @{}
    foreach ($entry in @($Source.Integrity.Packages | Where-Object { $null -ne $_ })) { $entries[(Get-IbrPropertyText $entry 'appId')] = $entry }
    $packageType = $null
    $count = 0
    foreach ($item in @($Source.Items | Where-Object { [string]$_.TypeKey -eq 'AppWithContent' -and $null -ne $_.Type -and $null -ne $_.Envelope })) {
        $package = [pscustomobject]@{ Entry = $entries[[string]$item.SourceId]; StoreRoot = $StoreRoot; TenantId = [string]$Source.Manifest.tenantId; Protection = $Protection; Problem = '' }
        if (-not (Get-IbrPackageKind -ODataType (Get-IbrPropertyText $item.Envelope.object '@odata.type'))) { $package.Problem = 'This type of app cannot be created with its package by this version.' }
        elseif ($null -eq $Source.Integrity.Packages) { $package.Problem = 'The backup was made without the app packages: the app cannot be created.' }
        elseif ($null -eq $package.Entry -or (Get-IbrPropertyText $package.Entry 'status') -ne 'Saved') { $package.Problem = ('The package of the app was not saved with the backup ({0}): the app cannot be created.' -f $(if ($null -eq $package.Entry) { 'not listed' } else { Get-IbrPropertyText $package.Entry 'status' })) }
        elseif ((Get-IbrPropertyText $item.Envelope.object 'activeInstallScript.targetId') -or (Get-IbrPropertyText $item.Envelope.object 'activeUninstallScript.targetId')) { $package.Problem = 'The app is installed or removed by a script kept in Intune, which is not in the backup: the app cannot be created.' }
        $item | Add-Member -NotePropertyName Package -NotePropertyValue $package -Force
        if ($package.Problem) { continue }
        if ($null -eq $packageType) {
            $packageType = Copy-IbrJsonValue $item.Type
            $packageType.restore.allowedActions = @('Create', 'AssignOnly')
            $packageType.restore.removeOnWrite = @('categories', 'relationships', 'isAssigned', 'dependentAppCount', 'supersedingAppCount', 'supersededAppCount', 'uploadState', 'publishingState')
            foreach ($rule in @(@('compareIgnore', @('uploadState', 'publishingState', 'dependentAppCount', 'supersedingAppCount', 'supersededAppCount', 'committedContentVersion', 'size')), @('deferredReferencePaths', @('relationships')), @('sideWritten', @('categories')))) {
                $packageType.restore | Add-Member -NotePropertyName $rule[0] -NotePropertyValue $rule[1] -Force
            }
            $packageType.knownLimitations = @(
                'An app that already exists in the target is never changed: only its assignments are applied, its content stays the one of the target.',
                'Validated on a test tenant with fictitious files only: the installation on a device was not tested.')
        }
        $item.Type = $packageType
        $count++
    }
    return $count
}

function Get-IbrRestorePackage {
    # Package a restore can use to create this object (Enable-IbrPackageRestore), or nothing.
    param([AllowNull()][psobject]$SourceItem)
    $package = Get-IbrObjectPropertyOrDefault $SourceItem 'Package' $null
    if ($null -ne $package -and -not $package.Problem) { return $package }
}

function Get-IbrRestoreLevel {
    # Validated level that applies to one action on one object.
    param([Parameter(Mandatory = $true)][psobject]$SourceItem, [Parameter(Mandatory = $true)][string]$Action)
    if ($Action -eq 'Create' -and $null -ne (Get-IbrRestorePackage -SourceItem $SourceItem)) { return $script:IbrPackageCreateLevel }
    return [string]$SourceItem.Type.supportValidated
}

function Open-IbrRestorePackage {
    # Opens the package of an app after its complete check. The caller closes it.
    param([Parameter(Mandatory = $true)][psobject]$Package)
    return (Open-IbrBackupPackage -Entry $Package.Entry -StoreRoot $Package.StoreRoot -TenantId $Package.TenantId -Protection $Package.Protection)
}

function Get-IbrPackageWritePreview {
    # Writes that send and publish the package of an app; Intune gives the ids between < and >.
    # Unfinished: what an interrupted upload left (Get-IbrUnfinishedContent); it is not created again.
    param([Parameter(Mandatory = $true)][string]$AppPath, [Parameter(Mandatory = $true)][string]$ODataType, [AllowNull()][psobject]$Unfinished)
    $versions = Get-IbrContentVersionPath -AppPath $AppPath -ODataType $ODataType
    if ($null -eq $Unfinished) { "POST $versions" }
    if ($null -eq $Unfinished -or -not $Unfinished.FileId) { "POST $versions/<version>/files" }
    return @("POST $versions/<version>/files/<file>/renewUpload", "POST $versions/<version>/files/<file>/commit", "PATCH $AppPath")
}

function New-IbrPlanItem {
    param($SourceItem, [int]$Order)
    return [pscustomobject][ordered]@{
        order              = $Order
        key                = $SourceItem.Key
        typeKey            = $SourceItem.TypeKey
        sourceId           = $SourceItem.SourceId
        displayName        = $SourceItem.DisplayName
        file               = $SourceItem.File
        layer              = if ($null -ne $SourceItem.Type) { [int]$SourceItem.Type.restoreLayer } else { 99 }
        action             = 'Skip'
        targetId           = ''
        targetDisplayName  = ''
        match              = 'None'
        assign             = $false
        droppedAssignments = [Collections.Generic.List[int]]::new()
        reasons            = [Collections.Generic.List[string]]::new()
        limitations        = [Collections.Generic.List[string]]::new()
        notes              = [Collections.Generic.List[string]]::new()
        dependsOn          = [Collections.Generic.List[string]]::new()
        reversibility      = 'NotApplicable'
    }
}

function Set-IbrPlanBlocked {
    param($PlanItem, [string]$Reason)
    $PlanItem.action = 'Blocked'
    $PlanItem.assign = $false
    if ($Reason -and -not $PlanItem.reasons.Contains($Reason)) { $PlanItem.reasons.Add($Reason) }
}

function Get-IbrPerAssignmentPath {
    <#
    .SYNOPSIS
        Path of the assignment collection of a type that writes its assignments one by one
        (restore.assign.method PerAssignment), or '' for a type that uses the assign action.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$Type)
    $spec = Get-IbrRestoreSpec -Type $Type
    $assign = if ($null -ne $spec) { Get-IbrObjectPropertyOrDefault $spec 'assign' $null } else { $null }
    if ($null -eq $assign -or [string]$assign.method -ne 'PerAssignment') { return '' }
    return [string]$assign.path
}

function Get-IbrPlanWritePattern {
    <#
    .SYNOPSIS
        Writes a plan may send, for Set-IbrGraphWritePolicy: Allowed (POST to the create
        endpoint of each object to create, writes under each object to update, POST of the assign
        action when the plan assigns) and Create (create pattern -> collection of the new object,
        so that writes under an object created by the run are allowed). Anything else is refused.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Plan,
        [Parameter(Mandatory = $true)][psobject]$Source,
        # Change preview (Get-IbrPlanChangePreview): only the writes it found needed are allowed.
        [object[]]$Preview
    )
    $patterns = [Collections.Generic.List[string]]::new()
    $create = [ordered]@{}
    $previewByKey = @{}
    foreach ($entry in @($Preview | Where-Object { $null -ne $_ })) { $previewByKey[[string]$entry.key] = $entry }
    foreach ($item in @($Plan.items | Where-Object { $_.action -in $script:IbrWriteActions })) {
        $sourceItem = @($Source.Items | Where-Object { $_.Key -eq $item.key }) | Select-Object -First 1
        if ($null -eq $sourceItem -or $null -eq $sourceItem.Type) { continue }
        $root = '/{0}{1}' -f [string]$sourceItem.Type.api, [string]$sourceItem.Envelope.ibr.endpoint
        $escaped = [regex]::Escape($root)
        $target = if ($item.targetId) { [regex]::Escape([string]$item.targetId) } else { '[^/]+' }
        switch ([string]$item.action) {
            'Create' {
                $createPath = [string](Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $sourceItem.Type) 'createPath' '')
                $createPattern = if ($createPath) { '^POST ' + [regex]::Escape(('/{0}{1}' -f [string]$sourceItem.Type.api, $createPath)) + '$' }
                elseif ([string]$sourceItem.Type.adapter -eq 'EndpointSecurityIntents') { '^POST ' + [regex]::Escape('/{0}/deviceManagement/templates/' -f [string]$sourceItem.Type.api) + '[^/]+/createInstance$' }
                else { '^POST ' + $escaped + '$' }
                $patterns.Add($createPattern)
                $create[$createPattern] = $root
                foreach ($childSpec in @(Get-IbrLinkedChildSpec -Type $sourceItem.Type)) {
                    if (@(Get-IbrLinkedChild -Object $sourceItem.Envelope.object -ChildSpec $childSpec).Count -gt 0) { $patterns.Add('^POST ' + [regex]::Escape(('/{0}{1}' -f [string]$sourceItem.Type.api, [string]$childSpec.path)) + '$') }
                }
            }
            'Update' {
                if ($previewByKey.ContainsKey([string]$item.key)) {
                    # With a preview: the object write only when the target differs.
                    if (@($previewByKey[[string]$item.key].objectChanges).Count -gt 0) { $patterns.Add('^(PATCH|PUT) ' + $escaped + '/' + $target + '(/.*)?$') }
                    # A POST the preview listed under the object (for example the scheduled actions of a compliance policy), exactly.
                    foreach ($write in @($previewByKey[[string]$item.key].writes | Where-Object { ([string]$_).StartsWith('POST ' + $root + '/' + [string]$item.targetId + '/', [StringComparison]::Ordinal) -and -not ([string]$_).EndsWith('/assign') })) { $patterns.Add('^' + [regex]::Escape([string]$write) + '$') }
                }
                else { $patterns.Add('^(POST|PATCH|PUT) ' + $escaped + '/' + $target + '(/.*)?$') }
            }
        }
        $assignNeeded = $item.assign -and $item.action -ne 'Create'
        if ($assignNeeded -and $previewByKey.ContainsKey([string]$item.key)) {
            $itemPreview = $previewByKey[[string]$item.key]
            $assignNeeded = (@($itemPreview.assignmentsAdded).Count + @($itemPreview.assignmentsRemoved).Count + @($itemPreview.assignmentsChanged).Count) -gt 0
        }
        if ($assignNeeded) {
            $perAssignment = Get-IbrPerAssignmentPath -Type $sourceItem.Type
            if (-not $perAssignment) { $patterns.Add('^POST ' + $escaped + '/' + $target + '/' + (Get-IbrAssignSuffix -Type $sourceItem.Type) + '$') }
            elseif ($previewByKey.ContainsKey([string]$item.key)) {
                # The assignment writes the preview listed, exactly.
                foreach ($write in @($previewByKey[[string]$item.key].writes | Where-Object { ([string]$_) -match ('^(POST|DELETE) ' + $escaped + '/' + $target + '/' + [regex]::Escape($perAssignment) + '(/[^/]+)?$') })) { $patterns.Add('^' + [regex]::Escape([string]$write) + '$') }
            }
            else { $patterns.Add('^POST ' + $escaped + '/' + $target + '/' + [regex]::Escape($perAssignment) + '$'); $patterns.Add('^DELETE ' + $escaped + '/' + $target + '/' + [regex]::Escape($perAssignment) + '/[^/]+$') }
        }
    }
    return [pscustomobject]@{ Allowed = @($patterns | Select-Object -Unique); Create = $create }
}

function Get-IbrAssignmentLabel {
    <#
    .SYNOPSIS
        Readable label of an assignment: target kind, group or filter name when known, never a value.
    #>
    param($Assignment, [hashtable]$Names = @{})
    $kind = ([string](Get-IbrPropertyText $Assignment 'target.@odata.type')) -replace '^#microsoft\.graph\.', '' -replace 'AssignmentTarget$', ''
    $groupId = [string](Get-IbrPropertyText $Assignment 'target.groupId')
    $label = if ($groupId) { '{0} {1}' -f $kind, $(if ($Names.ContainsKey($groupId)) { "'" + $Names[$groupId] + "'" } else { $groupId }) } else { $kind }
    $filterId = [string](Get-IbrPropertyText $Assignment 'target.deviceAndAppManagementAssignmentFilterId')
    $filterType = [string](Get-IbrPropertyText $Assignment 'target.deviceAndAppManagementAssignmentFilterType')
    if ($filterId -and $filterId -ne '00000000-0000-0000-0000-000000000000' -and $filterType -and $filterType -ne 'none') { $label += ' filter {0} {1}' -f $filterType, $(if ($Names.ContainsKey($filterId)) { "'" + $Names[$filterId] + "'" } else { $filterId }) }
    $intent = [string](Get-IbrPropertyText $Assignment 'intent')
    if ($intent) { $label += ' intent ' + $intent }
    return $label
}

function Get-IbrKeptAssignmentMessage {
    # Merge, or a type that writes its assignments one by one: the values of the target stay, and it is said.
    param([Parameter(Mandatory = $true)][psobject]$Change, [hashtable]$Names = @{}, [string]$Mode = 'Merge')
    $why = if ($Mode -eq 'Merge') { 'Merge mode; use Replace to apply the backup' } else { 'this type cannot change an existing assignment' }
    return ('Assignment {0} kept with the values of the target, different from the backup ({1}): {2}.' -f (Get-IbrAssignmentLabel -Assignment $Change.actual -Names $Names), $why, ($Change.differences -join ', '))
}

function Get-IbrChildWritePreview {
    <#
    .SYNOPSIS
        The Graph writes of the child collections written after the object (restore spec
        childrenAfterCreate, such as the localized messages of a notification template), as the
        engine sends them: on Create one POST per child under the new object; on Update one PATCH
        per child that the target already holds (same match key) with a different value, nothing
        for an identical child, one POST per other child.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Type, $Object, [Parameter(Mandatory = $true)][string]$Root, [string]$TargetId = '', [ValidateSet('Create', 'Update')][string]$Operation = 'Create', $CurrentObject = $null)
    $writes = [Collections.Generic.List[string]]::new()
    $spec = Get-IbrRestoreSpec -Type $Type
    if ($null -eq $spec -or $null -eq $Object) { return $writes.ToArray() }
    foreach ($childSpec in @(Get-IbrObjectPropertyOrDefault $spec 'childrenAfterCreate' @())) {
        $name = [string]$childSpec.name
        $values = @(if ($Object.PSObject.Properties[$name]) { @($Object.$name) | Where-Object { $null -ne $_ } })
        if ($values.Count -eq 0) { continue }
        $parent = if ($Operation -eq 'Create') { '{0}/<new id>' -f $Root } else { '{0}/{1}' -f $Root, $TargetId }
        $matchKey = [string](Get-IbrObjectPropertyOrDefault $childSpec 'matchKey' '')
        $existing = @(if ($Operation -eq 'Update' -and $null -ne $CurrentObject -and $CurrentObject.PSObject.Properties[$name]) { @($CurrentObject.$name) | Where-Object { $null -ne $_ } })
        foreach ($value in @(Get-IbrChildWriteOrder -Child $values -ChildSpec $childSpec)) {
            $current = $null
            if ($matchKey) { $current = @($existing | Where-Object { (Get-IbrPropertyText $_ $matchKey) -eq (Get-IbrPropertyText $value $matchKey) }) | Select-Object -First 1 }
            if ($null -ne $current) { if (Test-IbrChildWriteNeeded -Child $value -ChildSpec $childSpec -Current $current) { $writes.Add(('PATCH {0}/{1}/{2}' -f $parent, [string]$childSpec.path, [string]$current.id)) } }
            else { $writes.Add(('POST {0}/{1}' -f $parent, [string]$childSpec.path)) }
        }
    }
    return $writes.ToArray()
}
function Get-IbrRefusedCharacter {
    <#
    .SYNOPSIS
        One message per property of an object that holds a character Intune refuses for its type
        (catalog restore.refusedCharacters). NameSuffix is the suffix a copy adds to displayName.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [AllowNull()]$Object, [AllowEmptyString()][string]$NameSuffix = '')
    foreach ($rule in @(Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $Type) 'refusedCharacters' @())) {
        if ($null -eq $rule -or $null -eq $Object) { continue }
        $value = [string](Get-IbrObjectPropertyOrDefault $Object ([string]$rule.path) '')
        if ([string]$rule.path -eq 'displayName') { $value += $NameSuffix }
        $found = @(([string]$rule.characters).ToCharArray() | Where-Object { $value.Contains($_) })
        if ($found.Count -gt 0) { "The property {0} of this object holds the character {1}, which Intune refuses for this type ({2}). Nothing is sent. Remove it from the source object and back it up again, or create the object by hand." -f [string]$rule.path, (@($found | ForEach-Object { "'$_'" }) -join ', '), [string]$rule.reason }
    }
}

function Get-IbrDeferredRequest {
    <#
    .SYNOPSIS
        Request an object still needs once every object exists (app relationships): Suffix and Body
        from its adapter, or $null when the backup holds none or the target already has them. Reads
        only (GET); the preview and the run use the same answer. -Plan: the objects it creates count
        as present. -New: the object is created by the run, nothing is read.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$SourceItem,
        [Parameter(Mandatory = $true)][psobject]$Map,
        [Parameter(Mandatory = $true)][string]$TargetId,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][Collections.Generic.List[string]]$Limitations,
        [psobject]$Plan,
        # Objects this run creates or updates: a link that one of them writes needs no manual check.
        [AllowEmptyCollection()][object[]]$Written = @(),
        [switch]$New
    )
    $type = $SourceItem.Type
    if (-not (Test-IbrAdapterHook -Type $type -Hook 'Deferred')) { return $null }
    $references = @($SourceItem.Envelope.ibr.references | Where-Object { (Test-IbrDeferredReferencePath -Path ([string]$_.path) -Type $type) -and -not ([string]$_.path).StartsWith('navigation:') })
    if ($references.Count -eq 0) { return $null }
    $toCreate = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if ($null -ne $Plan) { foreach ($item in @($Plan.items | Where-Object { [string]$_.action -eq 'Create' })) { [void]$toCreate.Add([string]$item.sourceId) } }
    $mapId = { param($Kind, $Id) Resolve-IbrMappedId -Map $Map -Kind $Kind -Id $Id }.GetNewClosure()
    $isPending = {
        param($Kind, $Id)
        $entry = Get-IbrMapEntry -Map $Map -Kind $Kind -Id $Id
        $null -ne $entry -and [string]$entry.status -eq 'PendingCreate' -and $toCreate.Contains([string]$Id)
    }.GetNewClosure()
    $sourceId = [string]$SourceItem.SourceId
    $isWritten = {
        param($Id)
        foreach ($other in $Written) {
            if ($null -eq $other -or [string]$other.SourceId -ne $Id -or $null -eq $other.Envelope) { continue }
            foreach ($link in @(Get-IbrPathValue -InputObject $other.Envelope.object -Path 'relationships[]' | ForEach-Object Value)) { if ((Get-IbrPropertyText $link 'targetId') -eq $sourceId -and (Get-IbrPropertyText $link 'targetType') -ne 'parent') { return $true } }
        }
        return $false
    }.GetNewClosure()
    $context = @{ MapId = $mapId; IsPending = $isPending; IsWritten = $isWritten; Limitations = $Limitations; EndpointPath = [string]$SourceItem.Envelope.ibr.endpoint; TargetId = $TargetId; Operation = $(if ($New) { 'Create' } else { 'Update' }) }
    return (Invoke-IbrAdapterHook -Type $type -Hook 'Deferred' -Arguments @($SourceItem.Envelope, $type, $context))
}

function Get-IbrPlanChangePreview {
    <#
    .SYNOPSIS
        Dry run of the writes of a plan, GET only: reads each target object to update or to
        assign and returns, per item, the properties that differ (paths and kinds, never values),
        the assignments to add or remove and the Graph writes the run would send. An item with
        no difference sends nothing (status NoChange).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Plan,
        [Parameter(Mandatory = $true)][psobject]$Source,
        [Parameter(Mandatory = $true)][psobject]$Map
    )
    $results = [Collections.Generic.List[object]]::new()
    $mapId = { param($Kind, $Id) Resolve-IbrMappedId -Map $Map -Kind $Kind -Id $Id }.GetNewClosure()
    $writtenKeys = [Collections.Generic.HashSet[string]]::new([string[]]@($Plan.items | Where-Object { $_.action -in @('Create', 'Update') } | ForEach-Object { [string]$_.key }))
    $written = @($Source.Items | Where-Object { $writtenKeys.Contains([string]$_.Key) })
    foreach ($item in @($Plan.items | Where-Object { $_.action -in $script:IbrWriteActions })) {
        $sourceItem = @($Source.Items | Where-Object { $_.Key -eq $item.key }) | Select-Object -First 1
        $preview = [pscustomobject][ordered]@{
            key = [string]$item.key; typeKey = [string]$item.typeKey; displayName = [string]$item.displayName; action = [string]$item.action; targetId = [string]$item.targetId
            status = ''; objectChanges = [Collections.Generic.List[string]]::new(); assignmentsAdded = [Collections.Generic.List[string]]::new()
            assignmentsChanged = [Collections.Generic.List[string]]::new(); assignmentsRemoved = [Collections.Generic.List[string]]::new(); assignmentsKept = [Collections.Generic.List[string]]::new(); writes = [Collections.Generic.List[string]]::new(); limitations = [Collections.Generic.List[string]]::new(); message = ''
        }
        $results.Add($preview)
        try {
            if ($null -eq $sourceItem -or $null -eq $sourceItem.Type) { throw 'Object not found in the backup.' }
            $type = $sourceItem.Type
            $endpoint = [string]$sourceItem.Envelope.ibr.endpoint
            $root = '/{0}{1}' -f [string]$type.api, $endpoint
            $names = @{}
            foreach ($reference in @($sourceItem.Envelope.ibr.references | Where-Object { $_.kind -in @('Group', 'AssignmentFilter') })) {
                $mapEntry = Get-IbrMapEntry -Map $Map -Kind ([string]$reference.kind) -Id ([string]$reference.id)
                if ($null -ne $mapEntry -and $mapEntry.targetId) { $names[[string]$mapEntry.targetId] = $(if ($mapEntry.targetName) { [string]$mapEntry.targetName } else { [string]$mapEntry.sourceName }) }
            }
            $wanted = @()
            if ($item.assign) { $wanted = @(Get-IbrMappedAssignment -Assignment @($sourceItem.Assignments) -Map $Map -Dropped @($item.droppedAssignments) -Limitations ([Collections.Generic.List[string]]::new()) -App $sourceItem.Envelope.object) }
            if ($item.action -eq 'Create') {
                $createPath = [string](Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $type) 'createPath' '')
                $preview.writes.Add('POST ' + $(if ($createPath) { '/{0}{1}' -f [string]$type.api, $createPath } elseif ([string]$type.adapter -eq 'EndpointSecurityIntents') { '/{0}/deviceManagement/templates/{1}/createInstance' -f [string]$type.api, [Uri]::EscapeDataString([string](Get-IbrPropertyText $sourceItem.Envelope.object 'templateId')) } else { $root }))
                foreach ($childWrite in @(Get-IbrChildWritePreview -Type $type -Object $sourceItem.Envelope.object -Root $root -Operation Create)) { $preview.writes.Add($childWrite) }
                foreach ($childSpec in @(Get-IbrLinkedChildSpec -Type $type)) {
                    foreach ($child in @(Get-IbrLinkedChild -Object $sourceItem.Envelope.object -ChildSpec $childSpec)) { $preview.writes.Add(('POST /{0}{1}' -f [string]$type.api, [string]$childSpec.path)) }
                }
                # Writes the adapter sends after the creation (target apps, categories, priority, definition values).
                $createContext = @{ MapId = $mapId; Limitations = [Collections.Generic.List[string]]::new(); Object = $sourceItem.Envelope.object; CurrentObject = $null; EndpointPath = $endpoint; TargetId = '<new id>'; Operation = 'Create'; Secrets = $sourceItem.Secrets }
                foreach ($extraWrite in @(Invoke-IbrAdapterHook -Type $type -Hook 'PreviewWrites' -Arguments @($sourceItem.Envelope.object, $root, '<new id>', $type, $createContext) | Where-Object { $_ })) { $preview.writes.Add([string]$extraWrite) }
                if ($item.PSObject.Properties['package']) {
                    foreach ($contentWrite in @(Get-IbrPackageWritePreview -AppPath "$root/<new id>" -ODataType (Get-IbrPropertyText $sourceItem.Envelope.object '@odata.type'))) { $preview.writes.Add($contentWrite) }
                    $preview.message = 'Package {0} sent to Intune: {1:N0} bytes.' -f $item.package.setupFile, [int64]$item.package.sizeEncrypted
                }
                foreach ($assignment in $wanted) { $preview.assignmentsAdded.Add((Get-IbrAssignmentLabel -Assignment $assignment -Names $names)) }
                $perAssignment = Get-IbrPerAssignmentPath -Type $type
                if ($perAssignment) { foreach ($assignment in $wanted) { $preview.writes.Add(('POST {0}/<new id>/{1}' -f $root, $perAssignment)) } }
                elseif ($wanted.Count -gt 0) { $preview.writes.Add('POST ' + $root + '/<new id>/' + (Get-IbrAssignSuffix -Type $type)) }
                $deferred = Get-IbrDeferredRequest -SourceItem $sourceItem -Map $Map -Plan $Plan -TargetId '<new id>' -Limitations $preview.limitations -Written $written -New
                if ($null -ne $deferred) { $preview.writes.Add(('POST {0}/<new id>/{1}' -f $root, $deferred.Suffix)) }
                $preview.status = 'WillWrite'
                continue
            }
            $state = Get-IbrTargetObjectState -Type $type -EndpointPath $endpoint -TargetId ([string]$item.targetId)
            if ($null -eq $state) { $preview.status = 'TargetMissing'; $preview.message = 'The target object was not found.'; continue }
            if ($item.action -eq 'Update') {
                $object = Get-IbrMappedObject -Envelope $sourceItem.Envelope -Type $type -Map $Map
                # Same preparation as the run (secret settings kept from the target...), on a copy.
                $context = @{ MapId = $mapId; Limitations = [Collections.Generic.List[string]]::new(); Object = $object; CurrentObject = $state.Body; EndpointPath = $endpoint; TargetId = [string]$item.targetId; Operation = 'Update'; Secrets = $sourceItem.Secrets }
                [void](Invoke-IbrAdapterHook -Type $type -Hook 'BeforeWrite' -Arguments @($object, $sourceItem.Envelope, $type, $context))
                foreach ($message in @(Resolve-IbrCreateOnlyDifference -Type $type -Object $object -CurrentObject $state.Body)) { $preview.limitations.Add($message) }
                # Root @odata.type omitted by Graph on an item read from the collection of that very type: not a change (same rule as the post-restore validation).
                $omittedType = $object.PSObject.Properties['@odata.type'] -and -not ($null -ne $state.Body -and $state.Body.PSObject.Properties['@odata.type']) -and (Test-IbrCollectionODataType -Endpoint $endpoint -ODataType ([string]$object.'@odata.type'))
                foreach ($difference in @(Get-IbrRestoreDifference -Type $type -ExpectedObject $object -ActualObject $state.Body | Where-Object { -not ($omittedType -and [string]$_.path -eq '@odata.type' -and [string]$_.kind -eq 'Missing') })) { $preview.objectChanges.Add(('{0} ({1})' -f $difference.path, $difference.kind)) }
                if ($preview.objectChanges.Count -gt 0) {
                    $method = switch ([string](Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $type) 'update' 'PATCH')) { 'PUT' { 'PUT' } default { 'PATCH' } }
                    $preview.writes.Add(('{0} {1}/{2}' -f $method, $root, $item.targetId))
                    foreach ($childWrite in @(Get-IbrChildWritePreview -Type $type -Object $object -Root $root -TargetId ([string]$item.targetId) -Operation Update -CurrentObject $state.Body)) { $preview.writes.Add($childWrite) }
                    # Writes an adapter sends besides the PATCH/PUT (they also open the write policy of the run).
                    foreach ($extraWrite in @(Invoke-IbrAdapterHook -Type $type -Hook 'PreviewWrites' -Arguments @($object, $root, [string]$item.targetId, $type, $context) | Where-Object { $_ })) { $preview.writes.Add([string]$extraWrite) }
                }
            }
            if ($item.assign) {
                $current = @($state.Assignments | Where-Object { $null -ne $_ })
                $final = @(Join-IbrAssignmentSet -Current $current -Wanted $wanted -Mode ([string]$Plan.assignmentMode))
                $currentKeys = @($current | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ })
                $finalKeys = @($final | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ })
                $perAssignment = Get-IbrPerAssignmentPath -Type $type
                $changes = @(Get-IbrAssignmentChange -Expected $wanted -Actual $current)
                $applied = @(if ([string]$Plan.assignmentMode -eq 'Replace' -and -not $perAssignment) { $changes })
                $appliedKeys = @($applied | ForEach-Object { $_.key })
                foreach ($change in $applied) { $preview.assignmentsChanged.Add(('{0}: {1}' -f (Get-IbrAssignmentLabel -Assignment $change.expected -Names $names), ($change.differences -join ', '))) }
                foreach ($change in $changes) { if ($change.key -notin $appliedKeys) { $preview.limitations.Add((Get-IbrKeptAssignmentMessage -Change $change -Names $names -Mode ([string]$Plan.assignmentMode))) } }
                foreach ($assignment in $final) { $key = Get-IbrAssignmentKey -Assignment $assignment; if ($key -in $appliedKeys) { continue }; $label = Get-IbrAssignmentLabel -Assignment $assignment -Names $names; if ((Get-IbrAssignmentKey -Assignment $assignment) -in $currentKeys) { $preview.assignmentsKept.Add($label) } else { $preview.assignmentsAdded.Add($label) } }
                foreach ($assignment in $current) { if ((Get-IbrAssignmentKey -Assignment $assignment) -notin $finalKeys) { $preview.assignmentsRemoved.Add((Get-IbrAssignmentLabel -Assignment $assignment -Names $names)) } }
                if ($perAssignment) {
                    # One POST per added assignment, one DELETE per removed one (Set-IbrTargetAssignment).
                    foreach ($assignment in $final) { if ((Get-IbrAssignmentKey -Assignment $assignment) -notin $currentKeys) { $preview.writes.Add(('POST {0}/{1}/{2}' -f $root, $item.targetId, $perAssignment)) } }
                    foreach ($assignment in $current) { if ((Get-IbrAssignmentKey -Assignment $assignment) -notin $finalKeys) { $preview.writes.Add(('DELETE {0}/{1}/{2}/{3}' -f $root, $item.targetId, $perAssignment, (Get-IbrPropertyText $assignment 'id'))) } }
                }
                elseif (($preview.assignmentsAdded.Count + $preview.assignmentsRemoved.Count + $preview.assignmentsChanged.Count) -gt 0) { $preview.writes.Add(('POST {0}/{1}/{2}' -f $root, $item.targetId, (Get-IbrAssignSuffix -Type $type))) }
            }
            if ($item.action -eq 'Update') {
                $deferred = Get-IbrDeferredRequest -SourceItem $sourceItem -Map $Map -Plan $Plan -TargetId ([string]$item.targetId) -Limitations $preview.limitations -Written $written
                if ($null -ne $deferred) { $preview.writes.Add(('POST {0}/{1}/{2}' -f $root, $item.targetId, $deferred.Suffix)) }
            }
            $preview.status = if ($preview.writes.Count -gt 0) { 'WillWrite' } else { 'NoChange' }
        }
        catch { $preview.status = 'Error'; $preview.message = $_.Exception.Message }
    }
    return $results.ToArray()
}

function Get-IbrPlanAssignmentNote {
    <#
    .SYNOPSIS
        For the plan shown in the window, GET only: per item key, the assignments of existing
        targets whose content (schedule, app settings) differs from the backup, as the change
        preview finds them. Only items whose backup assignments carry such a content are read.
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param([Parameter(Mandatory = $true)][psobject]$Plan, [Parameter(Mandatory = $true)][psobject]$Source, [Parameter(Mandatory = $true)][psobject]$Map)
    $keys = @($Source.Items | Where-Object { @($_.Assignments | Where-Object { $null -ne $_ -and ($_.PSObject.Properties['settings'] -or $_.PSObject.Properties['runSchedule'] -or $_.PSObject.Properties['runRemediationScript']) }).Count -gt 0 } | ForEach-Object { [string]$_.Key })
    $items = @($Plan.items | Where-Object { $_.assign -and [string]$_.targetId -and [string]$_.action -ne 'Create' -and [string]$_.key -in $keys })
    $notes = @{}
    if ($items.Count -eq 0) { return $notes }
    $partial = $Plan.PSObject.Copy()
    $partial.items = $items
    foreach ($preview in @(Get-IbrPlanChangePreview -Plan $partial -Source $Source -Map $Map)) {
        $texts = @($preview.assignmentsChanged | ForEach-Object { 'Assignment changed to the backup values: ' + $_ }) + @($preview.limitations | Where-Object { $_ -like 'Assignment * kept with the values of the target*' })
        if ($preview.status -in @('Error', 'TargetMissing')) { $texts += ('Assignments not compared: ' + [string]$preview.message) }
        if ($texts.Count -gt 0) { $notes[[string]$preview.key] = [string[]]$texts }
    }
    return $notes
}

function Get-IbrRollbackCoveringSeq {
    <#
    .SYNOPSIS
        For an UPDATE, ASSIGN or RELATIONSHIP of an object created by the same run: the journal sequence of that
        CREATE when this rollback deletes the object (the CREATE is selected, or every operation
        is, or it was already rolled back). Returns 0 otherwise: the operation is not covered.
    #>
    [CmdletBinding()]
    [OutputType([int])]
    param([Parameter(Mandatory = $true)][psobject]$Entry, [Parameter(Mandatory = $true)][hashtable]$CreateSeqOf, [int[]]$SelectedSeq = @(), [Collections.Generic.HashSet[int]]$RolledBack)
    if ([string]$Entry.operation -notin @('UPDATE', 'ASSIGN', 'RELATIONSHIP') -or -not $CreateSeqOf.ContainsKey([string]$Entry.targetId)) { return 0 }
    $createSeq = [int]$CreateSeqOf[[string]$Entry.targetId]
    if ($createSeq -ge [int]$Entry.seq) { return 0 }
    if (@($SelectedSeq).Count -eq 0 -or $createSeq -in @($SelectedSeq) -or ($null -ne $RolledBack -and $RolledBack.Contains($createSeq))) { return $createSeq }
    return 0
}
function Get-IbrRollbackJournal {
    <#
    .SYNOPSIS
        Journal of a run as the rollback reads it: a creation reconciled as Created (RECONCILE_CREATE
        with the target id, appended after a check made outside the tool) is undone as a creation
        that succeeded. The journal file is never changed. A reconciliation whose creation already
        has a CREATE Succeeded entry (a resume converts it) is not counted twice.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder)
    $journal = @(Read-IbrRestoreJournal -RunFolder $RunFolder)
    $createdRef = [Collections.Generic.HashSet[string]]::new()
    foreach ($entry in $journal) { if ([string]$entry.operation -eq 'CREATE' -and [string]$entry.status -eq 'Succeeded' -and $entry.PSObject.Properties['refSeq']) { [void]$createdRef.Add([string]$entry.refSeq) } }
    foreach ($entry in $journal) {
        if ([string]$entry.operation -eq 'RECONCILE_CREATE' -and [string]$entry.status -eq 'Created' -and [string](Get-IbrObjectPropertyOrDefault $entry 'targetId' '') -and -not $createdRef.Contains([string]$entry.refSeq)) {
            $copy = $entry | ConvertTo-Json -Depth 20 | ConvertFrom-Json
            $copy.operation = 'CREATE'
            $copy.status = 'Succeeded'
            $copy | Add-Member -NotePropertyName 'reconciled' -NotePropertyValue $true -Force
            $copy
        }
        else { $entry }
    }
}

function Test-IbrUnassignBeforeDelete {
    # Types whose assigned objects the service refuses to delete (catalog restore.unassignBeforeDelete).
    param([Parameter(Mandatory = $true)][psobject]$Type)
    $spec = Get-IbrRestoreSpec -Type $Type
    return ($null -ne $spec -and $null -ne (Get-IbrObjectPropertyOrDefault $spec 'unassignBeforeDelete' $null))
}

function Get-IbrRestoredAssignment {
    <#
    .SYNOPSIS
        Assignments of an object created by a run that the rollback of its creation must remove first:
        only those the journal says the run made (assignmentKeys). Throws when the object holds any
        other assignment, or when the journal does not say it: the rollback then writes nothing.
    #>
    param([Parameter(Mandatory = $true)][string]$TargetId, [AllowEmptyCollection()][object[]]$Journal = @(), [AllowEmptyCollection()][object[]]$Current = @())
    $made = @($Journal | Where-Object { [string]$_.operation -eq 'ASSIGN' -and [string](Get-IbrObjectPropertyOrDefault $_ 'targetId' '') -eq $TargetId } | ForEach-Object { @(Get-IbrObjectPropertyOrDefault $_ 'assignmentKeys' @()) } | Where-Object { $_ })
    $assignments = @($Current | Where-Object { $null -ne $_ })
    $other = @($assignments | Where-Object { (Get-IbrAssignmentKey -Assignment $_) -notin $made })
    if ($other.Count -gt 0) { throw ('The object holds {0} assignment(s) not made by this restore, or that its journal does not record ({1}). The object is kept. Check them, remove them by hand, then run the rollback again.' -f $other.Count, (@($other | ForEach-Object { Get-IbrAssignmentLabel -Assignment $_ }) -join ', ')) }
    foreach ($assignment in $assignments) { if (-not (Get-IbrPropertyText $assignment 'id')) { throw 'An assignment of the object has no id: it cannot be removed. The object is kept.' } }
    return $assignments
}

function Remove-IbrRestoredAssignment {
    <#
    .SYNOPSIS
        Removes the assignments a run made on an object it created, then reads the object again until
        none is left. Any refusal, any other assignment or an assignment still returned after the last
        read throws: the caller must not delete the object. No write is sent twice.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Called by Invoke-IbrRestoreRollback after its own confirmation.')]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][string]$EndpointPath, [Parameter(Mandatory = $true)][string]$TargetId, [AllowEmptyCollection()][object[]]$Journal = @(), [Parameter(Mandatory = $true)][psobject]$Writer, [Parameter(Mandatory = $true)][hashtable]$Common, [AllowEmptyCollection()][int[]]$ReadWait = @())
    $state = Get-IbrTargetObjectState -Type $Type -EndpointPath $EndpointPath -TargetId $TargetId
    if ($null -eq $state) { return }
    $assignments = @(Get-IbrRestoredAssignment -TargetId $TargetId -Journal $Journal -Current @($state.Assignments))
    if ($assignments.Count -eq 0) { return }
    $data = $Common + @{ operation = 'UNASSIGN' }
    $data.assignmentKeys = [string[]]@($assignments | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ })
    [void](Add-IbrJournalEntry -Writer $Writer -Data ($data + @{ status = 'Started' }))
    try {
        foreach ($assignment in $assignments) {
            try { Remove-IbrTargetAssignment -Type $Type -EndpointPath $EndpointPath -TargetId $TargetId -AssignmentId (Get-IbrPropertyText $assignment 'id') -Confirm:$false }
            catch { if ((Get-IbrGraphErrorStatus -ErrorRecord $_) -ne 404) { throw } }
        }
        for ($attempt = 0; $attempt -le @($ReadWait).Count; $attempt++) {
            $state = Get-IbrTargetObjectState -Type $Type -EndpointPath $EndpointPath -TargetId $TargetId
            $left = @(if ($null -ne $state) { Get-IbrRestoredAssignment -TargetId $TargetId -Journal $Journal -Current @($state.Assignments) })
            if ($left.Count -eq 0) { break }
            if ($attempt -lt @($ReadWait).Count) { Start-Sleep -Seconds $ReadWait[$attempt] }
        }
        if ($left.Count -gt 0) { throw ('{0} assignment(s) still returned after their removal: the object is not deleted. Run the rollback again later.' -f $left.Count) }
    }
    catch {
        [void](Add-IbrJournalEntry -Writer $Writer -Data ($data + @{ status = 'Failed'; message = $_.Exception.Message }))
        throw
    }
    [void](Add-IbrJournalEntry -Writer $Writer -Data ($data + @{ status = 'Succeeded' }))
}

function Get-IbrCreatedAppLink {
    # Dependencies and supersedence that start from an app created by the run and for which the run wrote
    # relationships: Intune refuses to delete the app while they exist (HTTP 400). A link that starts from
    # another app is never returned: Intune then keeps the app, as it must. Throws when the app holds a
    # relationship the journal does not say the run wrote (relationshipKeys): the rollback then writes nothing.
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][string]$EndpointPath, [Parameter(Mandatory = $true)][string]$TargetId, [AllowEmptyCollection()][object[]]$Journal = @())
    $entries = @($Journal | Where-Object { [string]$_.operation -eq 'RELATIONSHIP' -and [string](Get-IbrObjectPropertyOrDefault $_ 'targetId' '') -eq $TargetId })
    if ($entries.Count -eq 0) { return }
    $made = @($entries | ForEach-Object { @(Get-IbrObjectPropertyOrDefault $_ 'relationshipKeys' @()) } | Where-Object { $_ })
    $links = @(Get-IbrGraphCollection -Uri (Get-IbrItemUri -EndpointPath $EndpointPath -Id $TargetId -Suffix 'relationships') -Api ([string]$Type.api) -Step ('Relationships {0} {1}' -f $Type.key, $TargetId) |
        Where-Object { $null -ne $_ -and (Get-IbrPropertyText $_ 'targetType') -ne 'parent' })
    $other = @($links | Where-Object { ('{0}|{1}' -f (Get-IbrPropertyText $_ '@odata.type'), (Get-IbrPropertyText $_ 'targetId')) -notin $made })
    if ($other.Count -gt 0) { throw ('The app holds {0} relationship(s) not made by this restore, or that its journal does not record ({1}). The app is kept. Check them, remove them by hand, then run the rollback again.' -f $other.Count, (@($other | ForEach-Object { Get-IbrPropertyText $_ 'targetDisplayName' }) -join ', ')) }
    return $links
}

function Remove-IbrCreatedAppLink {
    <#
    .SYNOPSIS
        Removes the relationships of an app created by the run, then reads them again until none is left.
        A refusal or a relationship still returned throws: the caller must not delete the app. One write.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Called by Invoke-IbrRestoreRollback after its own confirmation.')]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][string]$EndpointPath, [Parameter(Mandatory = $true)][string]$TargetId, [AllowEmptyCollection()][object[]]$Journal = @(), [Parameter(Mandatory = $true)][psobject]$Writer, [Parameter(Mandatory = $true)][hashtable]$Common, [int]$Attempts = 5, [int]$DelaySeconds = 3)
    $read = @{ Type = $Type; EndpointPath = $EndpointPath; TargetId = $TargetId; Journal = $Journal }
    $links = @(Get-IbrCreatedAppLink @read)
    if ($links.Count -eq 0) { return }
    $data = $Common + @{ operation = 'UNLINK'; linkedIds = [string[]]@($links | ForEach-Object { Get-IbrPropertyText $_ 'targetId' }) }
    [void](Add-IbrJournalEntry -Writer $Writer -Data ($data + @{ status = 'Started' }))
    try {
        [void](Invoke-IbrGraphRequest -Method POST -Uri (Get-IbrItemUri -EndpointPath $EndpointPath -Id $TargetId -Suffix 'updateRelationships') -Api ([string]$Type.api) -Body ([pscustomobject]@{ relationships = @() }) -Step ('Remove relationships {0} {1}' -f $Type.key, $TargetId))
        for ($attempt = 1; $attempt -le $Attempts; $attempt++) {
            $links = @(Get-IbrCreatedAppLink @read)
            if ($links.Count -eq 0) { break }
            if ($attempt -lt $Attempts) { Start-Sleep -Seconds $DelaySeconds }
        }
        if ($links.Count -gt 0) { throw ('{0} relationship(s) still returned after their removal: the app is not deleted. Run the rollback again later.' -f $links.Count) }
    }
    catch {
        [void](Add-IbrJournalEntry -Writer $Writer -Data ($data + @{ status = 'Failed'; message = $_.Exception.Message }))
        throw
    }
    [void](Add-IbrJournalEntry -Writer $Writer -Data ($data + @{ status = 'Succeeded' }))
}

function Remove-IbrCreatedLinkedChild {
    <#
    .SYNOPSIS
        Removes the linked children a run created with an object (assignments of a role), then reads
        the object again until none is left. Any other child, any refusal or a child still returned
        after the last read throws: the caller must not delete the object. No write is sent twice.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Called by Invoke-IbrRestoreRollback after its own confirmation.')]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][string]$EndpointPath, [Parameter(Mandatory = $true)][string]$TargetId, [AllowEmptyCollection()][string[]]$KnownId = @(), [AllowNull()]$Body, [Parameter(Mandatory = $true)][psobject]$Writer, [Parameter(Mandatory = $true)][hashtable]$Common, [int]$Attempts = 5, [int]$DelaySeconds = 3)
    $paths = @(Get-IbrCreatedLinkedChild -Type $Type -Body $Body -KnownId $KnownId)
    if ($paths.Count -eq 0) { return }
    $data = $Common + @{ operation = 'UNASSIGN'; linkedIds = [string[]]@($KnownId) }
    [void](Add-IbrJournalEntry -Writer $Writer -Data ($data + @{ status = 'Started' }))
    try {
        foreach ($path in $paths) {
            try { [void](Invoke-IbrGraphRequest -Method DELETE -Uri $path -Api ([string]$Type.api) -Step ('Delete child of {0} {1}' -f $Type.key, $TargetId)) }
            catch { if ((Get-IbrGraphErrorStatus -ErrorRecord $_) -ne 404) { throw } }
        }
        for ($attempt = 1; $attempt -le $Attempts; $attempt++) {
            $state = Get-IbrTargetObjectState -Type $Type -EndpointPath $EndpointPath -TargetId $TargetId
            $left = @(if ($null -ne $state) { Get-IbrCreatedLinkedChild -Type $Type -Body $state.Body -KnownId $KnownId })
            if ($left.Count -eq 0) { break }
            if ($attempt -lt $Attempts) { Start-Sleep -Seconds $DelaySeconds }
        }
        if ($left.Count -gt 0) { throw ('{0} linked object(s) still returned after their removal: the object is not deleted. Run the rollback again later.' -f $left.Count) }
    }
    catch {
        [void](Add-IbrJournalEntry -Writer $Writer -Data ($data + @{ status = 'Failed'; message = $_.Exception.Message }))
        throw
    }
    [void](Add-IbrJournalEntry -Writer $Writer -Data ($data + @{ status = 'Succeeded' }))
}

function Read-IbrRollbackPlan {
    # Saved plan of a run, or $null: without it no operation of the run is rolled back (Assert-IbrRollbackOperation).
    param([Parameter(Mandatory = $true)][string]$RunFolder)
    $path = Join-Path $RunFolder $script:IbrPlanName
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return $null }
    try { return (Read-IbrJsonFile -Path $path) } catch { Write-IbrLog ('Plan not readable: ' + $_.Exception.Message) -Level WARN; return $null }
}

function Assert-IbrRollbackOperation {
    <#
    .SYNOPSIS
        Stops when an operation of the journal does not match the saved plan and the rest of the
        journal of its run: other run, other object, type or name, target that is not the one of
        the plan, creation without its Started entry, creation of an object that the plan knew
        before the run, two entries for the same thing. Returns the plan item. Nothing is read
        from the tenant. The run folder is not signed: this finds what does not fit together.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Entry,
        [AllowEmptyCollection()][object[]]$Journal = @(),
        [AllowNull()][psobject]$Plan,
        [Parameter(Mandatory = $true)][string]$RunId,
        [Parameter(Mandatory = $true)][psobject]$Type
    )
    $text = { param($Name) [string](Get-IbrObjectPropertyOrDefault $Entry $Name '') }
    $refuse = { param($Why) throw ('Rollback of the operation seq {0} refused: {1} Nothing is written for it.' -f (& $text 'seq'), $Why) }
    $targetId = & $text 'targetId'
    $itemKey = & $text 'itemKey'
    $operation = & $text 'operation'
    if ($targetId -cnotmatch '^[A-Za-z0-9_.~=:-]+$' -or $targetId -in @('.', '..')) { & $refuse ("the target id '{0}' of the journal is not an object id." -f $targetId) }
    if ((& $text 'runId') -cne $RunId) { & $refuse ("the journal entry belongs to the run '{0}', not to this run folder." -f (& $text 'runId')) }
    if (@($Journal | Where-Object { [string]$_.seq -eq [string]$Entry.seq }).Count -ne 1) { & $refuse 'the journal holds several entries with this number.' }
    if ($null -eq $Plan) { & $refuse 'the run folder has no readable plan.json to compare with.' }
    $planItems = @($Plan.items | Where-Object { [string]$_.key -ceq $itemKey })
    if (-not $itemKey -or $planItems.Count -ne 1) { & $refuse ("the plan holds {0} object(s) '{1}', not one." -f $planItems.Count, $itemKey) }
    $planItem = $planItems[0]
    if ([string]$planItem.typeKey -cne [string]$Type.key) { & $refuse 'the type is not the one of the plan.' }
    foreach ($name in @('sourceId', 'displayName')) { if ([string]$planItem.$name -cne (& $text $name)) { & $refuse ("{0} is not the one of the plan ('{1}' in the plan, '{2}' in the journal)." -f $name, $planItem.$name, (& $text $name)) } }
    $creations = @($Journal | Where-Object { [string]$_.operation -eq 'CREATE' -and [string]$_.status -eq 'Succeeded' })
    if ($operation -eq 'CREATE') {
        if ([string]$planItem.action -ne 'Create') { & $refuse ("the plan does not create this object (action {0}): it existed before the run." -f $planItem.action) }
        if (@($Plan.items | Where-Object { [string]$_.targetId -eq $targetId }).Count -gt 0) { & $refuse 'the plan already knew this target object: it existed before the run.' }
        if (@($creations | Where-Object { [string]$_.itemKey -ceq $itemKey -or [string]$_.targetId -eq $targetId }).Count -ne 1) { & $refuse 'the journal holds several creations of this object or of this target id.' }
        $started = @(Get-IbrRollbackCreateStart -Entry $Entry -Journal $Journal)
        if ($started.Count -ne 1) { & $refuse 'the journal does not hold the start of this creation.' }
    }
    elseif ([string]$planItem.action -eq 'Create') {
        if (@($creations | Where-Object { [string]$_.itemKey -ceq $itemKey -and [string]$_.targetId -ceq $targetId }).Count -ne 1) { & $refuse 'the target is not the object this run created.' }
    }
    elseif ([string]$planItem.targetId -cne $targetId) { & $refuse ("the target is not the one of the plan ('{0}')." -f $planItem.targetId) }
    elseif ([string]$planItem.action -notin @($(if ($operation -eq 'ASSIGN') { 'Update'; 'Assign' } else { 'Update' }))) { & $refuse ("the plan does not make this change (action {0})." -f $planItem.action) }
    return $planItem
}

function Get-IbrRollbackCreateStart {
    # CREATE Started entry that a creation of the journal answers (refSeq).
    param([Parameter(Mandatory = $true)][psobject]$Entry, [AllowEmptyCollection()][object[]]$Journal = @())
    $ref = [string](Get-IbrObjectPropertyOrDefault $Entry 'refSeq' '')
    if (-not $ref) { return }
    $Journal | Where-Object { [string]$_.seq -eq $ref -and [int]$_.seq -lt [int]$Entry.seq -and [string]$_.operation -eq 'CREATE' -and [string]$_.status -eq 'Started' -and [string]$_.itemKey -ceq [string]$Entry.itemKey }
}

function Assert-IbrCreatedObject {
    <#
    .SYNOPSIS
        Stops when the real object about to be deleted is not the one the run created: id, exact
        name (plan, with the suffix of a copy), type, and creation date when Graph gives one
        (within the creation recorded by the journal, 15 minutes of clock difference allowed).
        An object renamed since the restore is kept: it has to be checked by hand.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Entry, [AllowEmptyCollection()][object[]]$Journal = @(), [Parameter(Mandatory = $true)][psobject]$Plan, [Parameter(Mandatory = $true)][psobject]$PlanItem, [Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][psobject]$State)
    $body = $State.Body
    $name = Get-IbrObjectDisplayName $body
    $refuse = { param($Why) throw ("The object '{0}' ({1}) is kept: {2} Check it in the tenant and delete it by hand if needed." -f $name, $Entry.targetId, $Why) }
    if ((Get-IbrPropertyText $body 'id') -ne [string]$Entry.targetId) { & $refuse 'the tenant answered with another id.' }
    $expected = [string]$PlanItem.displayName + $(if ([string]$Plan.mode -eq 'Copy') { [string](Get-IbrObjectPropertyOrDefault $Plan 'copySuffix' '') } else { '' })
    if (-not (Test-IbrExactName $expected $name)) { & $refuse ("the restore created an object named '{0}'." -f $expected) }
    # Types that share a Graph collection. A property Graph leaves out of the answer proves nothing either way.
    $partition = Get-IbrObjectPropertyOrDefault $Type 'partition' $null
    if ($null -ne $partition -and (Get-IbrPropertyText $body ([string]$partition.path)) -and -not (Test-IbrPartitionMatch -Type $Type -Item $body)) { & $refuse ('it is not an object of type {0}.' -f $Type.key) }
    $created = ConvertTo-IbrRollbackTime (Get-IbrObjectPropertyOrDefault $body 'createdDateTime' $null)
    # Some types give no creation date, or the year 1: nothing to compare then.
    if ($null -eq $created -or $created.Year -lt 2000) { return }
    $from = ConvertTo-IbrRollbackTime (Get-IbrObjectPropertyOrDefault @(Get-IbrRollbackCreateStart -Entry $Entry -Journal $Journal)[0] 'timeUtc' $null)
    $to = ConvertTo-IbrRollbackTime (Get-IbrObjectPropertyOrDefault $Entry 'timeUtc' $null)
    if ($null -eq $from -or $null -eq $to) { & $refuse 'the journal does not say when the run created it.' }
    if ($created -lt $from.AddMinutes(-15) -or $created -gt $to.AddMinutes(15)) { & $refuse ('it was created on {0:yyyy-MM-dd HH:mm} UTC, not during this run ({1:yyyy-MM-dd HH:mm} UTC).' -f $created.UtcDateTime, $from.UtcDateTime) }
}

function ConvertTo-IbrRollbackTime {
    param([AllowNull()]$Value)
    if ($null -eq $Value -or [string]$Value -eq '') { return $null }
    if ($Value -is [datetime]) { return [datetimeoffset]$(if ($Value.Kind -eq [DateTimeKind]::Unspecified) { [datetime]::SpecifyKind($Value, [DateTimeKind]::Utc) } else { $Value }) }
    $parsed = [datetimeoffset]::MinValue
    if ([datetimeoffset]::TryParse([string]$Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsed)) { return $parsed }
    return $null
}

function Read-IbrRollbackSnapshot {
    <#
    .SYNOPSIS
        State of an object or of its assignments before a run, saved in the snapshot folder of the
        run. Only a file placed directly in that folder is read: no absolute path, no path that
        goes up, no link. The file must be the one of the operation: number, type, target id and
        Graph address. Anything else stops, before a request.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder, [Parameter(Mandatory = $true)][psobject]$Entry, [AllowNull()][psobject]$Seal = $null)
    $relative = [string](Get-IbrObjectPropertyOrDefault $Entry 'snapshotFile' '')
    $refuse = { param($Why) throw ("The state file '{0}' of the operation seq {1} is refused: {2} Nothing is written back from it." -f $relative, $Entry.seq, $Why) }
    if ($relative -cnotmatch ('^' + [regex]::Escape($script:IbrSnapshotFolder) + '/(?<name>[^/\\:*?"<>|\x00-\x1F]+\.json)$')) { & $refuse 'it is not a file of the snapshot folder of the run.' }
    $name = $Matches['name']
    $number = [int](Get-IbrObjectPropertyOrDefault $Entry 'refSeq' $Entry.seq)
    if (-not $name.StartsWith(('{0:D4}-{1}-' -f $number, $Entry.typeKey), [StringComparison]::Ordinal)) { & $refuse 'it is the state file of another operation.' }
    $folder = Join-Path $RunFolder $script:IbrSnapshotFolder
    $path = Join-Path $folder $name
    foreach ($place in @($folder, $path)) {
        $found = Get-Item -LiteralPath $place -Force -ErrorAction Ignore
        if ($null -eq $found) { & $refuse 'it is missing.' }
        # LinkType is empty for a normal file, cloud placeholders (OneDrive) included.
        if ($found.LinkType) { & $refuse ('it is reached through a link ({0}).' -f $found.LinkType) }
    }
    # Read once: with a seal, the content that is used is the content that is checked, however long the confirmations took.
    $bytes = [IO.File]::ReadAllBytes($path)
    if ($null -ne $Seal -and [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)) -cne [string]$Seal.Files[$relative]) { & $refuse 'it changed after the check of the seal.' }
    $snapshot = ConvertFrom-IbrJson -Json ([Text.Encoding]::UTF8.GetString($bytes).TrimStart([char]0xFEFF))
    foreach ($field in @('typeKey', 'targetId', 'endpoint')) {
        if ([string](Get-IbrObjectPropertyOrDefault $snapshot $field '') -cne [string](Get-IbrObjectPropertyOrDefault $Entry $field '')) { & $refuse ('its {0} is not the one of the operation.' -f $field) }
    }
    $object = Get-IbrObjectPropertyOrDefault $snapshot 'object' $null
    # The assignments of an object just created are saved without the object: it had none.
    if ($null -eq $object -and [string]$Entry.operation -ne 'ASSIGN') { & $refuse 'it holds no object.' }
    $id = if ($null -ne $object) { Get-IbrPropertyText $object 'id' } else { '' }
    if ($id -and $id -ne [string]$Entry.targetId) { & $refuse 'it holds another object.' }
    return $snapshot
}

function Get-IbrRollbackFingerprint {
    <#
    .SYNOPSIS
        SHA-256 of a rollback preview: operations, real objects as read, state files and writes.
        Two previews with the same value plan the same rollback on the same tenant state.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowEmptyCollection()][object[]]$Preview = @())
    return (Get-IbrRollbackHash ([pscustomobject]@{ items = @($Preview) }))
}

function Get-IbrRollbackHash {
    param($Value)
    return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes((ConvertTo-IbrJson -InputObject $Value -Compress))))
}

function Get-IbrRollbackPreview {
    <#
    .SYNOPSIS
        Dry run of a rollback, GET only: for each operation a rollback would undo (same order and
        rules as Invoke-IbrRestoreRollback), reads the target and returns what would change
        (paths and kinds, assignments) and the Graph writes the rollback would send.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder, [Parameter(Mandatory = $true)][psobject]$Catalog, [int[]]$Seq = @())
    $selectedSeq = @($Seq)
    $folder = (Resolve-Path -LiteralPath $RunFolder -ErrorAction Stop).ProviderPath
    [void](Assert-IbrRunSeal -RunFolder $folder)
    if ($selectedSeq.Count -gt 0) {
        $check = Test-IbrRollbackSelection -Model @(Get-IbrRollbackSelectionModel -RunFolder $folder) -Seq $selectedSeq
        if (-not $check.Valid) { throw ('Rollback selection refused: ' + ($check.Problems -join ' ')) }
    }
    $journal = @(Get-IbrRollbackJournal -RunFolder $folder)
    $plan = Read-IbrRollbackPlan -RunFolder $folder
    $rolledBack = [Collections.Generic.HashSet[int]]::new()
    foreach ($entry in $journal) { if ([string]$entry.operation -like 'ROLLBACK_*' -and [string]$entry.status -eq 'Succeeded' -and $entry.PSObject.Properties['refSeq']) { [void]$rolledBack.Add([int]$entry.refSeq) } }
    $createSeqOf = @{}
    foreach ($entry in $journal) { if ([string]$entry.operation -eq 'CREATE' -and [string]$entry.status -eq 'Succeeded' -and [string]$entry.targetId) { $createSeqOf[[string]$entry.targetId] = [int]$entry.seq } }
    $deleted = [Collections.Generic.HashSet[string]]::new()
    $results = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($journal | Where-Object { [string]$_.status -eq 'Succeeded' -and [string]$_.operation -in @('CREATE', 'UPDATE', 'ASSIGN', 'RELATIONSHIP') } | Sort-Object { [int]$_.seq } -Descending)) {
        $entrySeq = [int]$entry.seq
        $operation = [string]$entry.operation
        $preview = [pscustomobject][ordered]@{
            seq = $entrySeq; operation = $operation; typeKey = [string]$entry.typeKey; displayName = [string]$entry.displayName
            # Real name read in the tenant (displayName is the one of the journal), and what the reads gave (for Get-IbrRollbackFingerprint).
            targetName = ''; evidence = ''; targetId = [string]$entry.targetId
            status = ''; changes = [Collections.Generic.List[string]]::new(); writes = [Collections.Generic.List[string]]::new(); message = ''
        }
        $results.Add($preview)
        if ($rolledBack.Contains($entrySeq)) { $preview.status = 'AlreadyRolledBack'; continue }
        # Covered by the deletion of the object created by the run (selected or not): never NotSelected, never a write.
        $coveringSeq = Get-IbrRollbackCoveringSeq -Entry $entry -CreateSeqOf $createSeqOf -SelectedSeq $selectedSeq -RolledBack $rolledBack
        if ($coveringSeq -gt 0) { $preview.status = 'NotNeeded'; $preview.message = ('Deleting the object created by the run (seq {0}) rolls back this change.' -f $coveringSeq); continue }
        if ($selectedSeq.Count -gt 0 -and $entrySeq -notin $selectedSeq) { $preview.status = 'NotSelected'; continue }
        # An update or assignment of an object created by the run whose deletion is not part of this rollback is put back from its snapshot (never NotNeeded without an undo).
        if ($deleted.Contains([string]$entry.targetId)) { $preview.status = 'NotNeeded'; $preview.message = 'Deleting the object created by the run rolls back this change.'; continue }
        if ($operation -eq 'RELATIONSHIP') { $preview.status = 'ManualOnly'; continue }
        try {
            $type = @($Catalog.types | Where-Object { $_.key -eq [string]$entry.typeKey }) | Select-Object -First 1
            if ($null -eq $type) { throw 'Type not in the catalog.' }
            Assert-IbrTypeEndpoint -Type $type -Endpoint ([string]$entry.endpoint)
            $planItem = Assert-IbrRollbackOperation -Entry $entry -Journal $journal -Plan $plan -RunId (Split-Path -Path $folder -Leaf) -Type $type
            $snapshot = if ($operation -ne 'CREATE') { Read-IbrRollbackSnapshot -RunFolder $folder -Entry $entry } else { $null }
            $path = '/{0}{1}/{2}' -f [string]$type.api, [string]$entry.endpoint, [string]$entry.targetId
            $state = Get-IbrTargetObjectState -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId)
            if ($null -ne $state) { $preview.targetName = Get-IbrObjectDisplayName $state.Body }
            $preview.evidence = Get-IbrRollbackHash ([pscustomobject]@{ body = $(if ($null -ne $state) { $state.Body }); assignments = @($(if ($null -ne $state) { $state.Assignments | Where-Object { $null -ne $_ } | ForEach-Object { ConvertTo-IbrJson -InputObject $_ -Compress } | Sort-Object })); snapshot = $snapshot })
            switch ($operation) {
                'CREATE' {
                    [void]$deleted.Add([string]$entry.targetId)
                    if ($null -eq $state) { $preview.status = 'NoChange'; $preview.message = 'The object no longer exists.'; continue }
                    Assert-IbrCreatedObject -Entry $entry -Journal $journal -Plan $plan -PlanItem $planItem -Type $type -State $state
                    if (Test-IbrUnassignBeforeDelete -Type $type) {
                        $perAssignment = Get-IbrPerAssignmentPath -Type $type
                        foreach ($assignment in @(Get-IbrRestoredAssignment -TargetId ([string]$entry.targetId) -Journal $journal -Current @($state.Assignments))) {
                            $preview.changes.Add('assignment removed: ' + (Get-IbrAssignmentLabel -Assignment $assignment))
                            $preview.writes.Add(('DELETE {0}/{1}/{2}' -f $path, $perAssignment, (Get-IbrPropertyText $assignment 'id')))
                        }
                    }
                    foreach ($linkedPath in @(Get-IbrCreatedLinkedChild -Type $type -Body $state.Body -KnownId @(Get-IbrObjectPropertyOrDefault $entry 'linkedIds' @()))) { $preview.writes.Add(('DELETE /{0}{1}' -f [string]$type.api, $linkedPath)) }
                    $links = @(Get-IbrCreatedAppLink -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Journal $journal)
                    if ($links.Count -gt 0) {
                        foreach ($link in $links) { $preview.changes.Add(('relationship removed: app {0}' -f (Get-IbrPropertyText $link 'targetDisplayName'))) }
                        $preview.writes.Add('POST ' + $path + '/updateRelationships')
                    }
                    $preview.changes.Add(('object deleted, with its {0} assignment(s)' -f @($state.Assignments | Where-Object { $null -ne $_ }).Count))
                    $preview.writes.Add('DELETE ' + $path)
                }
                'UPDATE' {
                    if ($null -eq $state) { throw 'The target object no longer exists.' }
                    foreach ($difference in @(Get-IbrRestoreDifference -Type $type -ExpectedObject $snapshot.object -ActualObject $state.Body)) { $preview.changes.Add(('{0} ({1})' -f $difference.path, $difference.kind)) }
                    if ($preview.changes.Count -gt 0) {
                        $preview.writes.Add(('{0} {1}' -f $(if ([string](Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $type) 'update' 'PATCH') -eq 'PUT') { 'PUT' } else { 'PATCH' }), $path))
                        foreach ($childWrite in @(Get-IbrChildWritePreview -Type $type -Object $snapshot.object -Root ('/{0}{1}' -f [string]$type.api, [string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Operation Update -CurrentObject $state.Body)) { $preview.writes.Add($childWrite) }
                        $updateContext = @{ Limitations = [Collections.Generic.List[string]]::new(); Object = $snapshot.object; CurrentObject = $state.Body; EndpointPath = [string]$entry.endpoint; TargetId = [string]$entry.targetId; Operation = 'Update' }
                        foreach ($extraWrite in @(Invoke-IbrAdapterHook -Type $type -Hook 'PreviewWrites' -Arguments @($snapshot.object, ('/{0}{1}' -f [string]$type.api, [string]$entry.endpoint), [string]$entry.targetId, $type, $updateContext) | Where-Object { $_ })) { $preview.writes.Add([string]$extraWrite) }
                    }
                }
                'ASSIGN' {
                    if ($null -eq $state) { throw 'The target object no longer exists.' }
                    $previous = @($snapshot.assignments | Where-Object { $null -ne $_ })
                    $current = @($state.Assignments | Where-Object { $null -ne $_ })
                    $previousKeys = @($previous | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ })
                    $currentKeys = @($current | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ })
                    foreach ($assignment in $current) { if ((Get-IbrAssignmentKey -Assignment $assignment) -notin $previousKeys) { $preview.changes.Add('assignment removed: ' + (Get-IbrAssignmentLabel -Assignment $assignment)) } }
                    foreach ($assignment in $previous) { if ((Get-IbrAssignmentKey -Assignment $assignment) -notin $currentKeys) { $preview.changes.Add('assignment put back: ' + (Get-IbrAssignmentLabel -Assignment $assignment)) } }
                    foreach ($change in @(Get-IbrAssignmentChange -Expected $previous -Actual $current)) { $preview.changes.Add(('assignment values put back: {0}: {1}' -f (Get-IbrAssignmentLabel -Assignment $change.expected), ($change.differences -join ', '))) }
                    $perAssignment = Get-IbrPerAssignmentPath -Type $type
                    if ($perAssignment) {
                        foreach ($assignment in $previous) { if ((Get-IbrAssignmentKey -Assignment $assignment) -notin $currentKeys) { $preview.writes.Add(('POST {0}/{1}' -f $path, $perAssignment)) } }
                        foreach ($assignment in $current) { if ((Get-IbrAssignmentKey -Assignment $assignment) -notin $previousKeys) { $preview.writes.Add(('DELETE {0}/{1}/{2}' -f $path, $perAssignment, (Get-IbrPropertyText $assignment 'id'))) } }
                    }
                    elseif ($preview.changes.Count -gt 0) { $preview.writes.Add('POST ' + $path + '/' + (Get-IbrAssignSuffix -Type $type)) }
                }
            }
            $preview.status = if ($preview.writes.Count -gt 0) { 'WillWrite' } else { 'NoChange' }
        }
        catch { $preview.status = 'Error'; $preview.message = $_.Exception.Message }
    }
    return $results.ToArray()
}

function Get-IbrRollbackWritePattern {
    <#
    .SYNOPSIS
        Write patterns for Set-IbrGraphWritePolicy from a rollback preview: exactly the writes it lists.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([AllowEmptyCollection()][object[]]$Preview = @())
    $patterns = [Collections.Generic.List[string]]::new()
    foreach ($write in @($Preview | Where-Object { $null -ne $_ } | ForEach-Object { @($_.writes) })) {
        $method, $path = ([string]$write).Split(' ', 2)
        $patterns.Add($(if ($method -in @('PUT', 'PATCH')) { '^(PATCH|PUT) ' + [regex]::Escape($path) + '(/.*)?$' } else { '^' + $method + ' ' + [regex]::Escape($path) + '$' }))
    }
    return @($patterns | Select-Object -Unique)
}

function Get-IbrSettingDefinitionId {
    param($Value)
    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return }
    if ($Value -is [Collections.IEnumerable] -and $Value -isnot [Collections.IDictionary]) { foreach ($entry in $Value) { Get-IbrSettingDefinitionId -Value $entry }; return }
    foreach ($property in $Value.PSObject.Properties) {
        if ($property.Name -eq 'settingDefinitionId' -and $property.Value -is [string] -and $property.Value) { $property.Value }
        else { Get-IbrSettingDefinitionId -Value $property.Value }
    }
}

function Get-IbrSettingInstance {
    # Every setting instance (object with settingDefinitionId and an instance @odata.type), children included.
    param($Value)
    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return }
    if ($Value -is [Collections.IEnumerable] -and $Value -isnot [Collections.IDictionary]) { foreach ($entry in $Value) { Get-IbrSettingInstance -Value $entry }; return }
    $names = @($Value.PSObject.Properties.Name)
    if ('settingDefinitionId' -in $names -and '@odata.type' -in $names -and [string]$Value.'@odata.type' -match 'Setting(Collection)?Instance$') { $Value }
    foreach ($property in $Value.PSObject.Properties) { Get-IbrSettingInstance -Value $property.Value }
}

function Get-IbrSettingTypeName {
    param($Value)
    if ($null -eq $Value -or $null -eq $Value.PSObject.Properties['@odata.type']) { return '' }
    return ([string]$Value.'@odata.type' -replace '^#?microsoft\.graph\.deviceManagementConfiguration', '')
}

function Test-IbrSettingInstanceCompatibility {
    <#
    .SYNOPSIS
        Compares one setting instance of a backup with the setting definition read in the target
        tenant: instance kind, choice option, value type and integer range. Returns the reasons
        of incompatibility (none when compatible). A definition without type information is not
        judged.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$Instance, [AllowNull()][psobject]$Definition)
    $definitionType = Get-IbrSettingTypeName $Definition
    if (-not $definitionType) { return }
    $instanceType = Get-IbrSettingTypeName $Instance
    $expected = @{
        ChoiceSettingInstance = @('ChoiceSettingDefinition'); ChoiceSettingCollectionInstance = @('ChoiceSettingCollectionDefinition')
        SimpleSettingInstance = @('SimpleSettingDefinition'); SimpleSettingCollectionInstance = @('SimpleSettingCollectionDefinition')
        GroupSettingInstance = @('SettingGroupDefinition', 'SettingGroupCollectionDefinition'); GroupSettingCollectionInstance = @('SettingGroupCollectionDefinition')
    }
    if ($expected.ContainsKey($instanceType) -and $definitionType -notin $expected[$instanceType]) {
        ('{0} does not match the definition kind {1}' -f $instanceType, $definitionType)
        return
    }
    $optionIds = @(@(Get-IbrObjectPropertyOrDefault $Definition 'options' @()) | ForEach-Object { [string](Get-IbrObjectPropertyOrDefault $_ 'itemId' '') } | Where-Object { $_ })
    $choices = switch ($instanceType) {
        'ChoiceSettingInstance' { @(Get-IbrObjectPropertyOrDefault $Instance 'choiceSettingValue' $null) }
        'ChoiceSettingCollectionInstance' { @(Get-IbrObjectPropertyOrDefault $Instance 'choiceSettingCollectionValue' @()) }
        default { @() }
    }
    if ($optionIds.Count -gt 0) {
        foreach ($choice in @($choices | Where-Object { $null -ne $_ })) {
            $value = [string](Get-IbrObjectPropertyOrDefault $choice 'value' '')
            if ($value -notin $optionIds) { ('the option {0} is not an option of the definition' -f $value) }
        }
    }
    $values = switch ($instanceType) {
        'SimpleSettingInstance' { @(Get-IbrObjectPropertyOrDefault $Instance 'simpleSettingValue' $null) }
        'SimpleSettingCollectionInstance' { @(Get-IbrObjectPropertyOrDefault $Instance 'simpleSettingCollectionValue' @()) }
        default { @() }
    }
    $valueDefinition = Get-IbrObjectPropertyOrDefault $Definition 'valueDefinition' $null
    $valueDefinitionType = Get-IbrSettingTypeName $valueDefinition
    foreach ($value in @($values | Where-Object { $null -ne $_ })) {
        $valueType = Get-IbrSettingTypeName $value
        $kind = $valueType -replace 'SettingValue$', ''
        if ($valueDefinitionType -and $kind -in @('String', 'Integer') -and $valueDefinitionType -ne ($kind + 'SettingValueDefinition')) {
            ('the value type {0} does not match the value definition {1}' -f $valueType, $valueDefinitionType)
            continue
        }
        if ($kind -eq 'Integer' -and $null -ne $valueDefinition) {
            $number = [long](Get-IbrObjectPropertyOrDefault $value 'value' 0)
            $minimum = Get-IbrObjectPropertyOrDefault $valueDefinition 'minimumValue' $null
            $maximum = Get-IbrObjectPropertyOrDefault $valueDefinition 'maximumValue' $null
            if (($null -ne $minimum -and $number -lt [long]$minimum) -or ($null -ne $maximum -and $number -gt [long]$maximum)) { ('the value {0} is outside {1}..{2}' -f $number, $minimum, $maximum) }
        }
    }
}

function Get-IbrSettingDefinitionCollection {
    <#
    .SYNOPSIS
        Graph collection of the setting definitions of a Settings Catalog type: complianceSettings
        for the compliance policies (/deviceManagement/compliancePolicies), configurationSettings
        for every other Settings Catalog type.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([psobject]$Type)
    $paths = @(@(Get-IbrObjectPropertyOrDefault $Type 'endpoints' @()) | ForEach-Object { [string](Get-IbrObjectPropertyOrDefault $_ 'path' '') })
    if ($paths -contains '/deviceManagement/compliancePolicies') { return 'complianceSettings' }
    return 'configurationSettings'
}

function Test-IbrSettingDefinitionAvailability {
    <#
    .SYNOPSIS
        Before any write: reads in the target tenant every setting definition used by the
        Settings Catalog objects the plan creates or updates (GET only), and compares each
        setting instance with its definition. Returns one result per definition and object:
        Recognized, NotRecognized (HTTP 404), Incompatible (kind, option, value type or range)
        or Error.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Plan, [Parameter(Mandatory = $true)][psobject]$Source)
    $results = [Collections.Generic.List[object]]::new()
    $seen = @{}
    foreach ($item in @($Plan.items | Where-Object { $_.action -in @('Create', 'Update') })) {
        $sourceItem = @($Source.Items | Where-Object { $_.Key -eq $item.key }) | Select-Object -First 1
        if ($null -eq $sourceItem -or $null -eq $sourceItem.Type -or [string]$sourceItem.Type.adapter -ne 'SettingsCatalog') { continue }
        $settings = $sourceItem.Envelope.object.PSObject.Properties['settings']
        $settingsValue = if ($null -ne $settings) { $settings.Value } else { $null }
        $instances = @(Get-IbrSettingInstance -Value $settingsValue)
        $definitionCollection = Get-IbrSettingDefinitionCollection -Type $sourceItem.Type
        foreach ($definitionId in @(Get-IbrSettingDefinitionId -Value $settingsValue | Select-Object -Unique)) {
            $seenKey = $definitionCollection + '|' + $definitionId
            if (-not $seen.ContainsKey($seenKey)) {
                $status = 'Recognized'; $message = ''; $definition = $null
                try { $definition = Invoke-IbrGraphRequest -Method GET -Uri ('/deviceManagement/{0}/{1}' -f $definitionCollection, [Uri]::EscapeDataString($definitionId)) -Api beta -Step 'Check setting definition' -MaxRetries 2 }
                catch {
                    if ((Get-IbrGraphErrorStatus -ErrorRecord $_) -eq 404) { $status = 'NotRecognized'; $message = 'The target tenant does not know this setting definition.' }
                    else { $status = 'Error'; $message = $_.Exception.Message }
                }
                $seen[$seenKey] = [pscustomobject]@{ Status = $status; Message = $message; Definition = $definition }
            }
            $known = $seen[$seenKey]
            $status = $known.Status; $message = $known.Message
            $own = @($instances | Where-Object { [string]$_.settingDefinitionId -eq $definitionId })
            if ($status -eq 'Recognized') {
                $reasons = @($own | ForEach-Object { Test-IbrSettingInstanceCompatibility -Instance $_ -Definition $known.Definition })
                if ($reasons.Count -gt 0) { $status = 'Incompatible'; $message = 'The setting does not match its definition in the target tenant: ' + ($reasons -join '; ') }
            }
            $results.Add([pscustomobject]@{
                key = $item.key; displayName = $item.displayName; definitionId = $definitionId; status = $status; message = $message
                instanceType = (@($own | ForEach-Object { Get-IbrSettingTypeName $_ } | Select-Object -Unique) -join ', '); definitionType = (Get-IbrSettingTypeName $known.Definition)
            })
        }
    }
    return $results.ToArray()
}

function Assert-IbrSettingDefinition {
    <#
    .SYNOPSIS
        Last check before the writes of a restore, for the command line and the window: logs the
        result of Test-IbrSettingDefinitionAvailability and stops when a setting definition is
        unknown, incompatible or could not be read in the target tenant. GET only.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Plan, [Parameter(Mandatory = $true)][psobject]$Source)
    $checks = @(Test-IbrSettingDefinitionAvailability -Plan $Plan -Source $Source)
    foreach ($check in $checks) {
        $detail = if ($check.message) { ' - ' + $check.message } else { '' }
        Write-IbrLog ('Setting definition {0} ({1}): {2}{3}' -f $check.definitionId, $check.displayName, $check.status, $detail) -Level $(if ($check.status -eq 'Recognized') { 'INFO' } else { 'ERROR' })
    }
    $unknown = @($checks | Where-Object status -ne 'Recognized')
    if ($unknown.Count -eq 0) { return }
    $names = @($unknown | ForEach-Object { [string]$_.displayName } | Select-Object -Unique)
    $shown = (@($names | Select-Object -First 5) -join ', ') + $(if ($names.Count -gt 5) { ', ...' } else { '' })
    throw ('{0} setting definition(s) not recognized by the target tenant or not checked: the restore is stopped and nothing was written. Policies: {1}. The log gives each setting.' -f $unknown.Count, $shown)
}

function Test-IbrDeferredReferencePath {
    param([string]$Path, [psobject]$Type)
    if ($Path.StartsWith('navigation:')) { return $true }
    $spec = Get-IbrRestoreSpec -Type $Type
    if ($null -eq $spec) { return $false }
    foreach ($deferred in @(Get-IbrObjectPropertyOrDefault $spec 'deferredReferencePaths' @())) {
        if ($Path -eq $deferred -or $Path.StartsWith($deferred + '[') -or $Path.StartsWith($deferred + '.')) { return $true }
    }
    return $false
}

function Get-IbrProtectedTargetReason {
    <#
    .SYNOPSIS
        Reason why a target object must not be written, or an empty string. A built-in object is never
        written; a default object is written only from the default object of the backup. The object
        itself decides, not the flags recorded in the backup file.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][psobject]$SourceObject, [AllowNull()]$TargetObject)

    if ($null -eq $TargetObject) { return '' }
    $targetFlags = @(Get-IbrItemFlag -Type $Type -Item $TargetObject)
    if ($targetFlags -contains 'BuiltIn') { return 'The match is a protected object of the target: a built-in or default object of the tenant is never changed.' }
    if ($targetFlags -contains 'Default' -and @(Get-IbrItemFlag -Type $Type -Item $SourceObject) -notcontains 'Default') { return 'The match is a protected object of the target: the default object of the tenant is changed only from the default object of a backup.' }
    return ''
}

function Get-IbrAllowedAction {
    param([psobject]$Type)
    $spec = Get-IbrRestoreSpec -Type $Type
    if ($null -eq $spec) { return @() }
    $allowed = @(Get-IbrObjectPropertyOrDefault $spec 'allowedActions' @())
    if ($allowed.Count -gt 0) { return $allowed }
    if ([string]$spec.update -eq 'None') { return @('Create', 'AssignOnly') }
    return @('Create', 'Update', 'AssignOnly')
}

function Get-IbrGlobalReferenceCheck {
    <#
    .SYNOPSIS
        Reads by its id, in the target tenant, every Microsoft template and ADMX definition an object
        needs (GET only). Their ids are the same in every tenant, so the map does not look for them:
        this tells when one is absent. Returns block records (absent, or not readable: never taken as
        present) and one note per template that a newer version replaced. The list of templates is not
        used: Intune can return a part of it without a nextLink (VALIDATION-MATRIX 6.50).
    .PARAMETER Cache
        Results by kind and id, shared by the objects of one plan: each id is read once.
    #>
    param([psobject]$Envelope, [psobject]$Map, [hashtable]$Cache)
    foreach ($reference in @($Envelope.ibr.references)) {
        $kind = [string]$reference.kind
        # The older endpoint security intents (path templateId) use another collection and check it at their creation.
        $collection = if ($kind -eq 'GroupPolicyDefinition') { 'groupPolicyDefinitions' } elseif ($kind -eq 'SettingsTemplate' -and [string]$reference.path -eq 'templateReference.templateId') { 'configurationPolicyTemplates' } else { '' }
        if (-not $collection -or -not [string]$reference.id) { continue }
        $entry = Get-IbrMapEntry -Map $Map -Kind $kind -Id ([string]$reference.id)
        $id = if ($null -ne $entry -and $entry.targetId) { [string]$entry.targetId } else { [string]$reference.id }
        $cacheKey = '{0}|{1}' -f $collection, $id
        if (-not $Cache.ContainsKey($cacheKey)) {
            $label = if ($kind -eq 'GroupPolicyDefinition') { 'administrative template definition' } else { 'Microsoft template' }
            $Cache[$cacheKey] = try {
                $read = Invoke-IbrGraphRequest -Method GET -Uri ('/deviceManagement/{0}/{1}' -f $collection, [Uri]::EscapeDataString($id)) -Api beta -Step 'Check template or definition' -MaxRetries 2
                if ([string](Get-IbrObjectPropertyOrDefault $read 'lifecycleState' '') -eq 'superseded') { [pscustomobject]@{ kind = 'Note'; message = ('The {0} {1} was replaced by a newer version in the target tenant.' -f $label, $id) } } else { [pscustomobject]@{ kind = ''; message = '' } }
            }
            catch {
                if (Test-IbrGraphObjectNotFound -ErrorRecord $_ -Id $id) { [pscustomobject]@{ kind = 'Block'; message = ('The {0} {1} does not exist in the target tenant.' -f $label, $id) } }
                else { [pscustomobject]@{ kind = 'Block'; message = ('The {0} {1} could not be read in the target tenant, so the tool cannot tell whether it exists: {2}' -f $label, $id, $_.Exception.Message) } }
            }
        }
        if ($Cache[$cacheKey].kind) { $Cache[$cacheKey] }
    }
}

function Get-IbrUpdateCatalog {
    <#
    .SYNOPSIS
        Update catalog of Microsoft as the target tenant returns it (GET only, read once per plan):
        Items, or Error when it cannot be read.
    #>
    param([hashtable]$Cache)
    if (-not $Cache.ContainsKey('updateCatalog')) {
        $Cache['updateCatalog'] = try { [pscustomobject]@{ Error = ''; Items = @(Get-IbrGraphCollection -Uri '/deviceManagement/windowsUpdateCatalogItems' -Api beta -Step 'Update catalog') } }
        catch { [pscustomobject]@{ Error = $_.Exception.Message; Items = @() } }
    }
    return $Cache['updateCatalog']
}

function Get-IbrFeatureVersionCheck {
    <#
    .SYNOPSIS
        Tells whether Microsoft still offers the Windows version of a feature update profile, from the
        update catalog of the target tenant. A block record when the version is not offered, is empty,
        or when the catalog cannot be read: never taken as offered. An update of a profile that already
        has this version in the target (read by its id) is not blocked: a note says it.
    #>
    param([psobject]$Envelope, [psobject]$PlanItem, [hashtable]$Cache)
    $version = [string]@(Get-IbrPathValue -InputObject $Envelope.object -Path 'featureUpdateVersion' | ForEach-Object Value)[0]
    if ([string]::IsNullOrWhiteSpace($version)) { return [pscustomobject]@{ kind = 'Block'; message = 'This feature update profile has no version in the backup.' } }
    $updates = Get-IbrUpdateCatalog -Cache $Cache
    $offered = @($updates.Items | Where-Object { [string](Get-IbrObjectPropertyOrDefault $_ '@odata.type' '') -like '*windowsFeatureUpdateCatalogItem' } | ForEach-Object { [string](Get-IbrObjectPropertyOrDefault $_ 'version' '') } | Where-Object { $_ })
    if ($version -in $offered) { return }
    $problem = if ($updates.Error) { $updates.Error } elseif ($offered.Count -eq 0) { 'the catalog has no feature update.' } else { '' }
    $message = if ($problem) { 'The Microsoft update catalog could not be read in the target tenant, so the tool cannot tell whether "{0}" is still offered: {1}' -f $version, $problem } else { 'Microsoft no longer offers "{0}" as a feature update.' -f $version }
    if ($PlanItem.action -eq 'Update' -and $PlanItem.targetId) {
        try { $current = Invoke-IbrGraphRequest -Method GET -Uri ('/deviceManagement/windowsFeatureUpdateProfiles/{0}' -f [Uri]::EscapeDataString([string]$PlanItem.targetId)) -Api beta -Step 'Read the version of the target' -MaxRetries 2 }
        catch { return [pscustomobject]@{ kind = 'Block'; message = ('{0} The version of the target profile could not be read: {1}' -f $message, $_.Exception.Message) } }
        if ([string](Get-IbrObjectPropertyOrDefault $current 'featureUpdateVersion' '') -eq $version) { return [pscustomobject]@{ kind = 'Note'; message = ('{0} The target profile already uses it: its version does not change.' -f $message) } }
    }
    return [pscustomobject]@{ kind = 'Block'; message = ('{0} Create this profile by hand with a version still offered.' -f $message) }
}

function Get-IbrExpeditedReleaseCheck {
    <#
    .SYNOPSIS
        Tells whether Microsoft still offers the release of an expedited quality update profile, from
        the update catalog of the target tenant (GET only, read once per plan). A block record when the
        release is not offered, is not a date, or when the catalog cannot be read: never taken as
        offered. A limitation when the catalog has another time on the same day.
    #>
    param([psobject]$Envelope, [hashtable]$Cache)
    $toUtc = {
        param($Value)
        $parsed = [datetimeoffset]::MinValue
        if ($Value -is [datetime]) { return ([datetime]$Value).ToUniversalTime() }
        if ([datetimeoffset]::TryParse([string]$Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsed)) { return $parsed.UtcDateTime }
    }
    $text = @(Get-IbrPathValue -InputObject $Envelope.object -Path 'expeditedUpdateSettings.qualityUpdateRelease' | ForEach-Object Value)[0]
    $release = & $toUtc $text
    if ($null -eq $release) { return [pscustomobject]@{ kind = 'Block'; message = ('The release of this expedited update is not a date ("{0}"), so the tool cannot tell whether Microsoft still offers it.' -f $text) } }
    if (-not $Cache.ContainsKey('expeditedReleases')) {
        $Cache['expeditedReleases'] = try {
            $read = Get-IbrUpdateCatalog -Cache $Cache
            if ($read.Error) { throw $read.Error }
            $updates = @($read.Items | Where-Object { [string](Get-IbrObjectPropertyOrDefault $_ '@odata.type' '') -like '*windowsQualityUpdateCatalogItem' })
            if ($updates.Count -eq 0) { throw 'the catalog has no quality update.' }
            [pscustomobject]@{ Error = ''; Dates = @($updates | Where-Object { (Get-IbrObjectPropertyOrDefault $_ 'isExpeditable' $false) -eq $true } | ForEach-Object { & $toUtc (Get-IbrObjectPropertyOrDefault $_ 'releaseDateTime' '') }) }
        }
        catch { [pscustomobject]@{ Error = $_.Exception.Message; Dates = @() } }
    }
    $offered = $Cache['expeditedReleases']
    if ($offered.Error) { return [pscustomobject]@{ kind = 'Block'; message = ('The Microsoft update catalog could not be read in the target tenant, so the tool cannot tell whether the release of this expedited update is still offered: {0}' -f $offered.Error) } }
    if ($release -in $offered.Dates) { return }
    $day = $release.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
    if ($release.Date -in @($offered.Dates | ForEach-Object Date)) { return [pscustomobject]@{ kind = 'Limitation'; message = ('Microsoft offers the release of {0} with another time than the backup: check the release in Intune after the restore.' -f $day) } }
    return [pscustomobject]@{ kind = 'Block'; message = ('Microsoft no longer offers the release of {0} as an expedited update. Create this profile by hand with a release still offered.' -f $day) }
}

function New-IbrRestorePlan {
    <#
    .SYNOPSIS
        Builds the restore plan: one item per backup object with its action (Create, Update,
        Assign, Skip, Blocked), its reasons, limitations, dependencies and reversibility,
        ordered by restore layer and dependencies.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Source,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][psobject]$Map,
        [ValidateSet('MissingOnly', 'MissingAndUpdate', 'Copy', 'AssignmentsOnly')][string]$Mode = 'MissingOnly',
        [ValidateSet('Merge', 'Replace')][string]$AssignmentMode = 'Merge',
        [string[]]$IncludeKey = @(),
        [string[]]$IncludeType = @(),
        [string]$CopySuffix = ' (restored)',
        [ValidateSet('Test', 'Production')][string]$TargetEnvironment = 'Production',
        [switch]$AllowUnvalidatedTypes,
        [switch]$SkipUnresolvedAssignments,
        # Intune service release of the target (New-IbrIntuneServiceRelease); $null = Unknown.
        [AllowNull()][psobject]$TargetIntuneServiceRelease = $null,
        [datetime]$Timestamp = [datetime]::UtcNow
    )

    if ($AllowUnvalidatedTypes -and $TargetEnvironment -ne 'Test') { throw 'Validation mode (-AllowUnvalidatedTypes) is allowed only for a target tenant profile with Environment=Test.' }
    $planItems = [Collections.Generic.List[object]]::new()
    $byKey = @{}
    $bySelf = @{}
    $globalChecks = @{}
    $order = 0
    foreach ($sourceItem in $Source.Items) {
        $included = ($IncludeKey.Count -eq 0 -or $sourceItem.Key -in $IncludeKey) -and ($IncludeType.Count -eq 0 -or $sourceItem.TypeKey -in $IncludeType)
        if (-not $included) { continue }
        $planItem = New-IbrPlanItem -SourceItem $sourceItem -Order $order
        $order++
        $planItems.Add($planItem)
        $byKey[$planItem.key] = [pscustomobject]@{ Plan = $planItem; Source = $sourceItem }
        if ($null -ne $sourceItem.Type -and $sourceItem.SourceId) { $bySelf[('{0}|{1}' -f $sourceItem.Type.referenceKind, $sourceItem.SourceId)] = $planItem.key }
    }

    # 0. An object the target list shows is read by its id before the plan relies on it (item and direct references).
    $confirmations = @{}
    foreach ($pair in $byKey.Values) {
        if ($null -eq $pair.Source.Type) { continue }
        $selfKey = '{0}|{1}' -f $pair.Source.Type.referenceKind, $pair.Source.SourceId
        $referenceKeys = @($(if ($null -ne $pair.Source.Envelope) { Get-IbrObjectPropertyOrDefault $pair.Source.Envelope.ibr 'references' @() }) | Where-Object { $null -ne $_ } | ForEach-Object { '{0}|{1}' -f $_.kind, $_.id })
        foreach ($key in @($(if ($Mode -ne 'Copy') { $selfKey })) + $referenceKeys) { if ($key -and -not $confirmations.ContainsKey($key)) { $confirmations[$key] = Confirm-IbrMapEntry -Map $Map -Key $key } }
    }

    # 1. Action from the mode, the target match and the support gate.
    foreach ($pair in $byKey.Values) {
        $planItem = $pair.Plan
        $sourceItem = $pair.Source
        $type = $sourceItem.Type
        if ($sourceItem.Problems.Count -gt 0) { foreach ($problem in $sourceItem.Problems) { Set-IbrPlanBlocked -PlanItem $planItem -Reason $problem }; continue }
        # An object saved with a known limitation (content not in the backup) is never restored automatically.
        $itemLimitations = @(Get-IbrObjectPropertyOrDefault $sourceItem.Envelope.ibr 'limitations' @() | Where-Object { $_ })
        if ($itemLimitations.Count -gt 0) {
            if ($null -eq (Get-IbrRestoreSpec -Type $type) -or @(Get-IbrAllowedAction -Type $type).Count -eq 0) { Set-IbrPlanBlocked -PlanItem $planItem -Reason ("{0} is export only: it cannot be restored." -f $type.key) }
            foreach ($limitation in $itemLimitations) { Set-IbrPlanBlocked -PlanItem $planItem -Reason ('Known limitation: ' + $limitation + ' The object cannot be restored automatically.') }
            continue
        }
        $spec = Get-IbrRestoreSpec -Type $type
        $allowed = @(Get-IbrAllowedAction -Type $type)
        if ($null -eq $spec -or $allowed.Count -eq 0) { Set-IbrPlanBlocked -PlanItem $planItem -Reason ("{0} is export only: it cannot be restored." -f $type.key); continue }
        # Type-level notes are shown to the user; limitations are what applies to this object.
        foreach ($limitation in @($type.knownLimitations)) { if ($limitation) { $planItem.notes.Add([string]$limitation) } }

        $entry = Get-IbrMapEntry -Map $Map -Kind ([string]$type.referenceKind) -Id $sourceItem.SourceId
        $exists = $null -ne $entry -and $entry.status -eq 'Mapped'
        if ($exists) {
            $planItem.targetId = [string]$entry.targetId
            $planItem.targetDisplayName = [string]$entry.targetName
            $planItem.match = [string]$entry.method
        }
        $ambiguous = $null -ne $entry -and $entry.status -in @('Ambiguous', 'Unconfirmed')
        $flags = @(@($sourceItem.Envelope.ibr.flags) + @(Get-IbrItemFlag -Type $type -Item $sourceItem.Envelope.object) | Where-Object { $_ } | Select-Object -Unique)
        $hasAssignments = $null -ne $sourceItem.Assignments -and @($sourceItem.Assignments).Count -gt 0
        $canAssign = $null -ne (Get-IbrObjectPropertyOrDefault $spec 'assign' $null)

        if ($ambiguous -and $Mode -ne 'Copy') {
            $blockText = if ($entry.status -eq 'Ambiguous' -and [int]$entry.candidates -eq 1) { 'The target object is not certain: {0}' } elseif ($entry.status -eq 'Unconfirmed' -and $entry.method -eq 'Manual') { 'The target object is not certain, nothing is created: {0}' } elseif ($entry.status -eq 'Unconfirmed') { 'An earlier restore may have created this object; it is not created again until that is confirmed: {0}' } else { 'Several target objects match: {0}' }
            Set-IbrPlanBlocked -PlanItem $planItem -Reason ($blockText -f $entry.reason); continue
        }
        if ($flags -contains 'BuiltIn') { $planItem.action = 'Skip'; $planItem.reasons.Add('Built-in object: it exists in every tenant and is not restored.')
            foreach ($childSpec in @(Get-IbrLinkedChildSpec -Type $type)) {
                $left = @(Get-IbrLinkedChild -Object $sourceItem.Envelope.object -ChildSpec $childSpec).Count
                if ($left -gt 0) { $planItem.reasons.Add(('Not restored: {0} {1} of this built-in object. Add them by hand from the backup.' -f $left, [string]$childSpec.label)) }
            }
            continue
        }

        $packageProblem = [string](Get-IbrObjectPropertyOrDefault (Get-IbrObjectPropertyOrDefault $sourceItem 'Package' $null) 'Problem' '')
        switch ($Mode) {
            'Copy' {
                if ($flags -contains 'Default') { $planItem.action = 'Skip'; $planItem.reasons.Add('Default object: it cannot be copied.') }
                elseif ('Create' -notin $allowed) { Set-IbrPlanBlocked -PlanItem $planItem -Reason $(if ($packageProblem) { $packageProblem } else { "{0} objects cannot be created by the tool." -f $type.key }) }
                else { $planItem.action = 'Create'; $planItem.targetId = ''; $planItem.match = 'None' }
            }
            'AssignmentsOnly' {
                if (-not $exists) { $planItem.action = 'Skip'; $planItem.reasons.Add('The object is not in the target: assignments only applies to existing objects.') }
                elseif (-not $canAssign) { $planItem.action = 'Skip'; $planItem.reasons.Add('The tool does not restore assignments of this type.') }
                elseif (-not $hasAssignments -and $AssignmentMode -eq 'Merge') { $planItem.action = 'Skip'; $planItem.reasons.Add('The backup has no assignment for this object.') }
                else { $planItem.action = 'Assign'; $planItem.assign = $true }
            }
            default {
                if ($exists) {
                    if ($Mode -eq 'MissingOnly') {
                        $planItem.action = 'Skip'; $planItem.reasons.Add('The object already exists in the target.')
                        $confirmation = $confirmations['{0}|{1}' -f $type.referenceKind, $sourceItem.SourceId]
                        if ($null -ne $confirmation -and $confirmation.message) { $planItem.reasons.Add($confirmation.message) }
                    }
                    elseif ('Update' -in $allowed) { $planItem.action = 'Update'; $planItem.assign = $canAssign -and ($hasAssignments -or $AssignmentMode -eq 'Replace') }
                    elseif ('AssignOnly' -in $allowed -and $canAssign -and ($hasAssignments -or $AssignmentMode -eq 'Replace')) {
                        $planItem.action = 'Assign'; $planItem.assign = $true
                        $planItem.reasons.Add('The object cannot be updated by the tool: only its assignments are applied.')
                    }
                    else { $planItem.action = 'Skip'; $planItem.reasons.Add('The object exists and the tool does not update this type.') }
                }
                elseif ($flags -contains 'Default') { Set-IbrPlanBlocked -PlanItem $planItem -Reason 'Default object not found in the target: it cannot be created.' }
                elseif ('Create' -notin $allowed -and $packageProblem) { Set-IbrPlanBlocked -PlanItem $planItem -Reason $packageProblem }
                elseif ('Create' -notin $allowed) { Set-IbrPlanBlocked -PlanItem $planItem -Reason (("The object is not in the target and {0} objects cannot be created by the tool: only the assignments of an object that already exists in the target are applied. {1}" -f $type.key, [string]@($type.knownLimitations)[0]).TrimEnd()) }
                else {
                    $planItem.action = 'Create'; $planItem.assign = $canAssign -and $hasAssignments
                    $confirmation = $confirmations['{0}|{1}' -f $type.referenceKind, $sourceItem.SourceId]
                    if ($null -ne $confirmation -and @($confirmation.deleted).Count -gt 0) { $planItem.reasons.Add('The target still lists a deleted object of this name (not found by its id): created again.') }
                }
            }
        }
        if ($planItem.action -notin $script:IbrWriteActions) { continue }
        # The name can match a default or built-in object of the target; the target object is read again before the write.
        if ($planItem.action -ne 'Create' -and $Map.PSObject.Properties['Lookup'] -and $null -ne $Map.Lookup) {
            $targetRow = @($Map.Lookup.Inventory.Items[[string]$type.key]) | Where-Object { $null -ne $_ -and (Get-IbrPropertyText $_ 'id') -eq $planItem.targetId } | Select-Object -First 1
            $protected = Get-IbrProtectedTargetReason -Type $type -SourceObject $sourceItem.Envelope.object -TargetObject $targetRow
            if ($protected) { Set-IbrPlanBlocked -PlanItem $planItem -Reason $protected; continue }
        }
        if ($hasAssignments -and -not $canAssign) { $planItem.limitations.Add('The tool does not restore assignments of this type.') }
        if ($planItem.action -in @('Create', 'Update')) {
            foreach ($secret in @($sourceItem.Envelope.ibr.secretsNotExported)) { $planItem.limitations.Add(('Secret value not in the backup: ' + ([string]$secret -replace ' \(.*$', ''))) }
        }

        # Assignments Intune refuses (all devices on update profiles) or does not keep as sent (an exclusion stored
        # as an inclusion, a filter dropped): the whole object is blocked. Leaving out the exclusion or the filter
        # alone would target more devices, so it is never dropped silently.
        if ($planItem.assign) {
            $refused = @(Get-IbrRefusedAssignmentTarget -Assignment @($sourceItem.Assignments) -Type $type)
            if ($refused.Count -gt 0) { Set-IbrPlanBlocked -PlanItem $planItem -Reason ($refused -join ' '); continue }
        }

        # A character Intune refuses in a property of this type (catalog restore.refusedCharacters): Intune answers a
        # generic error that names nothing, so the plan says it. The value is never changed by the tool.
        if ($planItem.action -in @('Create', 'Update')) {
            foreach ($message in @(Get-IbrRefusedCharacter -Type $type -Object $sourceItem.Envelope.object -NameSuffix $(if ($Mode -eq 'Copy') { $CopySuffix } else { '' }))) { Set-IbrPlanBlocked -PlanItem $planItem -Reason $message }
        }

        $validated = Get-IbrRestoreLevel -SourceItem $sourceItem -Action ([string]$planItem.action)
        $restorePackage = if ($planItem.action -eq 'Create') { Get-IbrRestorePackage -SourceItem $sourceItem } else { $null }
        if ($validated -in $script:IbrUnvalidatedLevels -and -not $AllowUnvalidatedTypes) {
            Set-IbrPlanBlocked -PlanItem $planItem -Reason ("The restore of {0} has not been validated on a real tenant yet. Use validation mode (-AllowUnvalidatedTypes) on a Test tenant." -f $(if ($null -ne $restorePackage) { 'an app with its package' } else { $type.key }))
            continue
        }
        if ($validated -in $script:IbrUnvalidatedLevels) { $planItem.notes.Add('Validation mode: restore of this type not yet validated on a real tenant.') }
        if (Test-IbrAdapterHook -Type $type -Hook 'PlanCheck') {
            foreach ($check in @(Invoke-IbrAdapterHook -Type $type -Hook 'PlanCheck' -Arguments @($sourceItem.Envelope, $type, @{ SameTenant = [bool]$Map.SameTenant; Action = [string]$planItem.action; Map = $Map; Package = ($null -ne $restorePackage) }))) {
                if ($null -eq $check) { continue }
                if ([string]$check.kind -eq 'Block') { Set-IbrPlanBlocked -PlanItem $planItem -Reason ([string]$check.message) } elseif ([string]$check.kind -eq 'Note') { $planItem.notes.Add([string]$check.message) } else { $planItem.limitations.Add([string]$check.message) }
            }
        }
        if ($planItem.action -in @('Create', 'Update')) {
            foreach ($check in @(Get-IbrGlobalReferenceCheck -Envelope $sourceItem.Envelope -Map $Map -Cache $globalChecks | Where-Object { $_ })) {
                if ($check.kind -eq 'Block') { Set-IbrPlanBlocked -PlanItem $planItem -Reason ([string]$check.message) }
                elseif (-not $planItem.notes.Contains([string]$check.message)) { $planItem.notes.Add([string]$check.message) }
            }
            if ([string]$type.key -eq 'FeatureUpdateProfile') {
                foreach ($check in @(Get-IbrFeatureVersionCheck -Envelope $sourceItem.Envelope -PlanItem $planItem -Cache $globalChecks | Where-Object { $_ })) {
                    if ($check.kind -eq 'Block') { Set-IbrPlanBlocked -PlanItem $planItem -Reason ([string]$check.message) } else { $planItem.notes.Add([string]$check.message) }
                }
            }
            if ([string]$type.key -eq 'QualityUpdateProfile') {
                foreach ($check in @(Get-IbrExpeditedReleaseCheck -Envelope $sourceItem.Envelope -Cache $globalChecks | Where-Object { $_ })) {
                    if ($check.kind -eq 'Block') { Set-IbrPlanBlocked -PlanItem $planItem -Reason ([string]$check.message) } else { $planItem.limitations.Add([string]$check.message) }
                }
            }
        }
        # Read and checked completely now: the plan never announces an app that its package would stop.
        if ($null -ne $restorePackage -and $planItem.action -eq 'Create') {
            $opened = $null
            try {
                $opened = Open-IbrRestorePackage -Package $restorePackage
                $planItem | Add-Member -NotePropertyName package -NotePropertyValue ([pscustomobject][ordered]@{ packageId = (Get-IbrPropertyText $restorePackage.Entry 'packageId'); sha256 = $opened.Sha256; setupFile = $opened.SetupFile; size = [int64]$opened.Size; sizeEncrypted = [int64]$opened.Content.Length })
                if ((Get-IbrPropertyText $restorePackage.Entry 'match') -eq 'Name') { $planItem.reasons.Add('The package was recognized by its file name and its exact size only: check that it is the published file.') }
                switch (Get-IbrPropertyText $restorePackage.Entry 'signature') {
                    'NotTrusted' { $planItem.reasons.Add('The computer that saved the package did not trust its signature: check the file.') }
                    'None' { $planItem.reasons.Add('The package is not signed.') }
                    'NotChecked' { $planItem.reasons.Add('The signature of the package is not checked by the tool.') }
                    'Trusted' { }
                    # A Win32 package is recognized by its content and has no signature; any other file must say it.
                    default { if ((Get-IbrPropertyText $restorePackage.Entry 'match') -ne 'Content') { $planItem.reasons.Add('The backup does not say if the signature of the package was checked: check the file.') } }
                }
            }
            catch { Set-IbrPlanBlocked -PlanItem $planItem -Reason ('The package of the app cannot be used, the app is not created: ' + $_.Exception.Message) }
            finally { Close-IbrIntuneWin -Package $opened }
        }
    }

    # 2. Objects created by the run become PendingCreate in the map.
    foreach ($pair in $byKey.Values) {
        if ($pair.Plan.action -ne 'Create' -or $null -eq $pair.Source.Type -or $Mode -eq 'Copy') { continue }
        $entry = Get-IbrMapEntry -Map $Map -Kind ([string]$pair.Source.Type.referenceKind) -Id $pair.Source.SourceId
        if ($null -ne $entry) { $entry.status = 'PendingCreate'; $entry.method = 'CreatedInRun'; $entry.reason = 'Created by this restore.' }
    }

    # 3. References and dependencies, repeated until no more item is blocked.
    do {
        $changed = $false
        foreach ($pair in $byKey.Values) {
            $planItem = $pair.Plan
            if ($planItem.action -notin $script:IbrWriteActions) { continue }
            $type = $pair.Source.Type
            $planItem.dependsOn.Clear()
            $planItem.droppedAssignments.Clear()
            $blockReason = ''
            $writesObject = $planItem.action -in @('Create', 'Update')
            foreach ($reference in @($pair.Source.Envelope.ibr.references)) {
                $path = [string]$reference.path
                $isAssignment = $path.StartsWith('assignments[')
                if ($isAssignment -and -not $planItem.assign) { continue }
                if (-not $isAssignment -and -not $writesObject) { continue }
                # Intune shows a dependency on both apps. Seen from the app that is used, it is never written: it gives no order.
                if ($path -match '^relationships\[(\d+)\]' -and (Test-IbrDeferredReferencePath -Path $path -Type $type) -and (Get-IbrPropertyText @($pair.Source.Envelope.object.relationships)[[int]$Matches[1]] 'targetType') -eq 'parent') { continue }
                $entry = Get-IbrMapEntry -Map $Map -Kind ([string]$reference.kind) -Id ([string]$reference.id)
                $status = if ($null -ne $entry) { [string]$entry.status } elseif ($Map.SameTenant) { 'Mapped' } else { 'Missing' }
                if ($status -eq 'PendingCreate') {
                    $dependencyKey = $bySelf[('{0}|{1}' -f $reference.kind, $reference.id)]
                    if ($dependencyKey -and $byKey[$dependencyKey].Plan.action -eq 'Create') {
                        if ($dependencyKey -ne $planItem.key -and -not $planItem.dependsOn.Contains($dependencyKey)) { $planItem.dependsOn.Add($dependencyKey) }
                        continue
                    }
                    $status = 'Missing'
                }
                if ($status -eq 'Mapped') { continue }
                $label = '{0} {1}' -f $reference.kind, $(if ($null -ne $entry -and $entry.sourceName) { "'" + $entry.sourceName + "'" } else { $reference.id })
                if (Test-IbrDeferredReferencePath -Path $path -Type $type) {
                    $message = 'Reference to {0} not restored ({1}).' -f $label, $status
                    if (-not $planItem.limitations.Contains($message)) { $planItem.limitations.Add($message) }
                    continue
                }
                if ($isAssignment) {
                    $index = [int]([regex]::Match($path, '^assignments\[(\d+)\]').Groups[1].Value)
                    if ($SkipUnresolvedAssignments) {
                        if (-not $planItem.droppedAssignments.Contains($index)) { $planItem.droppedAssignments.Add($index) }
                        $message = 'Assignment to {0} skipped ({1}).' -f $label, $status
                        if (-not $planItem.limitations.Contains($message)) { $planItem.limitations.Add($message) }
                        continue
                    }
                    $blockReason = 'Assignment to {0} cannot be resolved ({1}). Map it or use -SkipUnresolvedAssignments.' -f $label, $status
                    break
                }
                $blockReason = 'Reference to {0} cannot be resolved ({1}).' -f $label, $status
                break
            }
            if ($blockReason) {
                Set-IbrPlanBlocked -PlanItem $planItem -Reason $blockReason
                $changed = $true
                continue
            }
            foreach ($dependency in @($planItem.dependsOn)) {
                if ($byKey[$dependency].Plan.action -ne 'Create') {
                    Set-IbrPlanBlocked -PlanItem $planItem -Reason ("Depends on {0}, which is not created." -f $byKey[$dependency].Plan.displayName)
                    $changed = $true
                    break
                }
            }
        }
        foreach ($pair in $byKey.Values) {
            if ($pair.Plan.action -eq 'Blocked' -and $null -ne $pair.Source.Type -and $Mode -ne 'Copy') {
                $entry = Get-IbrMapEntry -Map $Map -Kind ([string]$pair.Source.Type.referenceKind) -Id $pair.Source.SourceId
                if ($null -ne $entry -and $entry.status -eq 'PendingCreate') { $entry.status = 'Missing'; $entry.method = 'None'; $entry.reason = 'The object is blocked in the plan.' }
            }
        }
    } while ($changed)

    # 4. Reversibility and order (restore layer, then dependencies; cycles are blocked).
    foreach ($planItem in $planItems) {
        $planItem.reversibility = switch ($planItem.action) { 'Create' { 'ReversibleWithConfirmation' } 'Update' { 'Reversible' } 'Assign' { 'Reversible' } default { 'NotApplicable' } }
    }
    $ordered = [Collections.Generic.List[object]]::new()
    $done = [Collections.Generic.HashSet[string]]::new()
    $pending = [Collections.Generic.List[object]]::new()
    foreach ($planItem in @($planItems | Sort-Object layer, order)) { if ($planItem.action -in $script:IbrWriteActions) { $pending.Add($planItem) } }
    while ($pending.Count -gt 0) {
        $next = $null
        foreach ($candidate in $pending) {
            if (@($candidate.dependsOn | Where-Object { -not $done.Contains($_) }).Count -eq 0) { $next = $candidate; break }
        }
        if ($null -eq $next) {
            foreach ($candidate in @($pending)) { Set-IbrPlanBlocked -PlanItem $candidate -Reason 'Dependency cycle between objects of the plan.'; $candidate.reversibility = 'NotApplicable' }
            break
        }
        [void]$pending.Remove($next)
        [void]$done.Add($next.key)
        $ordered.Add($next)
    }
    foreach ($planItem in @($planItems | Sort-Object layer, order)) { if (-not $ordered.Contains($planItem)) { $ordered.Add($planItem) } }
    $index = 0
    foreach ($planItem in $ordered) { $planItem.order = $index; $index++ }

    $summary = [ordered]@{}
    foreach ($action in @('Create', 'Update', 'Assign', 'Skip', 'Blocked')) { $summary[$action] = @($ordered | Where-Object { $_.action -eq $action }).Count }
    return [pscustomobject][ordered]@{
        planSchemaVersion         = $script:IbrPlanSchemaVersion
        createdUtc                = $Timestamp.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
        toolVersion               = (Get-IbrToolInfo).ToolVersion
        catalogVersion            = [string]$Catalog.catalogVersion
        backupPath                = $Source.Path
        backupCreatedUtc          = [string]$Source.Manifest.createdUtc
        sourceTenantId            = $Map.SourceTenantId
        targetTenantId            = $Map.TargetTenantId
        sameTenant                = $Map.SameTenant
        targetEnvironment         = $TargetEnvironment
        mode                      = $Mode
        assignmentMode            = $AssignmentMode
        copySuffix                = $CopySuffix
        allowUnvalidatedTypes     = [bool]$AllowUnvalidatedTypes
        skipUnresolvedAssignments = [bool]$SkipUnresolvedAssignments
        # Backup and target Intune service releases: a difference is a warning, never a block.
        intuneServiceRelease      = (Compare-IbrIntuneServiceRelease -Source $Source.Manifest -Target $TargetIntuneServiceRelease)
        summary                   = [pscustomobject]$summary
        items                     = $ordered.ToArray()
    }
}

#endregion

#region Run folder and journal

function New-IbrRunId {
    param([datetime]$Timestamp)
    return '{0}-{1}' -f $Timestamp.ToUniversalTime().ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture), ([guid]::NewGuid().ToString('N').Substring(0, 6))
}

function Read-IbrRestoreJournal {
    <#
    .SYNOPSIS
        Reads the JSONL journal of a run folder. A damaged last line (interrupted write) is ignored.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder)
    $path = Join-Path $RunFolder $script:IbrJournalName
    $entries = [Collections.Generic.List[object]]::new()
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return $entries.ToArray() }
    foreach ($line in [IO.File]::ReadAllLines($path)) {
        if (-not $line.Trim()) { continue }
        try { $entries.Add((ConvertFrom-IbrJson -Json $line)) } catch { Write-IbrLog ('Journal line ignored (damaged): ' + $path) -Level WARN }
    }
    return $entries.ToArray()
}

function New-IbrJournalWriter {
    param([string]$RunFolder, [string]$RunId, [switch]$New)
    # Stops here, before a write, when the run changed after the tool wrote it.
    $seal = Open-IbrRunSeal -RunFolder $RunFolder -New:$New
    $existing = @(Read-IbrRestoreJournal -RunFolder $RunFolder)
    $last = 0
    foreach ($entry in $existing) { if ([int]$entry.seq -gt $last) { $last = [int]$entry.seq } }
    $path = Join-Path $RunFolder $script:IbrJournalName
    # A line cut by an interruption stays alone: the next entry starts on its own line and is not lost with it.
    if (Test-Path -LiteralPath $path -PathType Leaf) {
        $bytes = [IO.File]::ReadAllBytes($path)
        if ($bytes.Length -gt 0 -and $bytes[-1] -ne 10) { [IO.File]::AppendAllText($path, "`n") }
    }
    return [pscustomobject]@{ Path = $path; RunId = $RunId; Seq = $last; Seal = $seal }
}

function Add-IbrJournalEntry {
    param([psobject]$Writer, [hashtable]$Data)
    $Writer.Seq++
    $entry = [ordered]@{ seq = $Writer.Seq; timeUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [Globalization.CultureInfo]::InvariantCulture); runId = $Writer.RunId }
    foreach ($name in @('itemKey', 'typeKey', 'sourceId', 'displayName', 'endpoint', 'operation', 'status', 'targetId', 'reversibility', 'snapshotFile', 'refSeq', 'reconciles', 'httpStatus', 'createResult', 'assignmentKeys', 'contentPrefix', 'relationshipKeys', 'linkedIds', 'message')) {
        if ($Data.ContainsKey($name)) { $entry[$name] = $Data[$name] }
    }
    $line = ConvertTo-IbrJson -InputObject ([pscustomobject]$entry) -Compress
    $seal = $Writer.Seal
    if ($null -eq $seal) {
        [IO.File]::AppendAllText($Writer.Path, $line + "`n", [Text.UTF8Encoding]::new($false))
        return $Writer.Seq
    }
    $before = @($seal.Entries, $seal.Last)
    try { [IO.File]::AppendAllText($Writer.Path, (Protect-IbrSealedLine -Seal $seal -Line $line) + "`n", [Text.UTF8Encoding]::new($false)) }
    # The line is not in the journal: the next one follows the line before it.
    catch { $seal.Entries, $seal.Last = $before; throw }
    Save-IbrRunSeal -Seal $seal
    return $Writer.Seq
}

#endregion

#region Execution helpers

function Get-IbrMappedObject {
    <#
    .SYNOPSIS
        Copies a backup object and rewrites its references with the target ids. References that
        are not mapped yet (deferred, navigation) are left for the adapters.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Envelope, [Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][psobject]$Map)
    $object = Copy-IbrJsonValue $Envelope.object
    $spec = Get-IbrRestoreSpec -Type $Type
    $deferredPaths = if ($null -ne $spec) { @(Get-IbrObjectPropertyOrDefault $spec 'deferredReferencePaths' @()) } else { @() }
    foreach ($reference in @($Envelope.ibr.references)) {
        $path = [string]$reference.path
        if ($path.StartsWith('navigation:') -or $path.StartsWith('assignments[')) { continue }
        # Deferred references are written by the adapter after every object exists.
        if (@($deferredPaths | Where-Object { $path -eq $_ -or $path.StartsWith($_ + '[') -or $path.StartsWith($_ + '.') }).Count -gt 0) { continue }
        $targetId = Resolve-IbrMappedId -Map $Map -Kind ([string]$reference.kind) -Id ([string]$reference.id)
        if ($targetId) { [void](Set-IbrPathValue -InputObject $object -Path $path -Value $targetId) }
    }
    return $object
}

function Get-IbrMappedAssignment {
    # App: the object the assignments belong to; some settings depend on it.
    param([object[]]$Assignment, [psobject]$Map, [int[]]$Dropped = @(), [Collections.Generic.List[string]]$Limitations, [AllowNull()]$App = $null)
    $result = [Collections.Generic.List[object]]::new()
    $notManaged = $null -ne $App -and (Get-IbrPropertyText $App '@odata.type') -eq '#microsoft.graph.macOSLobApp' -and (Get-IbrPropertyText $App 'installAsManaged') -ne 'true'
    $index = -1
    foreach ($entry in @($Assignment)) {
        $index++
        if ($null -eq $entry -or $index -in $Dropped) { continue }
        $copy = Copy-IbrJsonValue $entry
        $groupId = Get-IbrPropertyText $copy 'target.groupId'
        if ($groupId) {
            $mapped = Resolve-IbrMappedId -Map $Map -Kind 'Group' -Id $groupId
            if (-not $mapped) { $Limitations.Add(('Assignment {0} skipped: its group is not mapped.' -f $index)); continue }
            [void](Set-IbrPathValue -InputObject $copy -Path 'target.groupId' -Value $mapped)
        }
        $filterId = Get-IbrPropertyText $copy 'target.deviceAndAppManagementAssignmentFilterId'
        if ($filterId -and $filterId -ne '00000000-0000-0000-0000-000000000000') {
            $mapped = Resolve-IbrMappedId -Map $Map -Kind 'AssignmentFilter' -Id $filterId
            if (-not $mapped) { $Limitations.Add(('Assignment {0} skipped: its assignment filter is not mapped.' -f $index)); continue }
            [void](Set-IbrPathValue -InputObject $copy -Path 'target.deviceAndAppManagementAssignmentFilterId' -Value $mapped)
        }
        # App assignment settings may name a VPN profile (device configuration): never send an unmapped id.
        $vpnId = Get-IbrPropertyText $copy 'settings.vpnConfigurationId'
        if ($vpnId -and $vpnId -ne '00000000-0000-0000-0000-000000000000') {
            $mapped = Resolve-IbrMappedId -Map $Map -Kind 'DeviceConfiguration' -Id $vpnId
            if (-not $mapped) { $Limitations.Add(('Assignment {0} skipped: the VPN profile of its settings is not mapped.' -f $index)); continue }
            [void](Set-IbrPathValue -InputObject $copy -Path 'settings.vpnConfigurationId' -Value $mapped)
        }
        # Intune refuses uninstallOnDeviceRemoval, even false, for a macOS app that is not installed as managed (HTTP 400).
        # Only that empty choice is left out: a true value is sent as it is, so that nothing is dropped silently.
        if ($notManaged -and (Get-IbrPropertyText $copy 'settings.uninstallOnDeviceRemoval') -ne 'true') {
            $settings = $copy.PSObject.Properties['settings']
            if ($null -ne $settings -and $null -ne $settings.Value) { $settings.Value.PSObject.Properties.Remove('uninstallOnDeviceRemoval') }
        }
        $result.Add($copy)
    }
    return $result.ToArray()
}

function Join-IbrAssignmentSet {
    param([object[]]$Current, [object[]]$Wanted, [string]$Mode)
    if ($Mode -eq 'Replace') { return @($Wanted) }
    $keys = [Collections.Generic.HashSet[string]]::new()
    $result = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($Current) + @($Wanted)) {
        if ($null -eq $entry) { continue }
        if ($keys.Add((Get-IbrAssignmentKey -Assignment $entry))) { $result.Add($entry) }
    }
    return $result.ToArray()
}

function Save-IbrSnapshot {
    param([string]$RunFolder, [int]$Seq, [psobject]$Type, [string]$TargetId, [string]$Endpoint, $State, [AllowNull()][psobject]$Seal)
    $folder = Join-Path $RunFolder $script:IbrSnapshotFolder
    [IO.Directory]::CreateDirectory($folder) | Out-Null
    $name = '{0:D4}-{1}-{2}.json' -f $Seq, $Type.key, (Get-IbrSafeFileName -Name $TargetId -MaxLength 80)
    $document = [pscustomobject][ordered]@{
        typeKey     = [string]$Type.key
        targetId    = $TargetId
        endpoint    = $Endpoint
        object      = if ($null -ne $State) { $State.Body } else { $null }
        assignments = if ($null -ne $State -and $null -ne $State.Assignments) { @($State.Assignments) } else { $null }
    }
    $relative = '{0}/{1}' -f $script:IbrSnapshotFolder, $name
    Remove-IbrSealedFile -Seal $Seal -Name $relative
    Save-IbrJsonFile -Path (Join-Path $folder $name) -InputObject $document -Confirm:$false
    Add-IbrSealedFile -Seal $Seal -Name $relative
    return $relative
}

function Remove-IbrMissingSecretProperty {
    <#
    .SYNOPSIS
        Removes from a write body the top-level secret properties that are empty because they
        were not exported, so a restore never sends null over a secret of the target.
        Indexed secrets (settings, OMA-URI) are dropped by the adapters.
    #>
    param($Body, $Envelope)
    foreach ($secret in @($Envelope.ibr.secretsNotExported)) {
        $path = ([string]$secret -replace ' \(.*$', '').Trim()
        if (-not $path -or $path.Contains('[')) { continue }
        $values = @(Get-IbrPathValue -InputObject $Body -Path $path)
        if ($values.Count -gt 0 -and ($null -eq $values[0].Value -or ($values[0].Value -is [string] -and -not $values[0].Value))) {
            Remove-IbrObjectProperty -InputObject $Body -Path @($path) -Confirm:$false
        }
    }
}

function Get-IbrDocumentedRestorePath {
    param([psobject]$Type, $Envelope)
    $paths = [Collections.Generic.List[string]]::new()
    foreach ($path in @(Get-IbrRestoreIgnorePath -Type $Type)) { $paths.Add($path) }
    foreach ($secret in @($Envelope.ibr.secretsNotExported)) { $paths.Add(([string]$secret -replace ' \(.*$', '')) }
    foreach ($child in @($Type.children)) { if ([bool](Get-IbrObjectPropertyOrDefault $child 'optional' $false)) { $paths.Add([string]$child.name) } }
    return $paths.ToArray()
}

function Get-IbrSecretComparison {
    <#
    .SYNOPSIS
        Target object to compare when the restore wrote OMA-URI values that Intune encrypts.
    .DESCRIPTION
        Intune encrypts such a value again and returns it hidden, with isEncrypted and
        secretReferenceValueId. For these settings only (listed by secretsIncluded, found by OMA-URI,
        and encrypted in the target), the three properties are taken from the expected object and
        the value is reported in Documented: never as Verified. Any other difference is still
        compared. The target object given is not changed.
        The same rule serves a value that the backup holds in clear and that Intune encrypted when
        it was restored: the target must say it is encrypted and return only a mask.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Envelope, [AllowNull()]$ExpectedObject, [AllowNull()]$ActualObject)
    $result = [pscustomobject]@{ Object = $ActualObject; Documented = [Collections.Generic.List[string]]::new() }
    if ($null -eq $ExpectedObject -or $null -eq $ActualObject) { return $result }
    $read = { param($Object) @(Get-IbrPathValue -InputObject $Object -Path 'omaSettings[]' | ForEach-Object Value) }
    $source = @(& $read $Envelope.object)
    $candidates = [ordered]@{}
    foreach ($secret in @(Get-IbrObjectPropertyOrDefault $Envelope.ibr 'secretsIncluded' @())) {
        if ([string]$secret -notmatch '^omaSettings\[(\d+)\]\.value' -or [int]$Matches[1] -ge $source.Count) { continue }
        $candidates[[string][int]$Matches[1]] = $false
    }
    for ($index = 0; $index -lt $source.Count; $index++) {
        if ($candidates.Contains([string]$index) -or (Get-IbrPropertyText -InputObject $source[$index] -Path 'isEncrypted') -eq 'True') { continue }
        $clear = Get-IbrPropertyText -InputObject $source[$index] -Path 'value'
        if ($clear -and $clear -notmatch '^\*+$') { $candidates[[string]$index] = $true }
    }
    foreach ($candidate in $candidates.GetEnumerator()) {
        $wasClear = [bool]$candidate.Value
        $omaUri = Get-IbrPropertyText -InputObject $source[[int]$candidate.Key] -Path 'omaUri'
        if (-not $omaUri) { continue }
        $expected = @((& $read $ExpectedObject) | Where-Object { (Get-IbrPropertyText -InputObject $_ -Path 'omaUri') -ceq $omaUri })
        $isTarget = { (Get-IbrPropertyText -InputObject $_ -Path 'omaUri') -ceq $omaUri -and (Get-IbrPropertyText -InputObject $_ -Path 'isEncrypted') -eq 'True' -and (-not $wasClear -or (Get-IbrPropertyText -InputObject $_ -Path 'value') -match '^\**$') }
        # The same OMA-URI twice: nothing says which value is which, so nothing is set aside.
        if ($expected.Count -ne 1 -or @((& $read $result.Object) | Where-Object $isTarget).Count -ne 1) { continue }
        if ([object]::ReferenceEquals($result.Object, $ActualObject)) { $result.Object = Copy-IbrJsonValue $ActualObject }
        $actual = @((& $read $result.Object) | Where-Object $isTarget)[0]
        foreach ($name in 'value', 'isEncrypted', 'secretReferenceValueId') {
            Remove-IbrObjectProperty -InputObject $actual -Path @($name) -Confirm:$false
            $property = $expected[0].PSObject.Properties[$name]
            if ($null -ne $property) { $actual | Add-Member -NotePropertyName $name -NotePropertyValue $property.Value }
        }
        $result.Documented.Add(('omaSettings {0}: value encrypted by Intune, not compared' -f $omaUri))
    }
    return $result
}

function Update-IbrPackageAppBody {
    # Create request of an app with its package. Win32: Intune gives its rules twice (rules, and the older detectionRules and
    # requirementRules), and gives null for what the app does not use. Each rule is sent once, null never.
    param([Parameter(Mandatory = $true)]$Body)
    if (@(Get-IbrObjectPropertyOrDefault $Body 'rules' @() | Where-Object { $null -ne $_ }).Count -gt 0) { foreach ($name in 'detectionRules', 'requirementRules') { $Body.PSObject.Properties.Remove($name) } }
    foreach ($property in @($Body.PSObject.Properties | Where-Object { $null -eq $_.Value })) { $Body.PSObject.Properties.Remove($property.Name) }
}

function Get-IbrRestoreDifference {
    <#
    .SYNOPSIS
        Differences between what the restore writes and a target object: server-managed paths,
        child ids and top-level properties added by the service are ignored.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Type, [AllowNull()]$ExpectedObject, [AllowNull()]$ActualObject, [Collections.Generic.List[string]]$Normalized)
    $ignore = @(Get-IbrRestoreIgnorePath -Type $Type) + @('assignments', '__ibrTypeKey')
    foreach ($child in @($Type.children)) { foreach ($generated in @('id', 'createdDateTime', 'lastModifiedDateTime')) { $ignore += ('{0}[].{1}' -f $child.name, $generated) } }
    if ([string]$Type.key -eq 'ReusableSetting' -and $null -ne $ExpectedObject -and $null -ne $ActualObject) {
        $ExpectedObject = Copy-IbrJsonValue $ExpectedObject
        if ((Set-IbrAddressGroupId -InputObject $ExpectedObject -CurrentObject $ActualObject) -and $null -ne $Normalized) { $Normalized.Add('settingInstance address group (id given by Intune)') }
    }
    if (@(Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $Type) 'unorderedLists' @()).Count -gt 0) {
        $ExpectedObject = Copy-IbrJsonValue $ExpectedObject; $ActualObject = Copy-IbrJsonValue $ActualObject
        Set-IbrListOrder -Type $Type -InputObject $ExpectedObject; Set-IbrListOrder -Type $Type -InputObject $ActualObject
    }
    # Service timestamps at any depth (expanded categories, apps...) are never written by the restore.
    return @(Compare-IbrObject -ReferenceObject $ExpectedObject -DifferenceObject $ActualObject -Type $Type -IgnorePath $ignore -Normalized $Normalized | Where-Object {
            $addedByService = $_.kind -eq 'Extra' -and $_.path -notmatch '[.\[]' -and ($null -eq $ExpectedObject -or $null -eq $ExpectedObject.PSObject.Properties[[string]$_.path])
            # Intune lists every system version it knows: one it added since the backup, and that is not the minimum (false), is no difference.
            $newSystem = $_.kind -eq 'Extra' -and $_.path -match '^minimumSupportedOperatingSystem\.(?<version>v\d+(_\d+)*)$' -and $ActualObject.minimumSupportedOperatingSystem.($Matches.version) -eq $false
            -not $addedByService -and -not $newSystem -and $_.path -notmatch '(^|\.)(createdDateTime|lastModifiedDateTime)$'
        })
}

function Test-IbrCollectionODataType {
    <#
    .SYNOPSIS
        True when the collection an object is read from fixes its Graph type: the last segment of
        the endpoint is the plural of the type name (iosManagedAppProtections for
        #microsoft.graph.iosManagedAppProtection). Graph then omits the root @odata.type of the
        item read; only that absence is equivalent, any other type difference stays.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowEmptyString()][string]$Endpoint, [AllowEmptyString()][string]$ODataType)
    if (-not $Endpoint -or $ODataType -notmatch '^#microsoft\.graph\.(?<name>[A-Za-z0-9]+)$') { return $false }
    $segment = ($Endpoint.TrimEnd('/') -split '/')[-1]
    return ($segment -ceq ($Matches['name'] + 's'))
}

function Test-IbrRestoredItem {
    <#
    .SYNOPSIS
        Post-restore validation of one item: reads the target object again and compares it with
        what was written. Top-level properties added by the service are ignored; documented
        limitations make the result Partial.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Type,
        [Parameter(Mandatory = $true)]$Envelope,
        [Parameter(Mandatory = $true)][string]$TargetId,
        [Parameter(Mandatory = $true)][string]$Endpoint,
        [AllowNull()]$ExpectedObject,
        [AllowNull()][object[]]$ExpectedAssignment,
        [string]$AssignmentMode = 'Merge',
        [AllowEmptyCollection()][string[]]$Limitation = @()
    )

    $state = Get-IbrTargetObjectState -Type $Type -EndpointPath $Endpoint -TargetId $TargetId
    if ($null -eq $state) { return (Get-IbrValidationStatus -ObjectFound $false) }
    $differences = @()
    $normalized = [Collections.Generic.List[string]]::new()
    $secrets = Get-IbrSecretComparison -Envelope $Envelope -ExpectedObject $ExpectedObject -ActualObject $state.Body
    if ($null -ne $ExpectedObject) { $differences = @(Get-IbrRestoreDifference -Type $Type -ExpectedObject $ExpectedObject -ActualObject $secrets.Object -Normalized $normalized) }
    # Root @odata.type omitted by Graph on an item read from the collection of that very type (app protection).
    $expectedType = if ($null -ne $ExpectedObject -and $ExpectedObject.PSObject.Properties['@odata.type']) { [string]$ExpectedObject.'@odata.type' } else { '' }
    $actualType = if ($null -ne $state.Body -and $state.Body.PSObject.Properties['@odata.type']) { [string]$state.Body.'@odata.type' } else { '' }
    if ($expectedType -and -not $actualType -and (Test-IbrCollectionODataType -Endpoint $Endpoint -ODataType $expectedType)) {
        $before = $differences.Count
        $differences = @($differences | Where-Object { -not ([string]$_.path -eq '@odata.type' -and [string]$_.kind -eq 'Missing') })
        if ($differences.Count -lt $before) { $normalized.Add('@odata.type') }
    }
    $result = Get-IbrValidationStatus -Difference $differences -DocumentedPath @(Get-IbrDocumentedRestorePath -Type $Type -Envelope $Envelope)
    $undocumented = [Collections.Generic.List[string]]::new([string[]]@($result.undocumented))
    if ($null -ne $ExpectedAssignment) {
        $assignmentDiff = Compare-IbrAssignmentSet -Expected $ExpectedAssignment -Actual @($state.Assignments)
        foreach ($key in @($assignmentDiff.missing)) { $undocumented.Add('assignment missing: ' + $key) }
        foreach ($change in @($assignmentDiff.changed)) { $undocumented.Add('assignment changed: ' + $change) }
        if ($AssignmentMode -eq 'Replace') { foreach ($key in @($assignmentDiff.extra)) { $undocumented.Add('assignment not expected: ' + $key) } }
    }
    $status = if ($undocumented.Count -gt 0) { 'Failed' } elseif ($result.documented.Count -gt 0 -or $secrets.Documented.Count -gt 0 -or $Limitation.Count -gt 0) { 'Partial' } else { 'Verified' }
    # Optional @odata.type annotations treated as equivalent are listed, never hidden.
    return [pscustomobject][ordered]@{ status = $status; documented = @(@($result.documented) + @($secrets.Documented)); undocumented = @($undocumented); normalized = @($normalized) }
}

function Test-IbrAssignmentOnlyFailure {
    <#
    .SYNOPSIS
        True when a post-restore validation failed only on assignments (missing ones, or ones
        not expected in Replace mode). Any property difference or read failure returns false.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowNull()]$Validation)
    if ($null -eq $Validation -or [string]$Validation.status -ne 'Failed') { return $false }
    $undocumented = @($Validation.undocumented | Where-Object { $null -ne $_ })
    if ($undocumented.Count -eq 0) { return $false }
    return (@($undocumented | Where-Object { [string]$_ -notmatch '^assignment (missing|not expected|changed): ' }).Count -eq 0)
}

function Get-IbrAssignmentReadDelay {
    <#
    .SYNOPSIS
        Waits between the post-restore reads of a type: the given default when -Override is set
        or the type has no catalog restore.assignmentReads, otherwise the catalog waits of the type
        (no type of the 0.3.0 catalog declares them).
    #>
    [CmdletBinding()]
    [OutputType([int[]])]
    param(
        [Parameter(Mandatory = $true)][psobject]$Type,
        [AllowEmptyCollection()][int[]]$Default = @(),
        [switch]$Override
    )
    if ($Override) { return [int[]]@($Default) }
    $spec = Get-IbrRestoreSpec -Type $Type
    $reads = if ($null -ne $spec) { Get-IbrObjectPropertyOrDefault $spec 'assignmentReads' $null } else { $null }
    if ($null -eq $reads) { return [int[]]@($Default) }
    return [int[]]@(@(Get-IbrObjectPropertyOrDefault $reads 'delaysSeconds' @()) | ForEach-Object { [int]$_ })
}

function Test-IbrRestoredItemWithRetry {
    <#
    .SYNOPSIS
        Post-restore validation that reads the target again while the only differences are
        assignments: Intune can show the assignments of an object some time after the assign
        action (device configurations, global-run6). Only reads are repeated, never a write;
        a property difference fails at once; the result stays Failed when the assignments
        still differ after the last read. Adds readAttempts to the validation.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][hashtable]$Validation,
        [AllowEmptyCollection()][int[]]$DelaySeconds = @(),
        [string]$Label = ''
    )
    $delays = @($DelaySeconds)
    $attempt = 1
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $read = [Diagnostics.Stopwatch]::StartNew()
    $result = Test-IbrRestoredItem @Validation
    $read.Stop()
    while ((Test-IbrAssignmentOnlyFailure -Validation $result) -and $attempt -le $delays.Count) {
        $wait = [int]$delays[$attempt - 1]
        Write-IbrLog ('Post-restore validation {0}: read {1} of {2} took {3:N1} s and found only assignment differences ({4}); next read in {5} s.' -f $Label, $attempt, ($delays.Count + 1), $read.Elapsed.TotalSeconds, @($result.undocumented).Count, $wait) -Level WARN
        if ($wait -gt 0) { Start-Sleep -Seconds $wait }
        $attempt++
        $read = [Diagnostics.Stopwatch]::StartNew()
        $result = Test-IbrRestoredItem @Validation
        $read.Stop()
    }
    $clock.Stop()
    if ($attempt -gt 1) {
        $level = if ([string]$result.status -eq 'Failed') { 'WARN' } else { 'INFO' }
        Write-IbrLog ('Post-restore validation {0}: read {1} of {2} took {3:N1} s; {4} after {1} read(s) in {5:N1} s.' -f $Label, $attempt, ($delays.Count + 1), $read.Elapsed.TotalSeconds, $result.status, $clock.Elapsed.TotalSeconds) -Level $level
    }
    $result | Add-Member -NotePropertyName readAttempts -NotePropertyValue $attempt -Force
    return $result
}

#endregion

#region Execution

function Assert-IbrRestorableItem {
    # Stops when an item to write is not a usable object of the backup (missing, failed check, address not of its type).
    param([Parameter(Mandatory = $true)][psobject]$PlanItem, [AllowNull()][psobject]$SourceItem)
    $label = '{0} {1}' -f $PlanItem.typeKey, $PlanItem.displayName
    if ($null -eq $SourceItem -or $null -eq $SourceItem.Type -or [string]$SourceItem.TypeKey -ne [string]$PlanItem.typeKey) { throw ('{0}: the object of the plan is not in the backup. Nothing was written.' -f $label) }
    if ($SourceItem.Problems.Count -gt 0) { throw ('{0}: the object does not pass the checks of the backup ({1}). Nothing was written.' -f $label, ($SourceItem.Problems -join ' ')) }
    Assert-IbrTypeEndpoint -Type $SourceItem.Type -Endpoint (Get-IbrPropertyText $SourceItem.Envelope 'ibr.endpoint')
    # An app with content is created with the package the plan shows, or not at all.
    if ([string]$PlanItem.action -eq 'Create' -and [string]$SourceItem.TypeKey -eq 'AppWithContent') {
        $package = Get-IbrRestorePackage -SourceItem $SourceItem
        if ($null -eq $package -or -not $PlanItem.PSObject.Properties['package']) { throw ('{0}: the app cannot be created without its package. Nothing was written.' -f $label) }
        if ([string]$PlanItem.package.sha256 -ne (Get-IbrPropertyText $package.Entry 'sha256') -or [string]$PlanItem.package.packageId -cne (Get-IbrPropertyText $package.Entry 'packageId')) { throw ('{0}: the package of the plan is not the one of the backup. Nothing was written.' -f $label) }
    }
}

function Find-IbrInterruptedCreate {
    # Objects of the target that can be the one whose creation was interrupted (GET only).
    param([Parameter(Mandatory = $true)][psobject]$Catalog, [Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)]$Object)
    $inventory = Get-IbrTargetInventory -Catalog $Catalog -Types @($Type)
    $value = Get-IbrMatchValue -InputObject $Object -MatchKey @($Type.matchKey)
    $found = @($inventory.Items[[string]$Type.key] | Where-Object { $value -and (Get-IbrMatchValue -InputObject $_ -MatchKey @($Type.matchKey)) -eq $value })
    # A name that differs by letter case or spaces is another object: adopted here, a rollback would delete it.
    if ($found.Count -eq 1 -and -not (Test-IbrExactName (Get-IbrObjectDisplayName $Object) (Get-IbrObjectDisplayName $found[0]))) { $found = @() }
    # A deleted object can still be listed: it is not the one whose creation was interrupted.
    return @($found | Where-Object { (Test-IbrListedObject -Type $Type -Object $_).state -ne 'Deleted' })
}

function Assert-IbrResumablePlan {
    <#
    .SYNOPSIS
        Checks of a saved plan before a resume, the same as for a new one: same target tenant,
        environment and backup, validation mode only on a Test tenant, and each object to write
        in the backup, with an action and a validated level that allow it. plan.json is not
        signed: what it says is checked again, never taken as an approval.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Plan, [Parameter(Mandatory = $true)][psobject]$Source, [Parameter(Mandatory = $true)][psobject]$Map, [Parameter(Mandatory = $true)][string]$TargetEnvironment)
    $stop = { param($Text) throw ('Resume refused: {0} Nothing was written.' -f $Text) }
    if ([string]$Plan.targetTenantId -ne [string]$Map.TargetTenantId) { & $stop 'the saved plan is for another target tenant.' }
    if ([string]$Plan.sourceTenantId -ne [string]$Source.Manifest.tenantId) { & $stop 'the saved plan and the backup have a different source tenant.' }
    if ([string]$Plan.backupCreatedUtc -ne [string]$Source.Manifest.createdUtc) { & $stop 'the backup is not the one the plan was built from.' }
    if ([string]$Plan.targetEnvironment -ne $TargetEnvironment) { & $stop ("the plan was built for a tenant profile with Environment={0}, the profile now says Environment={1}. Build a new plan." -f $Plan.targetEnvironment, $TargetEnvironment) }
    $validationMode = [bool](Get-IbrObjectPropertyOrDefault $Plan 'allowUnvalidatedTypes' $false)
    if ($validationMode -and $TargetEnvironment -ne 'Test') { & $stop 'validation mode is allowed only for a tenant profile with Environment=Test.' }
    $keys = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($item in @($Plan.items)) {
        $label = '{0} {1}' -f $item.typeKey, $item.displayName
        if (-not $keys.Add([string]$item.key)) { & $stop ('{0} is twice in the saved plan.' -f $label) }
        if ([string]$item.action -notin ($script:IbrWriteActions + @('Skip', 'Blocked'))) { & $stop ('{0}: the action {1} is not allowed.' -f $label, $item.action) }
        if ([string]$item.action -notin $script:IbrWriteActions) { continue }
        $sourceItem = @($Source.Items | Where-Object { $_.Key -eq $item.key }) | Select-Object -First 1
        Assert-IbrRestorableItem -PlanItem $item -SourceItem $sourceItem
        $needed = if ([string]$item.action -eq 'Assign') { 'AssignOnly' } else { [string]$item.action }
        if ($needed -notin @(Get-IbrAllowedAction -Type $sourceItem.Type)) { & $stop ('{0}: the action {1} is not allowed for this type.' -f $label, $item.action) }
        if ([string]$item.action -ne 'Create' -and [string]$item.targetId -notmatch '^[A-Za-z0-9_.\-]+$') { & $stop ('{0}: the saved plan has no usable target id for the action {1}.' -f $label, $item.action) }
        if ((Get-IbrRestoreLevel -SourceItem $sourceItem -Action ([string]$item.action)) -in $script:IbrUnvalidatedLevels -and -not $validationMode) { & $stop ('the restore of {0} has not been validated on a real tenant yet.' -f $item.typeKey) }
    }
}

function Get-IbrResumeCreateState {
    # What the journal proves about the creation of one object: None, Done, NotCreated or Unknown (same rules as the resume).
    param([object[]]$Journal = @(), [Parameter(Mandatory = $true)][string]$Key)
    $own = @($Journal | Where-Object { [string]$_.itemKey -eq $Key -and [string]$_.operation -eq 'CREATE' })
    $done = @($own | Where-Object { [string]$_.status -eq 'Succeeded' }) | Select-Object -Last 1
    if ($null -ne $done) { return [pscustomobject]@{ State = 'Done'; TargetId = [string]$done.targetId } }
    $started = @($own | Where-Object { [string]$_.status -eq 'Started' }) | Select-Object -Last 1
    if ($null -eq $started) { return [pscustomobject]@{ State = 'None'; TargetId = '' } }
    $linked = @($Journal | Where-Object { $_.PSObject.Properties['refSeq'] -and [string]$_.refSeq -eq [string]$started.seq })
    $reconciled = @($linked | Where-Object { [string]$_.operation -eq 'RECONCILE_CREATE' }) | Select-Object -Last 1
    if ($null -ne $reconciled -and [string]$reconciled.status -eq 'Created') { return [pscustomobject]@{ State = 'Done'; TargetId = [string]$reconciled.targetId } }
    $notCreated = ($null -ne $reconciled -and [string]$reconciled.status -eq 'NotCreated') -or
    @($linked | Where-Object { [string]$_.operation -eq 'CREATE' -and [string]$_.status -eq 'Failed' -and $_.PSObject.Properties['createResult'] -and [string]$_.createResult -eq 'NotCreated' }).Count -gt 0
    return [pscustomobject]@{ State = $(if ($notCreated) { 'NotCreated' } else { 'Unknown' }); TargetId = '' }
}

function Get-IbrResumePreview {
    <#
    .SYNOPSIS
        Dry run of a resume, GET only, for the command line and the window: checks the saved plan
        (Assert-IbrResumablePlan), keeps what the journal does not show as done, and gives the same
        preview, setting check and write patterns as a first restore. Returns Items (preview, an
        Unresolved creation is reported and never sent again), Writes (Allowed and Create, for
        Set-IbrGraphWritePolicy), Failed (items whose preview failed) and Fingerprint (two
        previews with the same one show the same changes).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Plan,
        [Parameter(Mandatory = $true)][psobject]$Source,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][psobject]$Map,
        [Parameter(Mandatory = $true)][string]$RunFolder,
        [Parameter(Mandatory = $true)][ValidateSet('Test', 'Production')][string]$TargetEnvironment
    )
    [void](Assert-IbrRunSeal -RunFolder $RunFolder)
    Assert-IbrResumablePlan -Plan $Plan -Source $Source -Map $Map -TargetEnvironment $TargetEnvironment
    $journal = @(Read-IbrRestoreJournal -RunFolder $RunFolder)
    $remaining = [Collections.Generic.List[object]]::new()
    $notRun = [Collections.Generic.List[object]]::new()
    $extra = [Collections.Generic.List[object]]::new()
    $relationships = [Collections.Generic.List[object]]::new()
    $stopped = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $toCreate = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $report = {
        param($Item, $Status, $Message)
        [void]$stopped.Add([string]$Item.key)
        $notRun.Add([pscustomobject][ordered]@{
                key = [string]$Item.key; typeKey = [string]$Item.typeKey; displayName = [string]$Item.displayName; action = [string]$Item.action; targetId = [string]$Item.targetId; status = $Status
                objectChanges = @(); assignmentsAdded = @(); assignmentsChanged = @(); assignmentsRemoved = @(); assignmentsKept = @(); writes = @(); limitations = @(); message = $Message
            })
    }
    foreach ($planItem in @($Plan.items | Where-Object { $_.action -in $script:IbrWriteActions } | Sort-Object order)) {
        if (@($planItem.dependsOn | Where-Object { $_ -and $stopped.Contains([string]$_) }).Count -gt 0) { & $report $planItem 'Skipped' 'An object it depends on cannot be restored.'; continue }
        $sourceItem = @($Source.Items | Where-Object { $_.Key -eq $planItem.key }) | Select-Object -First 1
        $type = $sourceItem.Type
        $succeeded = @($journal | Where-Object { [string]$_.itemKey -eq [string]$planItem.key -and [string]$_.status -eq 'Succeeded' } | ForEach-Object { [string]$_.operation })
        $item = $planItem.PSObject.Copy()
        $restorePackage = if ([string]$planItem.action -eq 'Create' -and 'CONTENT' -notin $succeeded) { Get-IbrRestorePackage -SourceItem $sourceItem } else { $null }
        if ($null -ne $restorePackage) {
            $opened = $null
            $problem = ''
            try { $opened = Open-IbrRestorePackage -Package $restorePackage; $restoreFile = @{ FileName = $opened.FileName; SizeEncrypted = [int64]$opened.Content.Length } } catch { $problem = $_.Exception.Message } finally { Close-IbrIntuneWin -Package $opened }
            if ($problem) { & $report $planItem 'Error' ('The package of the app cannot be used: ' + $problem); continue }
        }
        if ([string]$planItem.action -eq 'Create') {
            $state = Get-IbrResumeCreateState -Journal $journal -Key ([string]$planItem.key)
            $targetId = [string]$state.TargetId
            if ($state.State -eq 'Unknown') {
                $object = Get-IbrMappedObject -Envelope $sourceItem.Envelope -Type $type -Map $Map
                if ([string]$Plan.mode -eq 'Copy') {
                    $nameProperty = Get-IbrNameProperty $object
                    if ($object.PSObject.Properties[$nameProperty]) { $object.$nameProperty = [string]$object.$nameProperty + [string]$Plan.copySuffix }
                }
                $found = @(Find-IbrInterruptedCreate -Catalog $Catalog -Type $type -Object $object)
                if ($found.Count -ne 1) { & $report $planItem 'Unresolved' 'Its creation was interrupted and its outcome is unknown: it is not created again. Check the target, then record the outcome with Add-IbrCreateReconciliation.'; continue }
                $targetId = Get-IbrPropertyText $found[0] 'id'
            }
            if ($targetId) {
                # Created before the interruption: only what comes after the creation is left.
                if ([string]$Plan.mode -ne 'Copy') { Set-IbrCreatedInRun -Map $Map -Kind ([string]$type.referenceKind) -SourceId ([string]$planItem.sourceId) -TargetId $targetId -TargetName ([string]$planItem.displayName) -TargetType ([string]$type.key) -Confirm:$false }
                $item.action = 'Assign'
                $item.targetId = $targetId
            }
            else { [void]$toCreate.Add([string]$planItem.key) }
        }
        elseif ([string]$planItem.action -eq 'Update' -and 'UPDATE' -in $succeeded) { $item.action = 'Assign' }
        if ('ASSIGN' -in $succeeded) { $item.assign = $false }
        if ([string]$item.action -ne 'Assign' -or $item.assign) { $remaining.Add($item) }
        $root = '/{0}{1}/{2}' -f [string]$type.api, [string]$sourceItem.Envelope.ibr.endpoint, [string]$item.targetId
        # Created before the interruption without its content: what is left of it, the ids given by Intune aside.
        if ($null -ne $restorePackage -and [string]$item.action -ne 'Create') {
            # One app deleted by hand must not stop the preview of the others.
            try { $unfinished = Get-IbrUnfinishedContent -AppId ([string]$item.targetId) -ODataType (Get-IbrPropertyText $sourceItem.Envelope.object '@odata.type') @restoreFile }
            catch { [void]$remaining.Remove($item); & $report $planItem 'Error' ('The app created before the interruption cannot be read: ' + $_.Exception.Message); continue }
            foreach ($write in @(Get-IbrPackageWritePreview -AppPath $root -ODataType (Get-IbrPropertyText $sourceItem.Envelope.object '@odata.type') -Unfinished $unfinished)) { $extra.Add([pscustomobject]@{ Item = $item; Write = $write }) }
        }
        # Category links that the interruption left out: sent after the creation, they have no entry of their own in the journal.
        if ([string]$planItem.action -eq 'Create' -and [string]$item.action -eq 'Assign' -and [string]$type.adapter -eq 'Apps') {
            try {
                $object = Get-IbrMappedObject -Envelope $sourceItem.Envelope -Type $type -Map $Map
                $context = @{ EndpointPath = [string]$sourceItem.Envelope.ibr.endpoint; TargetId = [string]$item.targetId; Operation = 'Update' }
                foreach ($write in @(Invoke-IbrAdapterHook -Type $type -Hook 'PreviewWrites' -Arguments @($object, ('/{0}{1}' -f [string]$type.api, [string]$sourceItem.Envelope.ibr.endpoint), [string]$item.targetId, $type, $context) | Where-Object { $_ })) { $extra.Add([pscustomobject]@{ Item = $item; Write = [string]$write }) }
            }
            catch { [void]$remaining.Remove($item); & $report $planItem 'Error' ('The app created before the interruption cannot be read: ' + $_.Exception.Message); continue }
        }
        # Assignments that name an object still to be created: the preview cannot compare them yet, their write is announced.
        if ($item.assign -and [string]$item.action -ne 'Create' -and @($planItem.dependsOn | Where-Object { $_ -and $toCreate.Contains([string]$_) }).Count -gt 0) {
            $perAssignment = Get-IbrPerAssignmentPath -Type $type
            $extra.Add([pscustomobject]@{ Item = $item; Write = ('POST {0}/{1}' -f $root, $(if ($perAssignment) { $perAssignment } else { Get-IbrAssignSuffix -Type $type })) })
        }
        # App relationships of an object already created or updated (the preview below covers the others).
        if ([string]$planItem.action -in @('Create', 'Update') -and [string]$item.action -eq 'Assign' -and 'RELATIONSHIP' -notin $succeeded) { $relationships.Add([pscustomobject]@{ Item = $item; SourceItem = $sourceItem; Root = $root }) }
    }
    $left = $Plan.PSObject.Copy()
    $left.items = $remaining.ToArray()
    # Checked once every object created before the interruption is known.
    foreach ($entry in $relationships) {
        if ($stopped.Contains([string]$entry.Item.key)) { continue }
        try { $deferred = Get-IbrDeferredRequest -SourceItem $entry.SourceItem -Map $Map -Plan $left -TargetId ([string]$entry.Item.targetId) -Limitations ([Collections.Generic.List[string]]::new()) }
        catch {
            [void]$remaining.Remove($entry.Item)
            $left.items = $remaining.ToArray()
            & $report $entry.Item 'Error' ('The relationships of the app cannot be read: ' + $_.Exception.Message)
            continue
        }
        if ($null -ne $deferred) { $extra.Add([pscustomobject]@{ Item = $entry.Item; Write = ('POST {0}/{1}' -f $entry.Root, $deferred.Suffix) }) }
    }
    $items = [Collections.Generic.List[object]]::new()
    foreach ($entry in @(Get-IbrPlanChangePreview -Plan $left -Source $Source -Map $Map)) { $items.Add($entry) }
    $writes = Get-IbrPlanWritePattern -Plan $left -Source $Source -Preview $items.ToArray()
    $allowed = [Collections.Generic.List[string]]::new([string[]]@($writes.Allowed))
    foreach ($entry in $extra) {
        if ($stopped.Contains([string]$entry.Item.key)) { continue }
        $shown = @($items | Where-Object { $_.key -eq [string]$entry.Item.key }) | Select-Object -First 1
        if ($null -eq $shown) {
            & $report $entry.Item 'WillWrite' ''
            [void]$stopped.Remove([string]$entry.Item.key)
            $shown = $notRun[$notRun.Count - 1]
            $shown.writes = [Collections.Generic.List[string]]::new()
        }
        if ($shown.status -in @('Error', 'TargetMissing')) { continue }
        if ($entry.Write -notin @($shown.writes)) { $shown.writes.Add($entry.Write) }
        $shown.status = 'WillWrite'
        $allowed.Add('^' + ([regex]::Escape($entry.Write) -replace '<(version|file)>', '[A-Za-z0-9-]+') + '$')
    }
    foreach ($entry in $notRun) { $items.Add($entry) }
    # Same last check as a first restore: every Settings Catalog setting still to write is known by the target tenant.
    Assert-IbrSettingDefinition -Plan $left -Source $Source
    $text = ConvertTo-IbrJson -InputObject ([pscustomobject]@{ plan = $left; items = $items.ToArray(); writes = @($allowed) }) -Compress
    return [pscustomobject]@{
        Items       = $items.ToArray()
        Writes      = [pscustomobject]@{ Allowed = @($allowed | Select-Object -Unique); Create = $writes.Create }
        Failed      = @($items | Where-Object { $_.status -in @('Error', 'TargetMissing') })
        Fingerprint = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($text)))
    }
}

function Invoke-IbrRestorePlan {
    <#
    .SYNOPSIS
        Runs a restore plan against the connected target tenant. Every write is journaled
        (Started, then Succeeded or Failed); objects are read before an update or an assignment
        change (snapshot). -ResumeRunFolder continues an interrupted run: finished operations are
        not repeated and a create that was started but not confirmed is looked up first.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][psobject]$Plan,
        [Parameter(Mandatory = $true)][psobject]$Source,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][psobject]$Map,
        [Parameter(Mandatory = $true)][string]$RunRoot,
        [string]$ResumeRunFolder = '',
        [switch]$SkipValidation,
        # Waits between the post-restore reads while only assignments differ (one more read per value); default of the types
        # without catalog restore.assignmentReads; given here, it applies to every type.
        [ValidateRange(0, 300)][int[]]$AssignmentVerifyDelaySeconds = @(5, 10, 15, 30, 60),
        # Called after each block of a package sent: display name, bytes sent, bytes in all.
        [AllowNull()][scriptblock]$PackageProgress,
        [datetime]$Timestamp = [datetime]::UtcNow
    )

    if ($Plan.targetTenantId -ne $Map.TargetTenantId) { throw 'The plan and the map are for different target tenants.' }
    # A value given here applies to every type; otherwise a type's catalog restore.assignmentReads, then the default.
    $delayOverride = $PSBoundParameters.ContainsKey('AssignmentVerifyDelaySeconds')
    $resume = [bool]$ResumeRunFolder
    if ($resume) {
        $runFolder = (Resolve-Path -LiteralPath $ResumeRunFolder -ErrorAction Stop).ProviderPath
        [void](Assert-IbrRunSeal -RunFolder $runFolder)
        $savedPlan = Read-IbrJsonFile -Path (Join-Path $runFolder $script:IbrPlanName)
        if ([string]$savedPlan.targetTenantId -ne [string]$Plan.targetTenantId) { throw 'The run folder belongs to another target tenant.' }
        $runId = Split-Path -Path $runFolder -Leaf
    }
    else {
        $runId = New-IbrRunId -Timestamp $Timestamp
        $runFolder = Join-Path (Join-Path $RunRoot (Get-IbrSafeFileName -Name $Plan.targetTenantId -MaxLength 120)) $runId
    }
    # Before anything is written, whatever the plan or the saved plan says: each object to write is in the backup,
    # passed its checks (file hash, manifest) and names an address of its type.
    foreach ($planItem in @($Plan.items | Where-Object { $_.action -in $script:IbrWriteActions })) {
        $sourceItem = @($Source.Items | Where-Object { $_.Key -eq $planItem.key }) | Select-Object -First 1
        Assert-IbrRestorableItem -PlanItem $planItem -SourceItem $sourceItem
    }
    if (-not $PSCmdlet.ShouldProcess($Plan.targetTenantId, ("Restore {0} object(s)" -f @($Plan.items | Where-Object { $_.action -in $script:IbrWriteActions }).Count))) { return $null }
    [IO.Directory]::CreateDirectory($runFolder) | Out-Null
    if (-not $resume) { Save-IbrJsonFile -Path (Join-Path $runFolder $script:IbrPlanName) -InputObject $Plan -Confirm:$false }
    $journalPath = Join-Path $runFolder $script:IbrJournalName
    if (-not (Test-Path -LiteralPath $journalPath -PathType Leaf)) { [IO.File]::WriteAllText($journalPath, '', [Text.UTF8Encoding]::new($false)) }
    $writer = New-IbrJournalWriter -RunFolder $runFolder -RunId $runId -New:(-not $resume)
    $previous = @(Read-IbrRestoreJournal -RunFolder $runFolder)
    Write-IbrLog ("Restore {0} started. Target={1}; Mode={2}; Resume={3}; Folder={4}" -f $runId, $Plan.targetTenantId, $Plan.mode, $resume, $runFolder)

    $sourceByKey = @{}
    foreach ($item in $Source.Items) { $sourceByKey[$item.Key] = $item }
    $results = [ordered]@{}
    $mapId = { param($Kind, $Id) Resolve-IbrMappedId -Map $Map -Kind $Kind -Id $Id }.GetNewClosure()

    foreach ($planItem in @($Plan.items | Sort-Object order)) {
        $result = [pscustomobject][ordered]@{
            key = $planItem.key; typeKey = $planItem.typeKey; sourceId = $planItem.sourceId; displayName = $planItem.displayName
            action = $planItem.action; status = 'NotRun'; targetId = [string]$planItem.targetId; operations = [Collections.Generic.List[string]]::new()
            limitations = [Collections.Generic.List[string]]::new([string[]]@($planItem.limitations)); notes = @($planItem.notes); reasons = @($planItem.reasons); error = ''
            validation = $null; expectedObject = $null; expectedAssignments = $null; endpoint = ''
        }
        $results[$planItem.key] = $result
        if ($planItem.action -notin $script:IbrWriteActions) { $result.status = $planItem.action; continue }
        $failedDependency = @($planItem.dependsOn | Where-Object { $results.Contains($_) -and $results[$_].status -ne 'Succeeded' })
        if ($failedDependency.Count -gt 0) { $result.status = 'Skipped'; $result.error = 'A dependency was not restored: ' + ($failedDependency -join ', '); continue }

        $sourceItem = $sourceByKey[$planItem.key]
        $type = $sourceItem.Type
        $envelope = $sourceItem.Envelope
        $endpoint = [string]$envelope.ibr.endpoint
        $result.endpoint = $endpoint
        $done = @{}
        foreach ($entry in @($previous | Where-Object { $_.itemKey -eq $planItem.key })) { $done[[string]$entry.operation + '|' + [string]$entry.status] = $entry }
        $common = @{ itemKey = $planItem.key; typeKey = $planItem.typeKey; sourceId = $planItem.sourceId; displayName = $planItem.displayName; endpoint = $endpoint }
        $context = @{ MapId = $mapId; Limitations = $result.limitations; Object = $null; CurrentObject = $null; EndpointPath = $endpoint; TargetId = ''; Operation = ''; Secrets = $sourceItem.Secrets }
        $operation = ''; $createStartSeq = 0; $createWritesBefore = -1; $provenNotCreated = $false; $startedSeq = ''
        $snapshotState = $null
        $snapshotFile = ''
        $package = $null
        try {
            $object = Get-IbrMappedObject -Envelope $envelope -Type $type -Map $Map
            if ($Plan.mode -eq 'Copy') {
                $nameProperty = Get-IbrNameProperty $object
                if ($object.PSObject.Properties[$nameProperty]) { $object.$nameProperty = [string]$object.$nameProperty + [string]$Plan.copySuffix }
            }
            $context.Object = $object

            if ($planItem.action -eq 'Create') {
                # The package is checked again and kept open before anything is created: no app is left without its content for a package problem.
                $restorePackage = Get-IbrRestorePackage -SourceItem $sourceItem
                if ($null -ne $restorePackage -and -not $done.ContainsKey('CONTENT|Succeeded')) { $package = Open-IbrRestorePackage -Package $restorePackage }
                # Intune refuses useDeviceContext, even false, for an MSI that is not a dual-mode one (HTTP 400 on its content file):
                # it is neither sent nor expected.
                if ($null -ne $restorePackage -and (Get-IbrPropertyText $object '@odata.type') -eq '#microsoft.graph.windowsMobileMSI' -and -not (Test-IbrDualModeManifest -Manifest (Get-IbrPropertyText $restorePackage.Entry 'manifest'))) { $object.PSObject.Properties.Remove('useDeviceContext') }
                $operation = 'CREATE'
                $targetId = ''
                $createStartSeq = 0
                if ($done.ContainsKey('CREATE|Succeeded')) { $targetId = [string]$done['CREATE|Succeeded'].targetId; $result.operations.Add('CREATE (done before resume)') }
                elseif ($done.ContainsKey('CREATE|Started')) {
                    # Outcome of the interrupted creation: a reconciliation decides, then a failure that proves nothing was created.
                    $startedSeq = [string]$done['CREATE|Started'].seq
                    $linked = @($previous | Where-Object { $_.PSObject.Properties['refSeq'] -and [string]$_.refSeq -eq $startedSeq })
                    $reconciled = @($linked | Where-Object { [string]$_.operation -eq 'RECONCILE_CREATE' }) | Select-Object -Last 1
                    $provenNotCreated = $false
                    if ($null -ne $reconciled -and [string]$reconciled.status -eq 'Created') {
                        $targetId = [string]$reconciled.targetId
                        [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CREATE'; status = 'Succeeded'; targetId = $targetId; reversibility = 'ReversibleWithConfirmation'; refSeq = [int]$startedSeq; message = ('Reconciled before the resume (journal seq {0}).' -f $reconciled.seq) }))
                        $result.operations.Add('CREATE (reconciled before resume)')
                    }
                    elseif ($null -ne $reconciled -and [string]$reconciled.status -eq 'NotCreated') { $provenNotCreated = $true }
                    elseif (@($linked | Where-Object { [string]$_.operation -eq 'CREATE' -and [string]$_.status -eq 'Failed' -and $_.PSObject.Properties['createResult'] -and [string]$_.createResult -eq 'NotCreated' }).Count -gt 0) { $provenNotCreated = $true }
                }
                if (-not $targetId -and $done.ContainsKey('CREATE|Started') -and -not $done.ContainsKey('CREATE|Succeeded') -and -not $provenNotCreated) {
                    $found = @(Find-IbrInterruptedCreate -Catalog $Catalog -Type $type -Object $object)
                    if ($found.Count -eq 1) {
                        $targetId = Get-IbrPropertyText $found[0] 'id'
                        [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CREATE'; status = 'Succeeded'; targetId = $targetId; reversibility = 'ReversibleWithConfirmation'; refSeq = [int]$done['CREATE|Started'].seq; message = 'Found in the target on resume (created before the interruption).' }))
                        $result.operations.Add('CREATE (found on resume)')
                    }
                    elseif ($found.Count -gt 1) { throw 'Resume: several target objects match the object whose creation was interrupted. Check the target manually.' }
                    else {
                        # Intune lists lag behind a creation: absent from the list does not prove it was not created.
                        throw ('Resume: the creation journal seq {0} was sent and its outcome is unknown; the object is not in the target list, which can lag behind a creation. It is not created again: check the target, then record the outcome with Add-IbrCreateReconciliation.' -f $startedSeq)
                    }
                }
                if (-not $targetId) {
                    $context.Operation = 'Create'
                    [void](Invoke-IbrAdapterHook -Type $type -Hook 'BeforeWrite' -Arguments @($object, $envelope, $type, $context))
                    $body = ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Create -EndpointPath $endpoint
                    Remove-IbrMissingSecretProperty -Body $body -Envelope $envelope
                    if ($null -ne $package) { Update-IbrPackageAppBody -Body $body }
                    $createWritesBefore = Get-IbrGraphWriteAnswerCount
                    $seq = Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CREATE'; status = 'Started'; reversibility = 'ReversibleWithConfirmation' })
                    $createStartSeq = $seq
                    $created = New-IbrTargetObject -Type $type -Body $body -Envelope $envelope -EndpointPath $endpoint -Context $context -Confirm:$false
                    $targetId = Get-IbrPropertyText $created 'id'
                    [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CREATE'; status = 'Succeeded'; targetId = $targetId; reversibility = 'ReversibleWithConfirmation'; refSeq = $seq } + $(if ($context['LinkedIds'] -and $context.LinkedIds.Count) { @{ linkedIds = [string[]]$context.LinkedIds.ToArray() } } else { @{} })))
                    $createStartSeq = 0
                    $result.operations.Add('CREATE')
                }
                else {
                    # Created before the resume (journal, reconciliation or found in the target): the expected object is
                    # prepared as for the creation (adapter BeforeWrite, nothing sent), so the validation compares what was sent.
                    $context.Operation = 'Create'
                    [void](Invoke-IbrAdapterHook -Type $type -Hook 'BeforeWrite' -Arguments @($object, $envelope, $type, $context))
                    if ([string]$type.adapter -eq 'Apps') {
                        # Category links that the interruption left out: the ones already there are read first and not sent again.
                        $operation = 'AFTER_CREATE'
                        $result.targetId = $targetId
                        $context.TargetId = $targetId
                        $context.Operation = 'Update'
                        [void](Invoke-IbrAdapterHook -Type $type -Hook 'AfterWrite' -Arguments @($object, $envelope, $type, $context))
                        $context.Operation = 'Create'
                        $operation = 'CREATE'
                    }
                }
                $result.targetId = $targetId
                if ($Plan.mode -ne 'Copy') { Set-IbrCreatedInRun -Map $Map -Kind ([string]$type.referenceKind) -SourceId $planItem.sourceId -TargetId $targetId -TargetName (Get-IbrObjectDisplayName $object) -TargetType ([string]$type.key) -Confirm:$false }
                $result.expectedObject = $object
                if ($null -ne $package) {
                    $operation = 'CONTENT'
                    $seq = Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CONTENT'; status = 'Started'; targetId = $targetId; reversibility = 'NotApplicable'; contentPrefix = (Get-IbrPackagePrefix -Package $package) })
                    # Contents that the interrupted runs sent to this app.
                    $sent = @($previous | Where-Object { $_.itemKey -eq $planItem.key -and [string]$_.operation -eq 'CONTENT' -and [string](Get-IbrObjectPropertyOrDefault $_ 'targetId' '') -eq $targetId } | ForEach-Object { [string](Get-IbrObjectPropertyOrDefault $_ 'contentPrefix' '') } | Where-Object { $_ })
                    $progress = if ($null -ne $PackageProgress) { $name = [string]$planItem.displayName; { param($Sent, $Total) & $PackageProgress $name $Sent $Total }.GetNewClosure() } else { $null }
                    $content = Publish-IbrAppContent -AppId $targetId -ODataType (Get-IbrPropertyText $envelope.object '@odata.type') -Package $package -Label ([string]$planItem.displayName) -Resume:('CREATE' -notin @($result.operations)) -KnownPrefix $sent -Progress $progress -Confirm:$false
                    if (-not $content.Verified) { $result.limitations.Add('The content published in Intune could not be read again: check that the app installs.') }
                    [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CONTENT'; status = 'Succeeded'; targetId = $targetId; reversibility = 'NotApplicable'; refSeq = $seq; message = ('Content version {0}.' -f $content.ContentVersion) }))
                    $result.operations.Add($(if ($content.Reused) { 'CONTENT (sent before resume)' } else { 'CONTENT' }))
                }
                elseif ($done.ContainsKey('CONTENT|Succeeded')) { $result.operations.Add('CONTENT (done before resume)') }
            }
            elseif ($planItem.action -eq 'Update') {
                $operation = 'UPDATE'
                $targetId = [string]$planItem.targetId
                $context.TargetId = $targetId
                if ($done.ContainsKey('UPDATE|Succeeded')) { $result.operations.Add('UPDATE (done before resume)') }
                else {
                    $snapshotState = Get-IbrTargetObjectState -Type $type -EndpointPath $endpoint -TargetId $targetId
                    if ($null -eq $snapshotState) { throw 'The target object no longer exists.' }
                    $protected = Get-IbrProtectedTargetReason -Type $type -SourceObject $envelope.object -TargetObject $snapshotState.Body
                    if ($protected) { throw $protected }
                    $context.Operation = 'Update'
                    $context.CurrentObject = $snapshotState.Body
                    [void](Invoke-IbrAdapterHook -Type $type -Hook 'BeforeWrite' -Arguments @($object, $envelope, $type, $context))
                    foreach ($message in @(Resolve-IbrCreateOnlyDifference -Type $type -Object $object -CurrentObject $snapshotState.Body)) { if (-not $result.limitations.Contains($message)) { $result.limitations.Add($message) } }
                    if (@(Get-IbrRestoreDifference -Type $type -ExpectedObject $object -ActualObject $snapshotState.Body).Count -eq 0) {
                        $result.operations.Add('UPDATE (already up to date)')
                        $result.expectedObject = $object
                    }
                }
                if (-not $done.ContainsKey('UPDATE|Succeeded') -and @($result.operations | Where-Object { $_ -like 'UPDATE*' }).Count -eq 0) {
                    $snapshotFile = Save-IbrSnapshot -Seal $writer.Seal -RunFolder $runFolder -Seq ($writer.Seq + 1) -Type $type -TargetId $targetId -Endpoint $endpoint -State $snapshotState
                    $body = ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Update -EndpointPath $endpoint
                    Remove-IbrMissingSecretProperty -Body $body -Envelope $envelope
                    $seq = Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'UPDATE'; status = 'Started'; targetId = $targetId; reversibility = 'Reversible'; snapshotFile = $snapshotFile })
                    Update-IbrTargetObject -Type $type -Body $body -Envelope $envelope -EndpointPath $endpoint -TargetId $targetId -Context $context -Confirm:$false
                    [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'UPDATE'; status = 'Succeeded'; targetId = $targetId; reversibility = 'Reversible'; snapshotFile = $snapshotFile; refSeq = $seq }))
                    $result.operations.Add('UPDATE')
                }
                $result.expectedObject = $object
            }
            else {
                $targetId = [string]$planItem.targetId
            }

            if ($planItem.assign) {
                $operation = 'ASSIGN'
                $wanted = @(Get-IbrMappedAssignment -Assignment @($sourceItem.Assignments) -Map $Map -Dropped @($planItem.droppedAssignments) -Limitations $result.limitations -App $sourceItem.Envelope.object)
                if ($done.ContainsKey('ASSIGN|Succeeded')) {
                    $result.operations.Add('ASSIGN (done before resume)')
                    $result.expectedAssignments = $wanted
                    if ([string]$Plan.assignmentMode -ne 'Replace') {
                        # The assignments kept by Merge are read again, so that a resumed run reports them as the first one did.
                        $resumedState = Get-IbrTargetObjectState -Type $type -EndpointPath $endpoint -TargetId $targetId
                        if ($null -eq $resumedState) { throw 'The target object no longer exists.' }
                        $resumedCurrent = @($resumedState.Assignments | Where-Object { $null -ne $_ })
                        $result.expectedAssignments = @(Join-IbrAssignmentSet -Current $resumedCurrent -Wanted $wanted -Mode 'Merge')
                        foreach ($change in @(Get-IbrAssignmentChange -Expected $wanted -Actual $resumedCurrent)) { $result.limitations.Add((Get-IbrKeptAssignmentMessage -Change $change)) }
                    }
                }
                else {
                    $current = @()
                    if ($planItem.action -ne 'Create' -or $done.ContainsKey('CREATE|Succeeded')) {
                        if ($null -eq $snapshotState -or $planItem.action -eq 'Update') { $snapshotState = Get-IbrTargetObjectState -Type $type -EndpointPath $endpoint -TargetId $targetId }
                        if ($null -eq $snapshotState) { throw 'The target object no longer exists.' }
                        $protected = if ($planItem.action -ne 'Create') { Get-IbrProtectedTargetReason -Type $type -SourceObject $envelope.object -TargetObject $snapshotState.Body } else { '' }
                        if ($protected) { throw $protected }
                        $current = @($snapshotState.Assignments | Where-Object { $null -ne $_ })
                    }
                    $final = @(Join-IbrAssignmentSet -Current $current -Wanted $wanted -Mode ([string]$Plan.assignmentMode))
                    $result.expectedAssignments = $final
                    $currentKeys = @($current | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ } | Sort-Object -Unique)
                    $finalKeys = @($final | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ } | Sort-Object -Unique)
                    $changes = @(Get-IbrAssignmentChange -Expected $wanted -Actual $current)
                    $applied = @(if ([string]$Plan.assignmentMode -eq 'Replace' -and -not (Get-IbrPerAssignmentPath -Type $type)) { $changes })
                    if ($applied.Count -eq 0) { foreach ($change in $changes) { $result.limitations.Add((Get-IbrKeptAssignmentMessage -Change $change -Mode ([string]$Plan.assignmentMode))) } }
                    if ($changes.Count -gt 0 -and $applied.Count -eq 0) { $result.expectedAssignments = @(Join-IbrAssignmentSet -Current $current -Wanted $final -Mode 'Merge' | Where-Object { (Get-IbrAssignmentKey -Assignment $_) -in $finalKeys }) }
                    if ($applied.Count -eq 0 -and ($currentKeys -join ';') -eq ($finalKeys -join ';')) { $result.operations.Add('ASSIGN (already up to date)') }
                    else {
                        $assignSnapshot = Save-IbrSnapshot -Seal $writer.Seal -RunFolder $runFolder -Seq ($writer.Seq + 1) -Type $type -TargetId $targetId -Endpoint $endpoint -State $snapshotState
                        $assignData = $common + @{ operation = 'ASSIGN'; status = 'Started'; targetId = $targetId; reversibility = 'Reversible'; snapshotFile = $assignSnapshot }
                        # Written before the requests: the rollback of the creation removes these assignments and no other one.
                        if (Test-IbrUnassignBeforeDelete -Type $type) { $assignData.assignmentKeys = [string[]]@($finalKeys | Where-Object { $_ -notin $currentKeys }) }
                        $seq = Add-IbrJournalEntry -Writer $writer -Data $assignData
                        Set-IbrTargetAssignment -Type $type -EndpointPath $endpoint -TargetId $targetId -Assignment $final -CurrentAssignment $current -KeyOf { param($a) Get-IbrAssignmentKey -Assignment $a } -Confirm:$false
                        [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'ASSIGN'; status = 'Succeeded'; targetId = $targetId; reversibility = 'Reversible'; snapshotFile = $assignSnapshot; refSeq = $seq }))
                        $result.operations.Add('ASSIGN')
                    }
                }
            }
            $result.status = 'Succeeded'
        }
        catch {
            $result.status = 'Failed'
            $result.error = $_.Exception.Message
            $failure = $common + @{ operation = $(if ($operation) { $operation } else { 'PREPARE' }); status = 'Failed'; targetId = [string]$result.targetId; message = $_.Exception.Message }
            $createdId = if ($_.Exception.Data.Contains('IbrCreatedTargetId')) { [string]$_.Exception.Data['IbrCreatedTargetId'] } else { '' }
            if ($operation -eq 'CREATE' -and $createStartSeq -gt 0 -and $createdId) {
                # The object was created, then a later write of the creation failed: the creation is recorded as done
                # (its rollback deletes the object), the failure as AFTER_CREATE on that object.
                $createdSeq = Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CREATE'; status = 'Succeeded'; targetId = $createdId; reversibility = 'ReversibleWithConfirmation'; refSeq = $createStartSeq; message = 'Created; a later write of the creation failed (next entry).' } + $(if ($context['LinkedIds'] -and $context.LinkedIds.Count) { @{ linkedIds = [string[]]$context.LinkedIds.ToArray() } } else { @{} }))
                $result.targetId = $createdId
                if ($Plan.mode -ne 'Copy' -and $null -ne $context.Object) { Set-IbrCreatedInRun -Map $Map -Kind ([string]$type.referenceKind) -SourceId $planItem.sourceId -TargetId $createdId -TargetName (Get-IbrObjectDisplayName $context.Object) -TargetType ([string]$type.key) -Confirm:$false }
                $failure.operation = 'AFTER_CREATE'
                $failure.targetId = $createdId
                $failure.refSeq = $createdSeq
                $failure.httpStatus = [int](Get-IbrGraphErrorStatus -ErrorRecord $_)
            }
            elseif ($operation -eq 'CREATE' -and $createStartSeq -gt 0) {
                # A creation was sent and failed: record what the error proves (journal match, resume).
                $failure.refSeq = $createStartSeq
                $failure.httpStatus = [int](Get-IbrGraphErrorStatus -ErrorRecord $_)
                $failure.createResult = $(if (Test-IbrGraphCreateNotDone -ErrorRecord $_ -WritesAnsweredBefore $createWritesBefore) { 'NotCreated' } else { 'Unknown' })
            }
            [void](Add-IbrJournalEntry -Writer $writer -Data $failure)
            Write-IbrLog ("[{0}] {1} failed: {2}" -f $planItem.typeKey, $planItem.displayName, $_.Exception.Message) -Level ERROR
        }
        finally { Close-IbrIntuneWin -Package $package }
    }

    # Deferred operations (app relationships) once every object exists.
    $written = @($results.Values | Where-Object { $_.status -eq 'Succeeded' -and $_.action -in @('Create', 'Update') } | ForEach-Object { $sourceByKey[$_.key] })
    foreach ($result in @($results.Values | Where-Object { $_.status -eq 'Succeeded' -and $_.action -in @('Create', 'Update') })) {
        $sourceItem = $sourceByKey[$result.key]
        $alreadyDone = @($previous | Where-Object { $_.itemKey -eq $result.key -and $_.operation -eq 'RELATIONSHIP' -and $_.status -eq 'Succeeded' }).Count -gt 0
        if ($alreadyDone) { continue }
        $common = @{ itemKey = $result.key; typeKey = $result.typeKey; sourceId = $result.sourceId; displayName = $result.displayName; endpoint = $result.endpoint }
        # Same check as the preview: nothing is sent when the target already has the relationships.
        try { $deferred = Get-IbrDeferredRequest -SourceItem $sourceItem -Map $Map -TargetId ([string]$result.targetId) -Limitations $result.limitations -Written $written -New:('CREATE' -in @($result.operations)) }
        catch { $result.limitations.Add('Relationships not restored: ' + $_.Exception.Message); continue }
        if ($null -eq $deferred) { continue }
        $seq = Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'RELATIONSHIP'; status = 'Started'; targetId = $result.targetId; reversibility = 'ManualOnly'; relationshipKeys = [string[]]@($deferred.Keys) })
        try {
            [void](Invoke-IbrGraphRequest -Method POST -Uri (Get-IbrItemUri -EndpointPath ([string]$result.endpoint) -Id ([string]$result.targetId) -Suffix ([string]$deferred.Suffix)) -Api ([string]$sourceItem.Type.api) -Body $deferred.Body -Step ('Relationships {0} {1}' -f $result.typeKey, $result.targetId))
            [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'RELATIONSHIP'; status = 'Succeeded'; targetId = $result.targetId; reversibility = 'ManualOnly'; refSeq = $seq }))
            $result.operations.Add('RELATIONSHIP')
        }
        catch {
            [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'RELATIONSHIP'; status = 'Failed'; targetId = $result.targetId; message = $_.Exception.Message }))
            $result.limitations.Add('Relationships not restored: ' + $_.Exception.Message)
        }
    }

    if (-not $SkipValidation) {
        foreach ($result in @($results.Values | Where-Object { $_.status -eq 'Succeeded' })) {
            $sourceItem = $sourceByKey[$result.key]
            try {
                $check = @{ Type = $sourceItem.Type; Envelope = $sourceItem.Envelope; TargetId = $result.targetId; Endpoint = $result.endpoint; ExpectedObject = $result.expectedObject; ExpectedAssignment = $result.expectedAssignments; AssignmentMode = [string]$Plan.assignmentMode; Limitation = @($result.limitations) }
                # Assignments are read again only when they are compared (an assignment write was planned).
                $delays = if ($null -ne $result.expectedAssignments) { @(Get-IbrAssignmentReadDelay -Type $sourceItem.Type -Default $AssignmentVerifyDelaySeconds -Override:$delayOverride) } else { @() }
                $result.validation = Test-IbrRestoredItemWithRetry -Validation $check -DelaySeconds $delays -Label ('{0} "{1}"' -f $result.typeKey, $result.displayName)
            }
            catch { $result.validation = [pscustomobject][ordered]@{ status = 'Failed'; documented = @(); undocumented = @('Validation read failed: ' + $_.Exception.Message) } }
        }
    }

    Remove-IbrSealedFile -Seal $writer.Seal -Name $script:IbrReportName, $script:IbrRunMappingName
    $report = Save-IbrRestoreReport -RunFolder $runFolder -RunId $runId -Plan $Plan -Result @($results.Values) -Resumed $resume
    Add-IbrSealedFile -Seal $writer.Seal -Name $script:IbrReportName
    Export-IbrReferenceMap -Map $Map -Path (Join-Path $runFolder $script:IbrRunMappingName) -Confirm:$false
    Add-IbrSealedFile -Seal $writer.Seal -Name $script:IbrRunMappingName
    Write-IbrLog ("Restore {0} finished. Status={1}; Succeeded={2}; Failed={3}; Folder={4}" -f $runId, $report.status, $report.counts.Succeeded, $report.counts.Failed, $runFolder)
    return [pscustomobject]@{ RunId = $runId; RunFolder = $runFolder; Status = $report.status; Report = $report; Items = @($results.Values) }
}

#endregion

#region Report

function ConvertTo-IbrHtmlText {
    param([AllowNull()][string]$Text)
    return [Net.WebUtility]::HtmlEncode([string]$Text)
}

function Save-IbrRestoreReport {
    param([string]$RunFolder, [string]$RunId, [psobject]$Plan, [object[]]$Result, [bool]$Resumed)
    $counts = [ordered]@{}
    foreach ($status in @('Succeeded', 'Failed', 'Skipped', 'Skip', 'Blocked')) { $counts[$status] = @($Result | Where-Object { $_.status -eq $status }).Count }
    $validation = [ordered]@{}
    foreach ($status in @('Verified', 'Partial', 'Failed')) { $validation[$status] = @($Result | Where-Object { $null -ne $_.validation -and $_.validation.status -eq $status }).Count }
    $status = if ($counts.Failed -gt 0 -or $validation.Failed -gt 0) { 'CompletedWithErrors' } elseif ($counts.Blocked -gt 0 -or $counts.Skipped -gt 0 -or $validation.Partial -gt 0) { 'CompletedWithWarnings' } else { 'Completed' }
    $report = [pscustomobject][ordered]@{
        runId          = $RunId
        finishedUtc    = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
        resumed        = $Resumed
        status         = $status
        toolVersion    = (Get-IbrToolInfo).ToolVersion
        backupPath     = $Plan.backupPath
        sourceTenantId = $Plan.sourceTenantId
        targetTenantId = $Plan.targetTenantId
        mode           = $Plan.mode
        assignmentMode = $Plan.assignmentMode
        intuneServiceRelease = Get-IbrObjectPropertyOrDefault $Plan 'intuneServiceRelease' $null
        counts         = [pscustomobject]$counts
        validation     = [pscustomobject]$validation
        items          = @($Result | ForEach-Object {
                [pscustomobject][ordered]@{
                    typeKey = $_.typeKey; displayName = $_.displayName; sourceId = $_.sourceId; targetId = $_.targetId; action = $_.action; status = $_.status
                    operations = @($_.operations); validation = $_.validation; limitations = @($_.limitations); notes = @($_.notes); reasons = @($_.reasons); error = $_.error
                }
            })
    }
    Save-IbrJsonFile -Path (Join-Path $RunFolder $script:IbrReportName) -InputObject $report -Confirm:$false

    $rows = [Text.StringBuilder]::new()
    foreach ($item in $report.items) {
        $validationText = if ($null -ne $item.validation) { $item.validation.status } else { '' }
        $notes = @($item.reasons) + @($item.limitations) + $(if ($item.error) { @($item.error) } else { @() })
        if ($null -ne $item.validation) { $notes += @($item.validation.undocumented | ForEach-Object { 'Difference: ' + $_ }) }
        [void]$rows.AppendFormat('<tr class="{0}"><td>{1}</td><td>{2}</td><td>{3}</td><td>{4}</td><td>{5}</td><td>{6}</td></tr>', (ConvertTo-IbrHtmlText $item.status), (ConvertTo-IbrHtmlText $item.typeKey), (ConvertTo-IbrHtmlText $item.displayName), (ConvertTo-IbrHtmlText $item.action), (ConvertTo-IbrHtmlText $item.status), (ConvertTo-IbrHtmlText $validationText), ((@($notes | Where-Object { $_ } | ForEach-Object { ConvertTo-IbrHtmlText $_ })) -join '<br>'))
        [void]$rows.AppendLine()
    }
    $html = @"
<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>Restore report $(ConvertTo-IbrHtmlText $RunId)</title>
<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#1f2933}table{border-collapse:collapse;width:100%}th,td{border:1px solid #d9dee3;padding:6px 8px;text-align:left;vertical-align:top;font-size:13px}th{background:#eef2f5}tr.Failed td{background:#fdecea}tr.Blocked td{background:#fff4e5}.release-warning{color:#9a3412;font-weight:600}</style></head>
<body><h1>Smart Intune Backup &amp; Recovery - restore report</h1>
<p>Run $(ConvertTo-IbrHtmlText $RunId) - status <b>$(ConvertTo-IbrHtmlText $status)</b> - mode $(ConvertTo-IbrHtmlText $Plan.mode) / assignments $(ConvertTo-IbrHtmlText $Plan.assignmentMode)<br>
Source tenant $(ConvertTo-IbrHtmlText $Plan.sourceTenantId) - target tenant $(ConvertTo-IbrHtmlText $Plan.targetTenantId)<br>
$(if ($null -ne $report.intuneServiceRelease) { '<span class="' + $(if ($report.intuneServiceRelease.comparison -eq 'Different') { 'release-warning' } else { 'release' }) + '">' + (ConvertTo-IbrHtmlText ([string]$report.intuneServiceRelease.message)) + '</span><br>' })
Succeeded $($counts.Succeeded), failed $($counts.Failed), blocked $($counts.Blocked), skipped $($counts.Skip + $counts.Skipped) - validation: verified $($validation.Verified), partial $($validation.Partial), failed $($validation.Failed)</p>
<table><tr><th>Type</th><th>Object</th><th>Action</th><th>Status</th><th>Validation</th><th>Notes</th></tr>
$($rows.ToString())</table></body></html>
"@
    [IO.File]::WriteAllText((Join-Path $RunFolder $script:IbrReportHtmlName), $html, [Text.UTF8Encoding]::new($false))
    return $report
}

#endregion

#region Rollback

function Invoke-IbrRestoreRollback {
    <#
    .SYNOPSIS
        Rolls back a restore run from its journal, newest operation first: objects created by
        the run are deleted (confirmation per object, after a new read that proves the object is
        the one the run created: Assert-IbrCreatedObject), updated objects and assignments are put
        back from their snapshots. The relationships of an app created by the run are removed before
        the app; those of an app that already existed are listed for a manual check.
        Each rolled back operation is verified by reading the target again: a deleted object
        must be gone, a put back object must match its snapshot, put back assignments must
        match the snapshot assignments (verification Verified or Failed).
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory = $true)][string]$RunFolder,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        # Journal sequence numbers (Succeeded records) to roll back; empty = every operation.
        [int[]]$Seq = @(),
        # Reads after the rollback, for Graph replication delays.
        [ValidateRange(1, 20)][int]$VerifyAttempts = 5,
        [ValidateRange(0, 60)][int]$VerifyDelaySeconds = 3
    )

    # Copied: PowerShell variable names ignore case, so a local $seq would overwrite -Seq.
    $selectedSeq = @($Seq)
    $folder = (Resolve-Path -LiteralPath $RunFolder -ErrorAction Stop).ProviderPath
    $runId = Split-Path -Path $folder -Leaf
    if (-not (Test-Path -LiteralPath (Join-Path $folder $script:IbrJournalName) -PathType Leaf)) { throw "Folder $folder is not a restore run folder (no journal)." }
    [void](Assert-IbrRunSeal -RunFolder $folder)
    if ($selectedSeq.Count -gt 0) {
        $check = Test-IbrRollbackSelection -Model @(Get-IbrRollbackSelectionModel -RunFolder $folder) -Seq $selectedSeq
        if (-not $check.Valid) { throw ('Rollback selection refused: ' + ($check.Problems -join ' ')) }
    }
    $journal = @(Get-IbrRollbackJournal -RunFolder $folder)
    $plan = Read-IbrRollbackPlan -RunFolder $folder
    $writer = New-IbrJournalWriter -RunFolder $folder -RunId $runId
    $rolledBack = [Collections.Generic.HashSet[int]]::new()
    foreach ($entry in $journal) { if ([string]$entry.operation -like 'ROLLBACK_*' -and [string]$entry.status -eq 'Succeeded' -and $entry.PSObject.Properties['refSeq']) { [void]$rolledBack.Add([int]$entry.refSeq) } }
    $deleted = [Collections.Generic.HashSet[string]]::new()
    $results = [Collections.Generic.List[object]]::new()
    $covered = @{}
    # Objects created by the run: deleting them rolls back their updates and assignments too.
    $createSeqOf = @{}
    foreach ($entry in $journal) { if ([string]$entry.operation -eq 'CREATE' -and [string]$entry.status -eq 'Succeeded' -and [string]$entry.targetId) { $createSeqOf[[string]$entry.targetId] = [int]$entry.seq } }

    foreach ($entry in @($journal | Where-Object { [string]$_.status -eq 'Succeeded' -and [string]$_.operation -in @('CREATE', 'UPDATE', 'ASSIGN', 'RELATIONSHIP') } | Sort-Object { [int]$_.seq } -Descending)) {
        $entrySeq = [int]$entry.seq
        $operation = [string]$entry.operation
        $outcome = [pscustomobject][ordered]@{ seq = $entrySeq; operation = $operation; typeKey = [string]$entry.typeKey; displayName = [string]$entry.displayName; targetId = [string]$entry.targetId; status = ''; message = ''; verification = ''; verificationDetails = @() }
        $results.Add($outcome)
        if ($rolledBack.Contains($entrySeq)) { $outcome.status = 'AlreadyRolledBack'; continue }
        # Covered by the deletion of the object created by the run (selected or not): never NotSelected, never a write.
        $coveringSeq = Get-IbrRollbackCoveringSeq -Entry $entry -CreateSeqOf $createSeqOf -SelectedSeq $selectedSeq -RolledBack $rolledBack
        if ($coveringSeq -gt 0) { $outcome.status = 'NotNeeded'; $outcome.message = ('The object created by the run is deleted by the rollback (seq {0}): this change goes with it.' -f $coveringSeq); $covered[$entrySeq] = $coveringSeq; continue }
        if ($selectedSeq.Count -gt 0 -and $entrySeq -notin $selectedSeq) { $outcome.status = 'NotSelected'; continue }
        if ($deleted.Contains([string]$entry.targetId)) { $outcome.status = 'NotNeeded'; $outcome.message = 'The object was deleted by the rollback.'; continue }
        # An update or assignment of an object created by the run whose deletion is not part of this rollback is put back from its snapshot (never NotNeeded without an undo).
        $type = @($Catalog.types | Where-Object { $_.key -eq [string]$entry.typeKey }) | Select-Object -First 1
        if ($null -eq $type) { $outcome.status = 'Failed'; $outcome.message = 'Type not in the catalog.'; continue }
        try { Assert-IbrTypeEndpoint -Type $type -Endpoint ([string]$entry.endpoint) } catch { $outcome.status = 'Failed'; $outcome.message = $_.Exception.Message; continue }
        $common = @{ itemKey = [string]$entry.itemKey; typeKey = [string]$entry.typeKey; sourceId = [string]$entry.sourceId; displayName = [string]$entry.displayName; endpoint = [string]$entry.endpoint; targetId = [string]$entry.targetId; refSeq = $entrySeq }
        if ($operation -eq 'RELATIONSHIP') { $outcome.status = 'ManualOnly'; $outcome.message = 'App relationships are not rolled back automatically: check them in the target.'; continue }
        # Before the confirmation, whatever the preview said: the operation fits the plan, its state file is its own, and an object to delete is really the one the run created.
        $snapshot = $null; $realName = ''
        try {
            $planItem = Assert-IbrRollbackOperation -Entry $entry -Journal $journal -Plan $plan -RunId $runId -Type $type
            if ($operation -ne 'CREATE') { $snapshot = Read-IbrRollbackSnapshot -RunFolder $folder -Entry $entry -Seal $writer.Seal }
            else {
                $real = Get-IbrTargetObjectState -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId)
                if ($null -ne $real) {
                    $realName = Get-IbrObjectDisplayName $real.Body
                    Assert-IbrCreatedObject -Entry $entry -Journal $journal -Plan $plan -PlanItem $planItem -Type $type -State $real
                }
            }
        }
        catch { $outcome.status = 'Failed'; $outcome.message = $_.Exception.Message; Write-IbrLog $outcome.message -Level ERROR; continue }
        $description = switch ($operation) { 'CREATE' { 'Delete the object created by the restore' } 'UPDATE' { 'Put back the object as it was before the restore' } default { 'Put back the assignments as they were before the restore' } }
        if (-not $PSCmdlet.ShouldProcess(('{0} {1} ({2})' -f $entry.typeKey, $(if ($realName) { $realName } else { $entry.displayName }), $entry.targetId), $description)) { $outcome.status = 'NotConfirmed'; continue }
        $rollbackOperation = 'ROLLBACK_' + $operation
        [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = $rollbackOperation; status = 'Started' }))
        try {
            switch ($operation) {
                'CREATE' {
                    # Read again: the confirmation can wait. An object that is no longer there gets no DELETE.
                    $real = Get-IbrTargetObjectState -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId)
                    if ($null -ne $real) {
                        Assert-IbrCreatedObject -Entry $entry -Journal $journal -Plan $plan -PlanItem $planItem -Type $type -State $real
                        # Before the first write: an app with a relationship of someone else keeps its assignments too.
                        [void]@(Get-IbrCreatedAppLink -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Journal $journal)
                        if (Test-IbrUnassignBeforeDelete -Type $type) {
                            $unassignWaits = [int[]]@(for ($index = 1; $index -lt $VerifyAttempts; $index++) { $VerifyDelaySeconds })
                            Remove-IbrRestoredAssignment -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Journal $journal -Writer $writer -Common $common -ReadWait $unassignWaits
                        }
                        Remove-IbrCreatedLinkedChild -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -KnownId @(Get-IbrObjectPropertyOrDefault $entry 'linkedIds' @()) -Body $real.Body -Writer $writer -Common $common -Attempts $VerifyAttempts -DelaySeconds $VerifyDelaySeconds
                        Remove-IbrCreatedAppLink -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Journal $journal -Writer $writer -Common $common -Attempts $VerifyAttempts -DelaySeconds $VerifyDelaySeconds
                        try { Remove-IbrTargetObject -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Confirm:$false }
                        catch { if ((Get-IbrGraphErrorStatus -ErrorRecord $_) -ne 404) { throw } }
                    }
                    [void]$deleted.Add([string]$entry.targetId)
                }
                'UPDATE' {
                    $envelope = [pscustomobject]@{ ibr = [pscustomobject]@{ typeKey = $type.key; sourceId = [string]$entry.targetId; references = @(); navigationReferences = @(); flags = @(); secretsNotExported = @() }; object = $snapshot.object }
                    $context = @{ MapId = { param($Kind, $Id) [void]$Kind; $Id }; Limitations = [Collections.Generic.List[string]]::new(); Object = $snapshot.object }
                    $body = ConvertTo-IbrWriteBody -InputObject $snapshot.object -Type $type -Operation Update -EndpointPath ([string]$entry.endpoint)
                    Update-IbrTargetObject -Type $type -Body $body -Envelope $envelope -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Context $context -Confirm:$false
                }
                'ASSIGN' {
                    $current = Get-IbrTargetObjectState -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId)
                    if ($null -eq $current) { throw 'The target object no longer exists.' }
                    $previousAssignments = @($snapshot.assignments | Where-Object { $null -ne $_ })
                    Set-IbrTargetAssignment -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Assignment $previousAssignments -CurrentAssignment @($current.Assignments | Where-Object { $null -ne $_ }) -KeyOf { param($a) Get-IbrAssignmentKey -Assignment $a } -Confirm:$false
                }
            }
            [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = $rollbackOperation; status = 'Succeeded' }))
            $outcome.status = 'RolledBack'
            # Verification after the rollback: read the target again (GET only). An error here is a
            # verification failure (VERIFY_ROLLBACK_* Failed): the rollback operation itself stays Succeeded.
            $details = @()
            # Waits between the verification reads; an assignment rollback of a type that declares catalog waits
            # (restore.assignmentReads) uses them instead.
            $readWaits = [Collections.Generic.List[int]]::new()
            for ($index = 1; $index -lt $VerifyAttempts; $index++) { $readWaits.Add($VerifyDelaySeconds) }
            if ($operation -eq 'ASSIGN') { $readWaits = [Collections.Generic.List[int]]::new([int[]]@(Get-IbrAssignmentReadDelay -Type $type -Default @($readWaits))) }
            $clock = [Diagnostics.Stopwatch]::StartNew()
            try {
                for ($attempt = 1; $attempt -le $readWaits.Count + 1; $attempt++) {
                    $after = Get-IbrTargetObjectState -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId)
                    $details = switch ($operation) {
                        'CREATE' { if ($null -ne $after) { @('the object still exists') } }
                        'UPDATE' {
                            if ($null -eq $after) { @('the object no longer exists') }
                            else { @(Get-IbrRestoreDifference -Type $type -ExpectedObject $snapshot.object -ActualObject $after.Body | ForEach-Object { '{0} ({1})' -f $_.path, $_.kind }) }
                        }
                        'ASSIGN' {
                            if ($null -eq $after) { @('the object no longer exists') }
                            else {
                                $expectedKeys = @($previousAssignments | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ } | Sort-Object -Unique)
                                $actualKeys = @($after.Assignments | Where-Object { $null -ne $_ } | ForEach-Object { Get-IbrAssignmentKey -Assignment $_ } | Sort-Object -Unique)
                                @(Compare-Object -ReferenceObject $expectedKeys -DifferenceObject $actualKeys | ForEach-Object { 'assignment {0} {1}' -f $(if ($_.SideIndicator -eq '<=') { 'missing' } else { 'not expected' }), $_.InputObject })
                                foreach ($change in @(Get-IbrAssignmentChange -Expected $previousAssignments -Actual @($after.Assignments | Where-Object { $null -ne $_ }))) { 'assignment changed {0}: {1}' -f $change.key, ($change.differences -join ', ') }
                            }
                        }
                    }
                    $details = @($details | Where-Object { $_ })
                    if ($details.Count -eq 0 -or $attempt -eq $readWaits.Count + 1) { break }
                    Write-IbrLog ('Rollback verification {0} {1} seq {2}: read {3} of {4} found {5} difference(s); next read in {6} s.' -f $rollbackOperation, $type.key, $entry.seq, $attempt, ($readWaits.Count + 1), $details.Count, $readWaits[$attempt - 1]) -Level WARN
                    Start-Sleep -Seconds $readWaits[$attempt - 1]
                }
                if ($attempt -gt 1) { Write-IbrLog ('Rollback verification {0} {1} seq {2}: {3} after {4} read(s) in {5:N1} s.' -f $rollbackOperation, $type.key, $entry.seq, $(if ($details.Count -eq 0) { 'Verified' } else { 'Failed' }), [Math]::Min($attempt, $readWaits.Count + 1), $clock.Elapsed.TotalSeconds) }
            }
            catch { $details = @('the verification read failed: ' + $_.Exception.Message) }
            $outcome.verification = if ($details.Count -eq 0) { 'Verified' } else { 'Failed' }
            $outcome.verificationDetails = @($details)
            [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'VERIFY_' + $rollbackOperation; status = $outcome.verification; message = ($details -join ' ; ') }))
        }
        catch {
            [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = $rollbackOperation; status = 'Failed'; message = $_.Exception.Message }))
            $outcome.status = 'Failed'
            $outcome.message = $_.Exception.Message
        }
    }
    # A covered change is NotNeeded only when its object is really gone: otherwise it follows the deletion that did not happen.
    foreach ($item in @($results | Where-Object { $covered.ContainsKey([int]$_.seq) })) {
        $create = @($results | Where-Object { [int]$_.seq -eq [int]$covered[[int]$item.seq] }) | Select-Object -First 1
        $createStatus = if ($null -ne $create) { [string]$create.status } else { 'AlreadyRolledBack' }
        if ($createStatus -in @('RolledBack', 'AlreadyRolledBack')) { continue }
        $item.status = if ($createStatus -eq 'NotConfirmed') { 'NotConfirmed' } else { 'Failed' }
        $item.message = ('Not rolled back: the deletion of the object (seq {0}) ended {1}.' -f $covered[[int]$item.seq], $createStatus)
    }
    $failed = @($results | Where-Object { $_.status -eq 'Failed' -or $_.verification -eq 'Failed' }).Count
    $status = if ($failed -gt 0) { 'CompletedWithErrors' } elseif (@($results | Where-Object { $_.status -in @('NotConfirmed', 'NotSelected', 'ManualOnly') }).Count -gt 0) { 'CompletedWithWarnings' } else { 'Completed' }
    Write-IbrLog ("Rollback of {0} finished. Status={1}; Operations={2}; Failed={3}" -f $runId, $status, $results.Count, $failed)
    return [pscustomobject]@{ RunId = $runId; Status = $status; Items = $results.ToArray() }
}

function Get-IbrRollbackSelectionModel {
    <#
    .SYNOPSIS
        Every operation of a restore run that a rollback can handle, newest first, from the journal
        only, with its dependencies:
        - coveredBySeq: an UPDATE or ASSIGN of an object created by the run is undone by deleting
          the object (that CREATE); covers lists them on the CREATE;
        - requiresSeq: an older UPDATE (or ASSIGN) of an object needs every newer one of the same
          kind on that object not yet rolled back, because each puts back the state before itself.
        selectable is false for an operation already rolled back, for one whose object was already
        deleted by a rollback, and for a relationship (manual check only).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder)
    $journal = @(Get-IbrRollbackJournal -RunFolder $RunFolder)
    $rolledBack = [Collections.Generic.HashSet[int]]::new()
    foreach ($entry in $journal) { if ([string]$entry.operation -like 'ROLLBACK_*' -and [string]$entry.status -eq 'Succeeded' -and $entry.PSObject.Properties['refSeq']) { [void]$rolledBack.Add([int]$entry.refSeq) } }
    $createSeqOf = @{}
    foreach ($entry in $journal) { if ([string]$entry.operation -eq 'CREATE' -and [string]$entry.status -eq 'Succeeded' -and [string]$entry.targetId) { $createSeqOf[[string]$entry.targetId] = [int]$entry.seq } }
    $operations = @($journal | Where-Object { [string]$_.status -eq 'Succeeded' -and [string]$_.operation -in @('CREATE', 'UPDATE', 'ASSIGN', 'RELATIONSHIP') } | Sort-Object { [int]$_.seq } -Descending)
    foreach ($entry in $operations) {
        $entrySeq = [int]$entry.seq
        $operation = [string]$entry.operation
        $target = [string]$entry.targetId
        $coveredBy = 0
        if ($operation -in @('UPDATE', 'ASSIGN', 'RELATIONSHIP') -and $createSeqOf.ContainsKey($target) -and [int]$createSeqOf[$target] -lt $entrySeq) { $coveredBy = [int]$createSeqOf[$target] }
        $covers = @(if ($operation -eq 'CREATE') { $operations | Where-Object { [string]$_.operation -in @('UPDATE', 'ASSIGN', 'RELATIONSHIP') -and [string]$_.targetId -eq $target -and [int]$_.seq -gt $entrySeq } | ForEach-Object { [int]$_.seq } })
        $requires = @(if ($operation -in @('UPDATE', 'ASSIGN')) { $operations | Where-Object { [string]$_.operation -eq $operation -and [string]$_.targetId -eq $target -and [int]$_.seq -gt $entrySeq -and -not $rolledBack.Contains([int]$_.seq) } | ForEach-Object { [int]$_.seq } })
        $already = $rolledBack.Contains($entrySeq)
        $objectGone = $coveredBy -gt 0 -and $rolledBack.Contains($coveredBy)
        $state = if ($already) { 'Already rolled back' } elseif ($objectGone) { ('Object deleted by the rollback of #{0}' -f $coveredBy) } elseif ($operation -eq 'RELATIONSHIP') { 'Manual check' } else { '' }
        [pscustomobject][ordered]@{
            seq = $entrySeq; operation = $operation; typeKey = [string]$entry.typeKey; displayName = [string]$entry.displayName; targetId = $target
            rollback = $(switch ($operation) { 'CREATE' { 'Delete the created object' } 'UPDATE' { 'Put back the previous object' } 'ASSIGN' { 'Put back the previous assignments' } default { 'Manual check' } })
            alreadyRolledBack = ($already -or $objectGone); manualOnly = ($operation -eq 'RELATIONSHIP'); selectable = ($state -eq '')
            coveredBySeq = $coveredBy; covers = $covers; requiresSeq = $requires; state = $state
        }
    }
}

function Test-IbrRollbackSelection {
    <#
    .SYNOPSIS
        Checks a selection of operations against Get-IbrRollbackSelectionModel and returns
        Valid, Seq (the operations the rollback will undo, newest first), Problems and Notes.
        Refused: an empty selection, an unknown or not selectable operation, an older UPDATE or
        ASSIGN without the newer ones of the same kind on the same object. An UPDATE or ASSIGN
        whose CREATE is selected too is dropped with a note: the deletion undoes it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Model, [AllowEmptyCollection()][int[]]$Seq = @())
    $selected = @($Seq | Select-Object -Unique)
    $problems = [Collections.Generic.List[string]]::new()
    $notes = [Collections.Generic.List[string]]::new()
    $kept = [Collections.Generic.List[int]]::new()
    if ($selected.Count -eq 0) { $problems.Add('Select at least one operation to roll back.') }
    foreach ($row in @($Model | Sort-Object { [int]$_.seq } -Descending)) {
        if ([int]$row.seq -notin $selected) { continue }
        $label = '#{0} {1} {2}' -f $row.seq, $row.operation, $row.displayName
        if (-not $row.selectable) { $problems.Add(('{0}: {1}, it cannot be rolled back.' -f $label, $row.state)); continue }
        if ([int]$row.coveredBySeq -gt 0 -and [int]$row.coveredBySeq -in $selected) { $notes.Add(('{0}: undone by the deletion of #{1}.' -f $label, $row.coveredBySeq)); continue }
        $missing = @($row.requiresSeq | Where-Object { [int]$_ -notin $selected })
        if ($missing.Count -gt 0) { $problems.Add(('{0}: select the newer {1} of the same object first ({2}).' -f $label, $row.operation, (($missing | ForEach-Object { '#' + $_ }) -join ', '))) }
        $kept.Add([int]$row.seq)
    }
    foreach ($unknown in @($selected | Where-Object { $_ -notin @($Model | ForEach-Object { [int]$_.seq }) })) { $problems.Add(('#{0} is not an operation of this run.' -f $unknown)) }
    return [pscustomobject]@{ Valid = ($problems.Count -eq 0); Seq = [int[]]$kept.ToArray(); Problems = $problems.ToArray(); Notes = $notes.ToArray() }
}
function Get-IbrRollbackVerificationState {
    <#
    .SYNOPSIS
        State of each rolled back operation of a run, from the journal only: whether the rollback
        operation succeeded, the last verification after it (Verified, Failed or NotVerified), the
        failed verifications kept in the journal, and the reconciliation entry when a later check
        confirmed the result. A ROLLBACK_* Failed written after the same ROLLBACK_* Succeeded is a
        verification failure recorded by an older version of the engine.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder)
    $journal = @(Read-IbrRestoreJournal -RunFolder $RunFolder | Sort-Object { [int]$_.seq })
    $states = [Collections.Generic.List[object]]::new()
    $refSeqs = @($journal | Where-Object { ([string]$_.operation -like 'ROLLBACK_*' -or [string]$_.operation -like 'VERIFY_ROLLBACK_*') -and $_.PSObject.Properties['refSeq'] } | ForEach-Object { [int]$_.refSeq } | Sort-Object -Unique)
    foreach ($refSeq in $refSeqs) {
        $related = @($journal | Where-Object { $_.PSObject.Properties['refSeq'] -and [int]$_.refSeq -eq $refSeq -and ([string]$_.operation -like 'ROLLBACK_*' -or [string]$_.operation -like 'VERIFY_ROLLBACK_*') })
        $rollbackEntries = @($related | Where-Object { [string]$_.operation -like 'ROLLBACK_*' })
        $succeeded = @($rollbackEntries | Where-Object { [string]$_.status -eq 'Succeeded' }) | Select-Object -First 1
        $rollback = if ($null -ne $succeeded) { 'Succeeded' } elseif (@($rollbackEntries | Where-Object { [string]$_.status -eq 'Failed' }).Count -gt 0) { 'Failed' } else { 'Started' }
        $failedChecks = [Collections.Generic.List[int]]::new()
        foreach ($entry in $related) {
            if ([string]$entry.operation -like 'VERIFY_ROLLBACK_*' -and [string]$entry.status -eq 'Failed') { $failedChecks.Add([int]$entry.seq) }
            elseif ($null -ne $succeeded -and [string]$entry.operation -like 'ROLLBACK_*' -and [string]$entry.status -eq 'Failed' -and [int]$entry.seq -gt [int]$succeeded.seq) { $failedChecks.Add([int]$entry.seq) }
        }
        $lastVerify = @($related | Where-Object { [string]$_.operation -like 'VERIFY_ROLLBACK_*' }) | Select-Object -Last 1
        $lastLegacyFailure = if ($failedChecks.Count -gt 0) { $failedChecks[$failedChecks.Count - 1] } else { 0 }
        $verification = if ($null -ne $lastVerify -and [int]$lastVerify.seq -gt $lastLegacyFailure) { [string]$lastVerify.status } elseif ($failedChecks.Count -gt 0) { 'Failed' } else { 'NotVerified' }
        $reconciled = $null -ne $lastVerify -and [int]$lastVerify.seq -gt $lastLegacyFailure -and $lastVerify.PSObject.Properties['reconciles']
        $states.Add([pscustomobject][ordered]@{
                refSeq = $refSeq
                operation = $(if ($rollbackEntries.Count) { [string]$rollbackEntries[0].operation } else { '' })
                targetId = $(if ($related.Count -and $related[0].PSObject.Properties['targetId']) { [string]$related[0].targetId } else { '' })
                rollback = $rollback
                verification = $verification
                failedVerifications = $failedChecks.ToArray()
                reconciled = [bool]$reconciled
                reconciledBySeq = $(if ($reconciled) { [int]$lastVerify.seq } else { 0 })
                reconciles = $(if ($reconciled) { [int]$lastVerify.reconciles } else { 0 })
            })
    }
    return $states.ToArray()
}

function Add-IbrRollbackReconciliation {
    <#
    .SYNOPSIS
        Appends a VERIFY_ROLLBACK_* Verified entry to a run journal when a later check confirmed a
        rollback whose verification failed. Append only: existing entries are never changed, the
        failed verification stays and the new entry names it (reconciles). Allowed only when the
        rollback operation succeeded, its last verification failed and it is not reconciled yet.
        The caller does the confirming check (read only) and gives what it found as Evidence; this
        function sends no Graph request.
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory = $true)][string]$RunFolder,
        [Parameter(Mandatory = $true)][int]$RefSeq,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$Evidence
    )
    $folder = (Resolve-Path -LiteralPath $RunFolder -ErrorAction Stop).ProviderPath
    $state = @(Get-IbrRollbackVerificationState -RunFolder $folder | Where-Object { $_.refSeq -eq $RefSeq }) | Select-Object -First 1
    if ($null -eq $state) { throw "No rollback of seq $RefSeq in the journal." }
    if ($state.rollback -ne 'Succeeded') { throw "The rollback of seq $RefSeq did not succeed: nothing to reconcile." }
    if ($state.verification -ne 'Failed' -or @($state.failedVerifications).Count -eq 0) { throw ("The rollback of seq {0} has no failed verification to reconcile (verification {1})." -f $RefSeq, $state.verification) }
    $journal = @(Read-IbrRestoreJournal -RunFolder $folder)
    $rollbackEntry = @($journal | Where-Object { [string]$_.operation -like 'ROLLBACK_*' -and [string]$_.status -eq 'Succeeded' -and $_.PSObject.Properties['refSeq'] -and [int]$_.refSeq -eq $RefSeq }) | Select-Object -First 1
    $reconciles = [int]@($state.failedVerifications)[-1]
    $failedEntry = @($journal | Where-Object { [int]$_.seq -eq $reconciles }) | Select-Object -First 1
    $data = @{ operation = 'VERIFY_' + [string]$rollbackEntry.operation; status = 'Verified'; refSeq = $RefSeq; reconciles = $reconciles }
    foreach ($name in @('itemKey', 'typeKey', 'sourceId', 'displayName', 'endpoint', 'targetId')) { if ($rollbackEntry.PSObject.Properties[$name]) { $data[$name] = $rollbackEntry.$name } }
    $data.message = ('Reconciliation of the failed verification seq {0} ({1} {2}), kept as recorded. Confirmed later: {3}' -f $reconciles, $failedEntry.operation, $failedEntry.status, $Evidence)
    if (-not $PSCmdlet.ShouldProcess(('{0} seq {1}' -f $folder, $RefSeq), 'Append a reconciliation entry (VERIFY Verified) to the journal')) { return $null }
    $writer = New-IbrJournalWriter -RunFolder $folder -RunId (Split-Path -Path $folder -Leaf)
    $written = Add-IbrJournalEntry -Writer $writer -Data $data
    Write-IbrLog ('Rollback of seq {0} reconciled: journal seq {1} VERIFY Verified, reconciles seq {2}.' -f $RefSeq, $written, $reconciles)
    return $written
}

function Add-IbrCreateReconciliation {
    <#
    .SYNOPSIS
        Records, after a check made outside the tool, the outcome of a creation whose journal has no
        outcome (CREATE Started only): Created (with the target id) or NotCreated. Appends a
        RECONCILE_CREATE entry; the CREATE Started entry is kept as it is. Until then, the journal
        match keeps that object Unconfirmed and the plan never creates it again.
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory = $true)][string]$RunFolder,
        [Parameter(Mandatory = $true)][int]$Seq,
        [Parameter(Mandatory = $true)][ValidateSet('Created', 'NotCreated')][string]$Outcome,
        [string]$TargetId = '',
        [Parameter(Mandatory = $true)][string]$Evidence
    )
    $folder = (Resolve-Path -LiteralPath $RunFolder -ErrorAction Stop).ProviderPath
    $journal = @(Read-IbrRestoreJournal -RunFolder $folder)
    $started = @($journal | Where-Object { [int]$_.seq -eq $Seq }) | Select-Object -First 1
    if ($null -eq $started -or [string]$started.operation -ne 'CREATE' -or [string]$started.status -ne 'Started') { throw ('Journal seq {0} is not a creation that started.' -f $Seq) }
    # A creation that succeeded or was already reconciled is not reconciled again; a failure whose outcome is unknown can be.
    if (@($journal | Where-Object { $_.PSObject.Properties['refSeq'] -and [int]$_.refSeq -eq $Seq -and (([string]$_.operation -eq 'RECONCILE_CREATE') -or ([string]$_.operation -eq 'CREATE' -and [string]$_.status -eq 'Succeeded')) }).Count -gt 0) { throw ('The creation seq {0} already has a recorded outcome.' -f $Seq) }
    if ($Outcome -eq 'Created' -and -not $TargetId) { throw 'Outcome Created needs the -TargetId of the object found in the target.' }
    if ($Outcome -eq 'NotCreated' -and $TargetId) { throw 'Outcome NotCreated takes no -TargetId.' }
    $data = @{ operation = 'RECONCILE_CREATE'; status = $Outcome; refSeq = $Seq; message = ('Reconciliation of the creation seq {0}, kept as recorded. Checked outside the tool: {1}' -f $Seq, $Evidence) }
    foreach ($name in @('itemKey', 'typeKey', 'sourceId', 'displayName', 'endpoint')) { if ($started.PSObject.Properties[$name]) { $data[$name] = $started.$name } }
    if ($TargetId) { $data.targetId = $TargetId }
    if (-not $PSCmdlet.ShouldProcess(('{0} seq {1}' -f $folder, $Seq), ('Append a reconciliation entry (RECONCILE_CREATE {0}) to the journal' -f $Outcome))) { return $null }
    $writer = New-IbrJournalWriter -RunFolder $folder -RunId (Split-Path -Path $folder -Leaf)
    $written = Add-IbrJournalEntry -Writer $writer -Data $data
    Write-IbrLog ('Creation seq {0} reconciled: journal seq {1} RECONCILE_CREATE {2}.' -f $Seq, $written, $Outcome)
    return $written
}

function Get-IbrRestoreRunList {
    <#
    .SYNOPSIS
        Lists the restore run folders under a run root (newest first) with their report summary.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunRoot)
    $runs = [Collections.Generic.List[object]]::new()
    if (-not (Test-Path -LiteralPath $RunRoot -PathType Container)) { return $runs.ToArray() }
    foreach ($tenantFolder in @(Get-ChildItem -LiteralPath $RunRoot -Directory)) {
        foreach ($folder in @(Get-ChildItem -LiteralPath $tenantFolder.FullName -Directory | Where-Object { Test-Path -LiteralPath (Join-Path $_.FullName $script:IbrJournalName) -PathType Leaf })) {
            $report = $null
            $reportPath = Join-Path $folder.FullName $script:IbrReportName
            if (Test-Path -LiteralPath $reportPath -PathType Leaf) { try { $report = Read-IbrJsonFile -Path $reportPath } catch { $report = $null } }
            $plan = $null
            $planPath = Join-Path $folder.FullName $script:IbrPlanName
            if ($null -eq $report -and (Test-Path -LiteralPath $planPath -PathType Leaf)) { try { $plan = Read-IbrJsonFile -Path $planPath } catch { $plan = $null } }
            $source = if ($null -ne $report) { $report } else { $plan }
            $runs.Add([pscustomobject][ordered]@{
                    RunId          = $folder.Name
                    Folder         = $folder.FullName
                    TargetTenantId = $tenantFolder.Name
                    Status         = $(if ($null -ne $report) { [string]$report.status } else { 'NotFinished' })
                    Mode           = $(if ($null -ne $source) { [string]$source.mode } else { '' })
                    BackupPath     = $(if ($null -ne $source) { [string]$source.backupPath } else { '' })
                    Succeeded      = $(if ($null -ne $report) { [int]$report.counts.Succeeded } else { 0 })
                    Failed         = $(if ($null -ne $report) { [int]$report.counts.Failed } else { 0 })
                    Verified       = $(if ($null -ne $report) { [int]$report.validation.Verified } else { 0 })
                    Partial        = $(if ($null -ne $report) { [int]$report.validation.Partial } else { 0 })
                    ValidationFailed = $(if ($null -ne $report) { [int]$report.validation.Failed } else { 0 })
                    Modified       = $folder.LastWriteTime
                })
        }
    }
    return @($runs | Sort-Object RunId -Descending)
}

#endregion

Export-ModuleMember -Function @(
    'Enable-IbrPackageRestore',
    'Get-IbrPlanWritePattern', 'Test-IbrSettingDefinitionAvailability', 'Assert-IbrSettingDefinition', 'Get-IbrDocumentedRestorePath',
    'Get-IbrPlanChangePreview', 'Get-IbrResumePreview', 'Get-IbrPlanAssignmentNote', 'Get-IbrRollbackPreview', 'Get-IbrRollbackFingerprint', 'Read-IbrRollbackSnapshot', 'Get-IbrRollbackWritePattern', 'Get-IbrRollbackSelectionModel', 'Test-IbrRollbackSelection',
    'Import-IbrRestoreSource', 'New-IbrRestorePlan', 'Invoke-IbrRestorePlan', 'Invoke-IbrRestoreRollback',
    'Read-IbrRestoreJournal', 'Get-IbrMappedObject', 'Get-IbrRestoreDifference', 'Get-IbrSecretComparison', 'Test-IbrRestoredItem', 'Test-IbrCollectionODataType',
    'Get-IbrRollbackVerificationState', 'Add-IbrRollbackReconciliation', 'Add-IbrCreateReconciliation', 'Get-IbrRestoreRunList', 'Open-IbrBackupSource'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBRwf+oQ5n4UaJF
# 8fdZyHEZ1BcbaTcOVtGr+I/nK3wKeaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEICvNsl88X12p+L9W0FtJ7ZlfIENB8yhUa4y1rKEWfJAEMA0GCSqG
# SIb3DQEBAQUABIIBgJPkI4CNMlIiXUYXb0BLKLvz6b1d21KoSTVfX/THOLTzW0MQ
# pySfNuIDe2ifGc1k7G0XAw3g/xUnBGb/iw8v79nBUwrjNVHiI8KhCsTtKhINv2zV
# 80KpKj2qVwDYt3EpJ5IJBb22fzEQNc6tw93qdsdTEzH5jUsaxzTDT0Z+g2nPLOzU
# sSbZchAuO7uFPVitWIp3VPNJhQw+St3tnyBkqbQpcIfRCHd7ey1phdEJpdpB8VDe
# +UCFrd/IFUy263hTlAwWHDDDH68JRd47fwLfbdfg7Iv3N4zNWXhY8DZy2c8sfKHm
# VDCBHUCFlECdxJ9O/6IJ8zd4yol+4RINQJLpOVaUXJOSei6rKPy6WlaQUDbe9bI3
# cujUc7P/WM4Nsjw3t3v3fAKBFWoVnn0xVDd4JY0rp2OdKaf9IAEnk4+av7mJ/0wz
# dj7BUUskdAf9haG6S+3gY3OJUwJrPkGp9J+OD63xAP0AWQcu34HCeHpxfYotsFgA
# zwu0poMxM7DGEYqZbaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MjBaMC8GCSqGSIb3DQEJBDEiBCAJSvTuJ1SjJXdlqM0dyPA+adEedT+fZ4yfLA2C
# oL/K5zANBgkqhkiG9w0BAQEFAASCAgAxy4LLvRPXCWCVEqwaVjHyFzvhDXC19ogz
# Qwws64B5OX+VoYG7j8iMVNf9kwMtOcPSjNTrlolNAve/ZdaemOZDB3vrRB70aItQ
# k5TBexVXAl+5UzNTv/Ax11SMevuELhVudi0Nm3GhNfQXSS31jnlkdirAQysM69e4
# /9112VSUeAZ6soLalB7uDPaumAxLjV3ntfza04htEs388iuLX9FweDYA5gxj46MF
# HxM8H02OmSJ0ZnexvfEy+hy5EkOEFhrTgnp+TrUcoukZ09xhPih3k09fpcRu/3LG
# MbqjSQgLLUFhWz2jrsz3fsuiAHp7zHa9YR2n/D7upfE6XljVdtqwdgDXgO3l1fZd
# a1W4Yw9IwcjJXKeg64epv9Kga6uHHqpo34XqUpm7FS+LUkxg3Sgax2onhql0zmun
# Ab/hHF4yrnCHFpsIQ7DAbed+mwG9/hqxtJiIj6XcPgbo1fufe4PcsxAYSFkv275N
# zs7aWZ/+tXV3nn+18LS4qSc61v/VLVSRmnl56jsH7RcKubDDI0Xi8nk1+CCRhvm6
# xyxjhiarmLdHT1lzqJrRc0shy6/F0ix9+Fwqnp0t2AMvSTTURZH1ds5c+8/n0A6U
# cF1vYZLBElNkHO0fIkb/Hn/KF/pGQ3sV4HxZ+H3sFsoLRbyBOm+RNmvVYLtNPiuA
# awnJNsY7qQ==
# SIG # End signature block
