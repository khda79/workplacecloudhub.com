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
    AssignmentsOnly. Types whose real restore was not validated (supportValidated None) are
    written only to a Test target with -AllowUnvalidatedTypes. Nothing in the journal, the
    report or the log contains object values.

.VERSION
    0.2.0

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
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Validate.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Protection.psm1') -Scope Local

$script:IbrPlanSchemaVersion = 1
$script:IbrJournalName = 'journal.jsonl'
$script:IbrPlanName = 'plan.json'
$script:IbrRunMappingName = 'mapping.json'
$script:IbrReportName = 'report.json'
$script:IbrReportHtmlName = 'report.html'
$script:IbrSnapshotFolder = 'snapshot'
$script:IbrWriteActions = @('Create', 'Update', 'Assign')

#region Source

function Import-IbrRestoreSource {
    <#
    .SYNOPSIS
        Loads a backup for a restore. The whole backup is refused when its manifest cannot be
        used; an item whose files are damaged or that does not pass the item checks is Blocked.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][psobject]$Catalog)

    $resolved = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
    $integrity = Test-IbrBackupIntegrity -Path $resolved
    if ($null -eq $integrity.Manifest) { throw ("Backup {0} cannot be used: {1}" -f $resolved, ($integrity.Errors -join ' ')) }
    if ($resolved.EndsWith('.partial')) { throw "Backup $resolved was interrupted (.partial folder) and must not be used." }
    $schemaErrors = @($integrity.Errors | Where-Object { $_ -like 'Backup schema version*' })
    if ($schemaErrors.Count -gt 0) { throw ($schemaErrors -join ' ') }
    $badFiles = [Collections.Generic.HashSet[string]]::new([string[]]@($integrity.BadFiles), [StringComparer]::OrdinalIgnoreCase)

    $references = $null
    $referencesPath = Join-Path $resolved 'references.json'
    if ((Test-Path -LiteralPath $referencesPath -PathType Leaf) -and -not $badFiles.Contains('references.json')) { $references = Read-IbrJsonFile -Path $referencesPath }

    # Secret values (only in encrypted backups made with "Include secrets"). Kept in memory only.
    $secretsByKey = @{}
    $secretsPath = Join-Path $resolved 'secrets.json'
    if ((Test-Path -LiteralPath $secretsPath -PathType Leaf) -and -not $badFiles.Contains('secrets.json')) {
        foreach ($entry in @((Read-IbrJsonFile -Path $secretsPath).items)) { $secretsByKey[('{0}|{1}' -f $entry.typeKey, $entry.sourceId)] = @($entry.secrets) }
    }

    $items = [Collections.Generic.List[object]]::new()
    foreach ($typeResult in @($integrity.Manifest.types)) {
        $typeKey = [string]$typeResult.key
        $folder = Join-Path $resolved $typeKey
        if (-not (Test-Path -LiteralPath $folder -PathType Container)) { continue }
        $type = @($Catalog.types | Where-Object { $_.key -eq $typeKey }) | Select-Object -First 1
        foreach ($file in @(Get-ChildItem -LiteralPath $folder -File -Filter '*.json' | Where-Object { $_.Name -notlike '*.assignments.json' } | Sort-Object Name)) {
            $relative = Get-IbrRelativePath -Root $resolved -Path $file.FullName
            $record = [pscustomobject][ordered]@{
                Key         = ''
                TypeKey     = $typeKey
                Type        = $type
                SourceId    = ''
                DisplayName = $file.BaseName
                File        = $relative
                Envelope    = $null
                Assignments = $null
                Secrets     = $null
                Problems    = [Collections.Generic.List[string]]::new()
            }
            if ($badFiles.Contains($relative)) { $record.Problems.Add('The file is missing or was changed after the backup (hash mismatch).') }
            try { $record.Envelope = Read-IbrJsonFile -Path $file.FullName }
            catch { $record.Problems.Add('The file cannot be read: ' + $_.Exception.Message) }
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
                    $assignmentsRelative = Get-IbrRelativePath -Root $resolved -Path (Join-Path $folder $assignmentsFile)
                    if ($badFiles.Contains($assignmentsRelative)) { $record.Problems.Add('The assignments file is missing or was changed after the backup.') }
                    else {
                        try { $record.Assignments = @((Read-IbrJsonFile -Path (Join-Path $folder $assignmentsFile)).assignments) }
                        catch { $record.Problems.Add('The assignments file cannot be read: ' + $_.Exception.Message) }
                    }
                }
            }
            $record.Key = '{0}|{1}' -f $typeKey, $(if ($record.SourceId) { $record.SourceId } else { $relative })
            if ($secretsByKey.ContainsKey($record.Key)) { $record.Secrets = $secretsByKey[$record.Key] }
            $items.Add($record)
        }
    }
    [void](Update-IbrBackupSchema -Manifest $integrity.Manifest -Envelope @($items | ForEach-Object Envelope | Where-Object { $null -ne $_ }))
    return [pscustomobject]@{
        Path       = $resolved
        Manifest   = $integrity.Manifest
        Integrity  = $integrity
        References = $references
        Items      = $items.ToArray()
    }
}

function Open-IbrBackupSource {
    <#
    .SYNOPSIS
        Loads a backup folder or an encrypted archive for a restore, a comparison or the explorer.
        An archive is authenticated, extracted to a temporary folder, loaded in memory, then the
        plaintext copy is overwritten and removed before the function returns. Path stays the
        archive path; Encrypted tells which kind was opened.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][psobject]$Catalog, [AllowNull()][psobject]$Protection)
    if (-not (Test-IbrArchivePath -Path $Path)) {
        $source = Import-IbrRestoreSource -Path $Path -Catalog $Catalog
        $source | Add-Member -NotePropertyName Encrypted -NotePropertyValue $false -Force
        return $source
    }
    $archive = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
    $temp = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IBR-Open-' + [guid]::NewGuid().ToString('N'))
    $folder = Join-Path $temp ([IO.Path]::GetFileNameWithoutExtension($archive))
    try {
        [void](Expand-IbrEncryptedBackup -Path $archive -Protection $Protection -Destination $folder -Confirm:$false)
        $source = Import-IbrRestoreSource -Path $folder -Catalog $Catalog
        $source.Path = $archive
        $source | Add-Member -NotePropertyName Encrypted -NotePropertyValue $true -Force
        Write-IbrLog ("Encrypted backup opened: {0} ({1} objects)" -f $archive, @($source.Items).Count)
        return $source
    }
    finally { if (Test-Path -LiteralPath $temp) { Remove-IbrPlainFolder -Path $temp } }
}

#endregion

#region Plan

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
            if (-not $perAssignment) { $patterns.Add('^POST ' + $escaped + '/' + $target + '/assign$') }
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
        foreach ($value in $values) {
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
            if ($item.assign) { $wanted = @(Get-IbrMappedAssignment -Assignment @($sourceItem.Assignments) -Map $Map -Dropped @($item.droppedAssignments) -Limitations ([Collections.Generic.List[string]]::new())) }
            if ($item.action -eq 'Create') {
                $createPath = [string](Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $type) 'createPath' '')
                $preview.writes.Add('POST ' + $(if ($createPath) { '/{0}{1}' -f [string]$type.api, $createPath } else { $root }))
                foreach ($childWrite in @(Get-IbrChildWritePreview -Type $type -Object $sourceItem.Envelope.object -Root $root -Operation Create)) { $preview.writes.Add($childWrite) }
                # Writes the adapter sends after the creation (target apps, categories, priority, definition values).
                $createContext = @{ MapId = $mapId; Limitations = [Collections.Generic.List[string]]::new(); Object = $sourceItem.Envelope.object; CurrentObject = $null; EndpointPath = $endpoint; TargetId = '<new id>'; Operation = 'Create'; Secrets = $sourceItem.Secrets }
                foreach ($extraWrite in @(Invoke-IbrAdapterHook -Type $type -Hook 'PreviewWrites' -Arguments @($sourceItem.Envelope.object, $root, '<new id>', $type, $createContext) | Where-Object { $_ })) { $preview.writes.Add([string]$extraWrite) }
                foreach ($assignment in $wanted) { $preview.assignmentsAdded.Add((Get-IbrAssignmentLabel -Assignment $assignment -Names $names)) }
                $perAssignment = Get-IbrPerAssignmentPath -Type $type
                if ($perAssignment) { foreach ($assignment in $wanted) { $preview.writes.Add(('POST {0}/<new id>/{1}' -f $root, $perAssignment)) } }
                elseif ($wanted.Count -gt 0) { $preview.writes.Add('POST ' + $root + '/<new id>/assign') }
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
                    $method = switch ([string](Get-IbrObjectPropertyOrDefault (Get-IbrRestoreSpec -Type $type) 'update' 'PATCH')) { 'PUT' { 'PUT' } 'Adapter' { 'PATCH/PUT (adapter)' } default { 'PATCH' } }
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
                elseif (($preview.assignmentsAdded.Count + $preview.assignmentsRemoved.Count + $preview.assignmentsChanged.Count) -gt 0) { $preview.writes.Add(('POST {0}/{1}/assign' -f $root, $item.targetId)) }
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
        For an UPDATE or ASSIGN of an object created by the same run: the journal sequence of that
        CREATE when this rollback deletes the object (the CREATE is selected, or every operation
        is, or it was already rolled back). Returns 0 otherwise: the operation is not covered.
    #>
    [CmdletBinding()]
    [OutputType([int])]
    param([Parameter(Mandatory = $true)][psobject]$Entry, [Parameter(Mandatory = $true)][hashtable]$CreateSeqOf, [int[]]$SelectedSeq = @(), [Collections.Generic.HashSet[int]]$RolledBack)
    if ([string]$Entry.operation -notin @('UPDATE', 'ASSIGN') -or -not $CreateSeqOf.ContainsKey([string]$Entry.targetId)) { return 0 }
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
    if ($selectedSeq.Count -gt 0) {
        $check = Test-IbrRollbackSelection -Model @(Get-IbrRollbackSelectionModel -RunFolder $folder) -Seq $selectedSeq
        if (-not $check.Valid) { throw ('Rollback selection refused: ' + ($check.Problems -join ' ')) }
    }
    $journal = @(Get-IbrRollbackJournal -RunFolder $folder)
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
            seq = $entrySeq; operation = $operation; typeKey = [string]$entry.typeKey; displayName = [string]$entry.displayName; targetId = [string]$entry.targetId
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
            $path = '/{0}{1}/{2}' -f [string]$type.api, [string]$entry.endpoint, [string]$entry.targetId
            $state = Get-IbrTargetObjectState -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId)
            switch ($operation) {
                'CREATE' {
                    [void]$deleted.Add([string]$entry.targetId)
                    if ($null -eq $state) { $preview.status = 'NoChange'; $preview.message = 'The object no longer exists.'; continue }
                    if (Test-IbrUnassignBeforeDelete -Type $type) {
                        $perAssignment = Get-IbrPerAssignmentPath -Type $type
                        foreach ($assignment in @(Get-IbrRestoredAssignment -TargetId ([string]$entry.targetId) -Journal $journal -Current @($state.Assignments))) {
                            $preview.changes.Add('assignment removed: ' + (Get-IbrAssignmentLabel -Assignment $assignment))
                            $preview.writes.Add(('DELETE {0}/{1}/{2}' -f $path, $perAssignment, (Get-IbrPropertyText $assignment 'id')))
                        }
                    }
                    $preview.changes.Add(('object deleted, with its {0} assignment(s)' -f @($state.Assignments | Where-Object { $null -ne $_ }).Count))
                    $preview.writes.Add('DELETE ' + $path)
                }
                'UPDATE' {
                    if ($null -eq $state) { throw 'The target object no longer exists.' }
                    $snapshot = Read-IbrJsonFile -Path (Join-Path $folder ([string]$entry.snapshotFile))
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
                    $snapshot = Read-IbrJsonFile -Path (Join-Path $folder ([string]$entry.snapshotFile))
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
                    elseif ($preview.changes.Count -gt 0) { $preview.writes.Add('POST ' + $path + '/assign') }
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
        $referenceKeys = @(Get-IbrObjectPropertyOrDefault $pair.Source.Envelope.ibr 'references' @() | Where-Object { $null -ne $_ } | ForEach-Object { '{0}|{1}' -f $_.kind, $_.id })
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
        $flags = @($sourceItem.Envelope.ibr.flags)
        $hasAssignments = $null -ne $sourceItem.Assignments -and @($sourceItem.Assignments).Count -gt 0
        $canAssign = $null -ne (Get-IbrObjectPropertyOrDefault $spec 'assign' $null)

        if ($ambiguous -and $Mode -ne 'Copy') {
            $blockText = if ($entry.status -eq 'Ambiguous' -and [int]$entry.candidates -eq 1) { 'The target object is not certain: {0}' } elseif ($entry.status -eq 'Unconfirmed') { 'An earlier restore may have created this object; it is not created again until that is confirmed: {0}' } else { 'Several target objects match: {0}' }
            Set-IbrPlanBlocked -PlanItem $planItem -Reason ($blockText -f $entry.reason); continue
        }
        if ($flags -contains 'BuiltIn') { $planItem.action = 'Skip'; $planItem.reasons.Add('Built-in object: it exists in every tenant and is not restored.'); continue }

        switch ($Mode) {
            'Copy' {
                if ($flags -contains 'Default') { $planItem.action = 'Skip'; $planItem.reasons.Add('Default object: it cannot be copied.') }
                elseif ('Create' -notin $allowed) { Set-IbrPlanBlocked -PlanItem $planItem -Reason ("{0} objects cannot be created by the tool." -f $type.key) }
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
                elseif ('Create' -notin $allowed) { Set-IbrPlanBlocked -PlanItem $planItem -Reason (("The object is not in the target and {0} objects cannot be created by the tool: only the assignments of an object that already exists in the target are applied. {1}" -f $type.key, [string]@($type.knownLimitations)[0]).TrimEnd()) }
                else {
                    $planItem.action = 'Create'; $planItem.assign = $canAssign -and $hasAssignments
                    $confirmation = $confirmations['{0}|{1}' -f $type.referenceKind, $sourceItem.SourceId]
                    if ($null -ne $confirmation -and @($confirmation.deleted).Count -gt 0) { $planItem.reasons.Add('The target still lists a deleted object of this name (not found by its id): created again.') }
                }
            }
        }
        if ($planItem.action -notin $script:IbrWriteActions) { continue }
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

        $validated = [string]$type.supportValidated
        if ($validated -eq 'None' -and -not $AllowUnvalidatedTypes) {
            Set-IbrPlanBlocked -PlanItem $planItem -Reason ("The restore of {0} has not been validated on a real tenant yet. Use validation mode (-AllowUnvalidatedTypes) on a Test tenant." -f $type.key)
            continue
        }
        if ($validated -eq 'None') { $planItem.notes.Add('Validation mode: restore of this type not yet validated on a real tenant.') }
        if (Test-IbrAdapterHook -Type $type -Hook 'PlanCheck') {
            foreach ($check in @(Invoke-IbrAdapterHook -Type $type -Hook 'PlanCheck' -Arguments @($sourceItem.Envelope, $type, @{ SameTenant = [bool]$Map.SameTenant; Action = [string]$planItem.action }))) {
                if ($null -eq $check) { continue }
                if ([string]$check.kind -eq 'Block') { Set-IbrPlanBlocked -PlanItem $planItem -Reason ([string]$check.message) } else { $planItem.limitations.Add([string]$check.message) }
            }
        }
        if ($planItem.action -in @('Create', 'Update')) {
            foreach ($check in @(Get-IbrGlobalReferenceCheck -Envelope $sourceItem.Envelope -Map $Map -Cache $globalChecks | Where-Object { $_ })) {
                if ($check.kind -eq 'Block') { Set-IbrPlanBlocked -PlanItem $planItem -Reason ([string]$check.message) }
                elseif (-not $planItem.notes.Contains([string]$check.message)) { $planItem.notes.Add([string]$check.message) }
            }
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
    param([string]$RunFolder, [string]$RunId)
    $existing = @(Read-IbrRestoreJournal -RunFolder $RunFolder)
    $last = 0
    foreach ($entry in $existing) { if ([int]$entry.seq -gt $last) { $last = [int]$entry.seq } }
    return [pscustomobject]@{ Path = (Join-Path $RunFolder $script:IbrJournalName); RunId = $RunId; Seq = $last }
}

function Add-IbrJournalEntry {
    param([psobject]$Writer, [hashtable]$Data)
    $Writer.Seq++
    $entry = [ordered]@{ seq = $Writer.Seq; timeUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [Globalization.CultureInfo]::InvariantCulture); runId = $Writer.RunId }
    foreach ($name in @('itemKey', 'typeKey', 'sourceId', 'displayName', 'endpoint', 'operation', 'status', 'targetId', 'reversibility', 'snapshotFile', 'refSeq', 'reconciles', 'httpStatus', 'createResult', 'assignmentKeys', 'message')) {
        if ($Data.ContainsKey($name)) { $entry[$name] = $Data[$name] }
    }
    $line = ConvertTo-IbrJson -InputObject ([pscustomobject]$entry) -Compress
    [IO.File]::AppendAllText($Writer.Path, $line + "`n", [Text.UTF8Encoding]::new($false))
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
    param([object[]]$Assignment, [psobject]$Map, [int[]]$Dropped = @(), [Collections.Generic.List[string]]$Limitations)
    $result = [Collections.Generic.List[object]]::new()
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
    param([string]$RunFolder, [int]$Seq, [psobject]$Type, [string]$TargetId, [string]$Endpoint, $State)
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
    Save-IbrJsonFile -Path (Join-Path $folder $name) -InputObject $document -Confirm:$false
    return ('{0}/{1}' -f $script:IbrSnapshotFolder, $name)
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
    # Restored secret values are encrypted again by Intune and never returned: not comparable.
    foreach ($secret in @(Get-IbrObjectPropertyOrDefault $Envelope.ibr 'secretsIncluded' @())) { $paths.Add(([string]$secret -replace ' \(.*$', '')) }
    foreach ($child in @($Type.children)) { if ([bool](Get-IbrObjectPropertyOrDefault $child 'optional' $false)) { $paths.Add([string]$child.name) } }
    return $paths.ToArray()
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
    # Service timestamps at any depth (expanded categories, apps...) are never written by the restore.
    return @(Compare-IbrObject -ReferenceObject $ExpectedObject -DifferenceObject $ActualObject -Type $Type -IgnorePath $ignore -Normalized $Normalized | Where-Object {
            $addedByService = $_.kind -eq 'Extra' -and $_.path -notmatch '[.\[]' -and ($null -eq $ExpectedObject -or $null -eq $ExpectedObject.PSObject.Properties[[string]$_.path])
            -not $addedByService -and $_.path -notmatch '(^|\.)(createdDateTime|lastModifiedDateTime)$'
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
    if ($null -ne $ExpectedObject) { $differences = @(Get-IbrRestoreDifference -Type $Type -ExpectedObject $ExpectedObject -ActualObject $state.Body -Normalized $normalized) }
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
    $status = if ($undocumented.Count -gt 0) { 'Failed' } elseif ($result.documented.Count -gt 0 -or $Limitation.Count -gt 0) { 'Partial' } else { 'Verified' }
    # Optional @odata.type annotations treated as equivalent are listed, never hidden.
    return [pscustomobject][ordered]@{ status = $status; documented = @($result.documented); undocumented = @($undocumented); normalized = @($normalized) }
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
        [datetime]$Timestamp = [datetime]::UtcNow
    )

    if ($Plan.targetTenantId -ne $Map.TargetTenantId) { throw 'The plan and the map are for different target tenants.' }
    # A value given here applies to every type; otherwise a type's catalog restore.assignmentReads, then the default.
    $delayOverride = $PSBoundParameters.ContainsKey('AssignmentVerifyDelaySeconds')
    $resume = [bool]$ResumeRunFolder
    if ($resume) {
        $runFolder = (Resolve-Path -LiteralPath $ResumeRunFolder -ErrorAction Stop).ProviderPath
        $savedPlan = Read-IbrJsonFile -Path (Join-Path $runFolder $script:IbrPlanName)
        if ([string]$savedPlan.targetTenantId -ne [string]$Plan.targetTenantId) { throw 'The run folder belongs to another target tenant.' }
        $runId = Split-Path -Path $runFolder -Leaf
    }
    else {
        $runId = New-IbrRunId -Timestamp $Timestamp
        $runFolder = Join-Path (Join-Path $RunRoot (Get-IbrSafeFileName -Name $Plan.targetTenantId -MaxLength 120)) $runId
    }
    if (-not $PSCmdlet.ShouldProcess($Plan.targetTenantId, ("Restore {0} object(s)" -f @($Plan.items | Where-Object { $_.action -in $script:IbrWriteActions }).Count))) { return $null }
    [IO.Directory]::CreateDirectory($runFolder) | Out-Null
    if (-not $resume) { Save-IbrJsonFile -Path (Join-Path $runFolder $script:IbrPlanName) -InputObject $Plan -Confirm:$false }
    $journalPath = Join-Path $runFolder $script:IbrJournalName
    if (-not (Test-Path -LiteralPath $journalPath -PathType Leaf)) { [IO.File]::WriteAllText($journalPath, '', [Text.UTF8Encoding]::new($false)) }
    $writer = New-IbrJournalWriter -RunFolder $runFolder -RunId $runId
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
        try {
            $object = Get-IbrMappedObject -Envelope $envelope -Type $type -Map $Map
            if ($Plan.mode -eq 'Copy') {
                $nameProperty = if ($object.PSObject.Properties['displayName']) { 'displayName' } else { 'name' }
                if ($object.PSObject.Properties[$nameProperty]) { $object.$nameProperty = [string]$object.$nameProperty + [string]$Plan.copySuffix }
            }
            $context.Object = $object

            if ($planItem.action -eq 'Create') {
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
                    $inventory = Get-IbrTargetInventory -Catalog $Catalog -Types @($type)
                    $value = Get-IbrMatchValue -InputObject $object -MatchKey @($type.matchKey)
                    $found = @($inventory.Items[[string]$type.key] | Where-Object { $value -and (Get-IbrMatchValue -InputObject $_ -MatchKey @($type.matchKey)) -eq $value })
                    # A name that differs by letter case or spaces is another object: adopted here, a rollback would delete it.
                    if ($found.Count -eq 1 -and -not (Test-IbrExactName (Get-IbrObjectDisplayName $object) (Get-IbrObjectDisplayName $found[0]))) { $found = @() }
                    # A deleted object can still be listed: it is not the one whose creation was interrupted.
                    $found = @($found | Where-Object { (Test-IbrListedObject -Type $type -Object $_).state -ne 'Deleted' })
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
                    $createWritesBefore = Get-IbrGraphWriteAnswerCount
                    $seq = Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CREATE'; status = 'Started'; reversibility = 'ReversibleWithConfirmation' })
                    $createStartSeq = $seq
                    $created = New-IbrTargetObject -Type $type -Body $body -Envelope $envelope -EndpointPath $endpoint -Context $context -Confirm:$false
                    $targetId = Get-IbrPropertyText $created 'id'
                    [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CREATE'; status = 'Succeeded'; targetId = $targetId; reversibility = 'ReversibleWithConfirmation'; refSeq = $seq }))
                    $createStartSeq = 0
                    $result.operations.Add('CREATE')
                }
                else {
                    # Created before the resume (journal, reconciliation or found in the target): the expected object is
                    # prepared as for the creation (adapter BeforeWrite, nothing sent), so the validation compares what was sent.
                    $context.Operation = 'Create'
                    [void](Invoke-IbrAdapterHook -Type $type -Hook 'BeforeWrite' -Arguments @($object, $envelope, $type, $context))
                }
                $result.targetId = $targetId
                if ($Plan.mode -ne 'Copy') { Set-IbrCreatedInRun -Map $Map -Kind ([string]$type.referenceKind) -SourceId $planItem.sourceId -TargetId $targetId -TargetName (Get-IbrObjectDisplayName $object) -TargetType ([string]$type.key) -Confirm:$false }
                $result.expectedObject = $object
            }
            elseif ($planItem.action -eq 'Update') {
                $operation = 'UPDATE'
                $targetId = [string]$planItem.targetId
                $context.TargetId = $targetId
                if ($done.ContainsKey('UPDATE|Succeeded')) { $result.operations.Add('UPDATE (done before resume)') }
                else {
                    $snapshotState = Get-IbrTargetObjectState -Type $type -EndpointPath $endpoint -TargetId $targetId
                    if ($null -eq $snapshotState) { throw 'The target object no longer exists.' }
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
                    $snapshotFile = Save-IbrSnapshot -RunFolder $runFolder -Seq ($writer.Seq + 1) -Type $type -TargetId $targetId -Endpoint $endpoint -State $snapshotState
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
                $wanted = @(Get-IbrMappedAssignment -Assignment @($sourceItem.Assignments) -Map $Map -Dropped @($planItem.droppedAssignments) -Limitations $result.limitations)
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
                        $assignSnapshot = Save-IbrSnapshot -RunFolder $runFolder -Seq ($writer.Seq + 1) -Type $type -TargetId $targetId -Endpoint $endpoint -State $snapshotState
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
                $createdSeq = Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CREATE'; status = 'Succeeded'; targetId = $createdId; reversibility = 'ReversibleWithConfirmation'; refSeq = $createStartSeq; message = 'Created; a later write of the creation failed (next entry).' })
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
    }

    # Deferred operations (app relationships) once every object exists.
    foreach ($result in @($results.Values | Where-Object { $_.status -eq 'Succeeded' -and $_.action -in @('Create', 'Update') })) {
        $sourceItem = $sourceByKey[$result.key]
        if (-not (Test-IbrAdapterHook -Type $sourceItem.Type -Hook 'Deferred')) { continue }
        $deferredReferences = @($sourceItem.Envelope.ibr.references | Where-Object { (Test-IbrDeferredReferencePath -Path ([string]$_.path) -Type $sourceItem.Type) -and -not ([string]$_.path).StartsWith('navigation:') })
        if ($deferredReferences.Count -eq 0) { continue }
        $alreadyDone = @($previous | Where-Object { $_.itemKey -eq $result.key -and $_.operation -eq 'RELATIONSHIP' -and $_.status -eq 'Succeeded' }).Count -gt 0
        if ($alreadyDone) { continue }
        $common = @{ itemKey = $result.key; typeKey = $result.typeKey; sourceId = $result.sourceId; displayName = $result.displayName; endpoint = $result.endpoint }
        $context = @{ MapId = $mapId; Limitations = $result.limitations; Object = $result.expectedObject; EndpointPath = $result.endpoint; TargetId = $result.targetId; Operation = 'Deferred' }
        $seq = Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'RELATIONSHIP'; status = 'Started'; targetId = $result.targetId; reversibility = 'ManualOnly' })
        try {
            [void](Invoke-IbrAdapterHook -Type $sourceItem.Type -Hook 'Deferred' -Arguments @($sourceItem.Envelope, $sourceItem.Type, $context))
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

    $report = Save-IbrRestoreReport -RunFolder $runFolder -RunId $runId -Plan $Plan -Result @($results.Values) -Resumed $resume
    Export-IbrReferenceMap -Map $Map -Path (Join-Path $runFolder $script:IbrRunMappingName) -Confirm:$false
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
        the run are deleted (confirmation per object), updated objects and assignments are put
        back from their snapshots. Relationships are listed for a manual check.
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
    if ($selectedSeq.Count -gt 0) {
        $check = Test-IbrRollbackSelection -Model @(Get-IbrRollbackSelectionModel -RunFolder $folder) -Seq $selectedSeq
        if (-not $check.Valid) { throw ('Rollback selection refused: ' + ($check.Problems -join ' ')) }
    }
    $journal = @(Get-IbrRollbackJournal -RunFolder $folder)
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
        $common = @{ itemKey = [string]$entry.itemKey; typeKey = [string]$entry.typeKey; sourceId = [string]$entry.sourceId; displayName = [string]$entry.displayName; endpoint = [string]$entry.endpoint; targetId = [string]$entry.targetId; refSeq = $entrySeq }
        if ($operation -eq 'RELATIONSHIP') { $outcome.status = 'ManualOnly'; $outcome.message = 'App relationships are not rolled back automatically: check them in the target.'; continue }
        $description = switch ($operation) { 'CREATE' { 'Delete the object created by the restore' } 'UPDATE' { 'Put back the object as it was before the restore' } default { 'Put back the assignments as they were before the restore' } }
        if (-not $PSCmdlet.ShouldProcess(('{0} {1} ({2})' -f $entry.typeKey, $entry.displayName, $entry.targetId), $description)) { $outcome.status = 'NotConfirmed'; continue }
        $rollbackOperation = 'ROLLBACK_' + $operation
        [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = $rollbackOperation; status = 'Started' }))
        try {
            switch ($operation) {
                'CREATE' {
                    if (Test-IbrUnassignBeforeDelete -Type $type) {
                        $unassignWaits = [int[]]@(for ($index = 1; $index -lt $VerifyAttempts; $index++) { $VerifyDelaySeconds })
                        Remove-IbrRestoredAssignment -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Journal $journal -Writer $writer -Common $common -ReadWait $unassignWaits
                    }
                    try { Remove-IbrTargetObject -Type $type -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Confirm:$false }
                    catch { if ((Get-IbrGraphErrorStatus -ErrorRecord $_) -ne 404) { throw } }
                    [void]$deleted.Add([string]$entry.targetId)
                }
                'UPDATE' {
                    $snapshot = Read-IbrJsonFile -Path (Join-Path $folder ([string]$entry.snapshotFile))
                    $envelope = [pscustomobject]@{ ibr = [pscustomobject]@{ typeKey = $type.key; sourceId = [string]$entry.targetId; references = @(); navigationReferences = @(); flags = @(); secretsNotExported = @() }; object = $snapshot.object }
                    $context = @{ MapId = { param($Kind, $Id) [void]$Kind; $Id }; Limitations = [Collections.Generic.List[string]]::new(); Object = $snapshot.object }
                    $body = ConvertTo-IbrWriteBody -InputObject $snapshot.object -Type $type -Operation Update -EndpointPath ([string]$entry.endpoint)
                    Update-IbrTargetObject -Type $type -Body $body -Envelope $envelope -EndpointPath ([string]$entry.endpoint) -TargetId ([string]$entry.targetId) -Context $context -Confirm:$false
                }
                'ASSIGN' {
                    $snapshot = Read-IbrJsonFile -Path (Join-Path $folder ([string]$entry.snapshotFile))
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
        if ($operation -in @('UPDATE', 'ASSIGN') -and $createSeqOf.ContainsKey($target) -and [int]$createSeqOf[$target] -lt $entrySeq) { $coveredBy = [int]$createSeqOf[$target] }
        $covers = @(if ($operation -eq 'CREATE') { $operations | Where-Object { [string]$_.operation -in @('UPDATE', 'ASSIGN') -and [string]$_.targetId -eq $target -and [int]$_.seq -gt $entrySeq } | ForEach-Object { [int]$_.seq } })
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
    'Get-IbrPlanWritePattern', 'Test-IbrSettingDefinitionAvailability', 'Assert-IbrSettingDefinition', 'Get-IbrDocumentedRestorePath',
    'Get-IbrPlanChangePreview', 'Get-IbrPlanAssignmentNote', 'Get-IbrRollbackPreview', 'Get-IbrRollbackWritePattern', 'Get-IbrRollbackSelectionModel', 'Test-IbrRollbackSelection',
    'Import-IbrRestoreSource', 'New-IbrRestorePlan', 'Invoke-IbrRestorePlan', 'Invoke-IbrRestoreRollback',
    'Read-IbrRestoreJournal', 'Get-IbrMappedObject', 'Get-IbrRestoreDifference', 'Test-IbrRestoredItem', 'Test-IbrCollectionODataType',
    'Get-IbrRollbackVerificationState', 'Add-IbrRollbackReconciliation', 'Add-IbrCreateReconciliation', 'Get-IbrRestoreRunList', 'Open-IbrBackupSource'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA/3mDjHp861aAu
# 0PhW5eXmEDDXFsWSU5OoHto+iOLeIqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEICyA3jV+IoYJjIs75SFfbMhxBTIDbV1tYsYzSyJfzFH7MA0GCSqG
# SIb3DQEBAQUABIIBgAFshXD+cYMSLvGLfa7zbm5Mvb3gSMUHTaBpo08szITZVNpr
# QxAK3pFfAektksGM9IvBIsfSsVt9xNKftjAuqnGu6bHHS0E7CfcKdmmEq7LlKkRv
# /pnMtDRMUJm2K/DHyOAXP1elPl+VwZNDUyqrL30BJdgtZmS+gUWUFimnNZOH7ae7
# ymBQpuwwpbwiT3jv0nFy1MTfn691UoZWHWS4+JbxVTztB4D0sgMB2Wth64z1Ws5q
# MER7dOp+Lk2xZPzdSkHRVVqArcaRUeLNiRdhZ4HABPUSGiYQFPePxrdw9SMpz88R
# MY16OVXCFixsPJvF7mUuwlNx4WMsR1HaGRYYJ3UFAlB8seDfxThHubBrbETrtjnX
# kb5NZh13OpawjKJPi5d2LWtwg6tCROMSsZOKITNeUBBCWDH5LU2WmiALgRCVpinQ
# eG+gQUqHRVau8zag07Gt+AQDIGptwKhYBEkE1Xyzfog9oU085KcS47i840RrttSb
# V2XzQjTNxsb2vzvL2qGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MDdaMC8GCSqGSIb3DQEJBDEiBCAvp15OkDsQZo9yxPaR7OaSEgzYN2QA1YIBqS/k
# pMxz8jANBgkqhkiG9w0BAQEFAASCAgCb8YKvSD9PeQS58qwH5B66+FYmxa3aMjDD
# Efih4kEmhv3GM7eozuaj+AeLcpxElUsf433brJsT4VbA7qNLvBHvLAgIxqzr+egc
# N5fm99T1qiz2QF+lTgo5OnHKDCtWTOINu6x6YrDF1TL4K/ZkcwWWBq64VgAJYVwb
# 1E+cr+Kod3XynnwpRsSjsIXbRio8B8ZApPhXFWofv8FOoyK76YWAVnRqXSM0Ds0P
# V4IrAKnVvQGIPF6qRqb5CfmZXX/lAMyfzn4kEAH1HUqWLLbXxReSPI6uagqWMO88
# FdhRU8zwW7t6ved6IIKvF4O4K5bOxV/0Vnsw1+v+htnI8vhwR1zcvKzT3ktob8XX
# AEtNLhBMKjXLybanOBO87gra/dmov6ncgeJ5B8ry7UQ79crOiMQXZEwkFSpMeQMb
# 9M6OL4y+pqlqA2OpaSWqvkrsloEYBGYkr602iTbZWw5uc5X9AGXZhsgeZ4zfiS6W
# b8u6ywdTSk3SKv8IWBdqP8vDWJLX2M17NlDWQo2+hgX7KMU7QDndE5tkfmLxEu+5
# 9GFicANKoCPmTbeUTkNU86RjHPDXKXtExa/wsajqZkLIBTTg6LtBLawowButKi1L
# gOoCNZ51CXEadxmQk4Uv6giPkgjOrtUDOTAqiwtiUTa49VY4VcI5nbNHxWxwvzJH
# H//fw5G5kg==
# SIG # End signature block
