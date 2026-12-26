#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - reference mapping between a backup and a target tenant.

.DESCRIPTION
    Builds the map used by the restore plan and by the reference rewrite:
      - Intune objects: same tenant by id, otherwise by the catalog match key (or the name for
        objects that are only referenced); several candidates make the entry Ambiguous;
      - Entra groups: same tenant by id; another tenant by display name, then compared on
        mailNickname, securityEnabled, mailEnabled and groupTypes (groups are never created);
      - global kinds (Microsoft templates, ADMX definitions, the Default scope tag 0): same id;
      - a mapping file can force entries (method Manual); they are checked against the target;
      - an object found in a list is read by its id when a plan uses it: Intune can still list an object
        that was just deleted (Confirm-IbrMapEntry);
      - same tenant: an object the list does not show is read by its own id (method ObjectId);
      - an object the list of the target does not show (Intune lists can lag minutes behind a
        creation) is looked up in the restore journals of the run root (method Journal): a creation
        that succeeded and was not rolled back, read again by its id and checked (type, match key).
        A creation whose outcome is unknown, or a journal that is damaged or incoherent, makes the
        entry Unconfirmed: the plan never creates such an object again.
    Entry status: Mapped, PendingCreate (created by the run), Missing, Ambiguous, Unconfirmed.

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
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Seal.psm1') -Scope Local

$script:IbrMappingSchemaVersion = 1
$script:IbrDefaultScopeTagId = '0'
$script:IbrGroupSelect = 'id,displayName,mailNickname,securityEnabled,mailEnabled,groupTypes,membershipRule'

#region Match values

function Get-IbrMatchValue {
    <#
    .SYNOPSIS
        Returns the normalized match value of an object for the catalog match key
        (case-insensitive, arrays sorted). Empty when no key property has a value. With -Endpoint,
        an @odata.type that Graph omits on an object read from a typed collection (app protection:
        iosManagedAppProtections, global-run11 and global-run12) is the type the collection fixes.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()]$InputObject, [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$MatchKey, [AllowEmptyString()][string]$Endpoint = '')

    $parts = [Collections.Generic.List[string]]::new()
    $hasValue = $false
    foreach ($key in $MatchKey) {
        $text = ''
        foreach ($entry in @(Get-IbrPathValue -InputObject $InputObject -Path $key)) {
            $value = $entry.Value
            if ($value -is [Collections.IList]) { $text = (@($value | ForEach-Object { ([string]$_).Trim().ToLowerInvariant() } | Sort-Object) -join ',') }
            elseif ($null -ne $value) { $text = ([string]$value).Trim().ToLowerInvariant() }
        }
        if (-not $text -and $key -eq '@odata.type' -and $Endpoint) {
            $segment = ($Endpoint.Split('?')[0].TrimEnd('/') -split '/')[-1]
            if ($segment -match '^[A-Za-z0-9]+s$') { $text = ('#microsoft.graph.' + $segment.Substring(0, $segment.Length - 1)).ToLowerInvariant() }
        }
        if ($text) { $hasValue = $true }
        $parts.Add(('{0}={1}' -f $key, $text))
    }
    if (-not $hasValue) { return '' }
    return ($parts -join '|')
}

#endregion

#region Target inventory

function Get-IbrTargetInventory {
    <#
    .SYNOPSIS
        Lists the objects of the given catalog types in the connected target tenant (list
        level only). Returns Items (type key -> objects) and Errors (type key -> message).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Catalog, [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Types)

    $items = @{}
    $errors = @{}
    foreach ($type in $Types) { $items[[string]$type.key] = [Collections.Generic.List[object]]::new() }
    if ($Types.Count -eq 0) { return [pscustomobject]@{ Items = $items; Errors = $errors } }
    foreach ($group in @(Get-IbrEndpointGroup -Catalog $Catalog -SelectedTypes $Types)) {
        try { $listItems = @(Get-IbrEndpointItem -Group $group -Step ('Target list ' + $group.Path)) }
        catch {
            foreach ($type in $group.Selected) { $errors[[string]$type.key] = $_.Exception.Message }
            continue
        }
        $selected = @($group.Selected | ForEach-Object { [string]$_.key })
        foreach ($listItem in $listItems) {
            $claims = @($group.Types | Where-Object { Test-IbrPartitionMatch -Type $_ -Item $listItem })
            if ($claims.Count -ne 1 -or [string]$claims[0].key -notin $selected) { continue }
            $listItem | Add-Member -NotePropertyName '__ibrEndpoint' -NotePropertyValue $group.Path -Force
            $items[[string]$claims[0].key].Add($listItem)
        }
    }
    return [pscustomobject]@{ Items = $items; Errors = $errors }
}

function Get-IbrInventoryItem {
    param([psobject]$Inventory, [string[]]$TypeKey)
    $result = [Collections.Generic.List[object]]::new()
    foreach ($key in $TypeKey) {
        if ($Inventory.Items.ContainsKey($key)) { foreach ($item in $Inventory.Items[$key]) { $result.Add([pscustomobject]@{ TypeKey = $key; Object = $item }) } }
    }
    return $result.ToArray()
}

#endregion

#region Map

function New-IbrMapEntry {
    param([string]$Kind, [string]$SourceId, [string]$SourceName)
    return [pscustomobject][ordered]@{
        kind       = $Kind
        sourceId   = $SourceId
        sourceName = $SourceName
        targetId   = ''
        targetName = ''
        targetType = ''
        method     = 'None'
        status     = 'Missing'
        candidates = 0
        reason     = ''
    }
}

function Set-IbrMapResult {
    param($Entry, [string]$Status, [string]$Method = 'None', [string]$TargetId = '', [string]$TargetName = '', [string]$TargetType = '', [int]$Candidates = 0, [string]$Reason = '')
    $Entry.status = $Status
    $Entry.method = $Method
    $Entry.targetId = $TargetId
    $Entry.targetName = $TargetName
    $Entry.targetType = $TargetType
    $Entry.candidates = $Candidates
    $Entry.reason = $Reason
}

function Test-IbrExactName {
    <#
    .SYNOPSIS
        True when two names are identical, letter case and spaces included. The match value ignores
        both; Intune keeps such names apart (VALIDATION-MATRIX 6.40), so a match that differs only
        so is never used without a choice of the operator.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowNull()][AllowEmptyString()][string]$Name, [AllowNull()][AllowEmptyString()][string]$Other)
    return [string]::Equals($Name, $Other, [StringComparison]::Ordinal)
}

function Find-IbrInventoryMatch {
    <#
    .SYNOPSIS
        Finds the target object of a source object: id in the same tenant, then match value
        (source object known) or display name (only a referenced name is known).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Inventory,
        [Parameter(Mandatory = $true)][object[]]$Types,
        [Parameter(Mandatory = $true)]$Entry,
        $SourceObject,
        [bool]$SameTenant,
        # Receives the rows of the inventory the result comes from.
        [AllowNull()][AllowEmptyCollection()][Collections.Generic.List[object]]$Found = $null
    )

    $candidates = @(Get-IbrInventoryItem -Inventory $Inventory -TypeKey @($Types | ForEach-Object { [string]$_.key }))
    if ($SameTenant) {
        $byId = @($candidates | Where-Object { (Get-IbrPropertyText $_.Object 'id') -eq $Entry.sourceId })
        if ($byId.Count -ge 1) {
            if ($null -ne $Found) { foreach ($row in $byId) { $Found.Add($row) } }
            Set-IbrMapResult -Entry $Entry -Status Mapped -Method Id -TargetId $Entry.sourceId -TargetName (Get-IbrObjectDisplayName $byId[0].Object) -TargetType $byId[0].TypeKey -Candidates 1
            return
        }
    }
    $sameKey = @()
    if ($null -ne $SourceObject) {
        $type = @($Types | Where-Object { $_.key -eq (Get-IbrPropertyText $SourceObject '__ibrTypeKey') }) | Select-Object -First 1
        if ($null -eq $type) { $type = $Types[0] }
        $value = Get-IbrMatchValue -InputObject $SourceObject -MatchKey @($type.matchKey)
        if ($value) { $sameKey = @($candidates | Where-Object { $_.TypeKey -eq [string]$type.key -and (Get-IbrMatchValue -InputObject $_.Object -MatchKey @($type.matchKey) -Endpoint $(if ($_.Object.PSObject.Properties['__ibrEndpoint']) { [string]$_.Object.__ibrEndpoint } else { '' })) -eq $value }) }
    }
    elseif ($Entry.sourceName) {
        $sameKey = @($candidates | Where-Object { (Get-IbrObjectDisplayName $_.Object) -eq $Entry.sourceName })
    }
    else {
        Set-IbrMapResult -Entry $Entry -Status Missing -Reason 'The name of the referenced object is not in the backup.'
        return
    }
    if ($null -ne $Found) { foreach ($row in $sameKey) { $Found.Add($row) } }
    $sourceName = if ($null -ne $SourceObject) { Get-IbrObjectDisplayName $SourceObject } else { [string]$Entry.sourceName }
    if ($sameKey.Count -eq 1 -and -not (Test-IbrExactName $sourceName (Get-IbrObjectDisplayName $sameKey[0].Object))) {
        Set-IbrMapResult -Entry $Entry -Status Ambiguous -Candidates 1 -Reason ("The target has '{0}', the backup has '{1}': the names differ only by letter case or spaces. Choose the object in the mapping file if it is the same one." -f (Get-IbrObjectDisplayName $sameKey[0].Object), $sourceName)
    }
    elseif ($sameKey.Count -eq 1) {
        Set-IbrMapResult -Entry $Entry -Status Mapped -Method Name -TargetId (Get-IbrPropertyText $sameKey[0].Object 'id') -TargetName (Get-IbrObjectDisplayName $sameKey[0].Object) -TargetType $sameKey[0].TypeKey -Candidates 1
    }
    elseif ($sameKey.Count -gt 1) {
        Set-IbrMapResult -Entry $Entry -Status Ambiguous -Candidates $sameKey.Count -Reason ("{0} objects of the target have the same name and match key." -f $sameKey.Count)
    }
    else {
        Set-IbrMapResult -Entry $Entry -Status Missing -Reason 'No object with this name in the target.'
    }
}

function Get-IbrGroupComparison {
    param($Source, $Target)
    $differences = [Collections.Generic.List[string]]::new()
    # Graph compares displayName without letter case: a near twin is never the same group.
    if (-not (Test-IbrExactName ([string]$Source.displayName) ([string](Get-IbrPropertyText $Target 'displayName')))) { $differences.Add('displayName') }
    if (([string]$Source.mailNickname).ToLowerInvariant() -ne ([string](Get-IbrPropertyText $Target 'mailNickname')).ToLowerInvariant()) { $differences.Add('mailNickname') }
    if ([bool]$Source.securityEnabled -ne ((Get-IbrPropertyText $Target 'securityEnabled') -eq 'True')) { $differences.Add('securityEnabled') }
    if ([bool]$Source.mailEnabled -ne ((Get-IbrPropertyText $Target 'mailEnabled') -eq 'True')) { $differences.Add('mailEnabled') }
    $sourceTypes = (@($Source.groupTypes) | Where-Object { $_ } | Sort-Object) -join ','
    $targetTypes = (@(Get-IbrPathValue -InputObject $Target -Path 'groupTypes[]' | ForEach-Object { [string]$_.Value }) | Sort-Object) -join ','
    if ($sourceTypes -ne $targetTypes) { $differences.Add('groupTypes') }
    return $differences.ToArray()
}

function Resolve-IbrGroupEntry {
    <#
    .SYNOPSIS
        Maps a source group to a target group by display name and compares its properties.
        Groups are never created.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Entry, $SourceGroup)

    if ($null -eq $SourceGroup -or (Get-IbrPropertyText $SourceGroup 'resolved') -ne 'True') {
        Set-IbrMapResult -Entry $Entry -Status Missing -Reason 'The group name was not resolved at backup time (deleted or not visible).'
        return
    }
    $name = [string]$SourceGroup.displayName
    $filter = "displayName eq '{0}'" -f $name.Replace("'", "''")
    $uri = '/groups?$filter={0}&$select={1}' -f [Uri]::EscapeDataString($filter), $script:IbrGroupSelect
    $candidates = @(Get-IbrGraphCollection -Uri $uri -Api 'v1.0' -Step ('Group ' + $name))
    if ($candidates.Count -eq 0) {
        Set-IbrMapResult -Entry $Entry -Status Missing -Reason 'No group with this name in the target. Groups are never created: create it or map it in the mapping file.'
        return
    }
    $exact = @($candidates | Where-Object { @(Get-IbrGroupComparison -Source $SourceGroup -Target $_).Count -eq 0 })
    if ($candidates.Count -eq 1 -and -not (Test-IbrExactName $name ([string]$candidates[0].displayName))) {
        Set-IbrMapResult -Entry $Entry -Status Ambiguous -Candidates 1 -Reason ("The target has the group '{0}', the backup has '{1}': the names differ only by letter case or spaces. Choose the group in the mapping file if it is the same one." -f [string]$candidates[0].displayName, $name)
    }
    elseif ($candidates.Count -eq 1) {
        $differences = @(Get-IbrGroupComparison -Source $SourceGroup -Target $candidates[0])
        $method = if ($differences.Count -eq 0) { 'NameAndProperties' } else { 'Name' }
        $reason = if ($differences.Count -gt 0) { 'Same name, different properties: ' + ($differences -join ', ') } else { '' }
        Set-IbrMapResult -Entry $Entry -Status Mapped -Method $method -TargetId ([string]$candidates[0].id) -TargetName ([string]$candidates[0].displayName) -TargetType 'Group' -Candidates 1 -Reason $reason
    }
    elseif ($exact.Count -eq 1) {
        Set-IbrMapResult -Entry $Entry -Status Mapped -Method NameAndProperties -TargetId ([string]$exact[0].id) -TargetName ([string]$exact[0].displayName) -TargetType 'Group' -Candidates $candidates.Count -Reason ("{0} groups have this name; the one with the same properties was chosen." -f $candidates.Count)
    }
    else {
        Set-IbrMapResult -Entry $Entry -Status Ambiguous -Candidates $candidates.Count -Reason ("{0} groups of the target have this name. Choose one in the mapping file." -f $candidates.Count)
    }
}

function Get-IbrImportedRegisterFolder {
    param([Parameter(Mandatory = $true)][string]$RunRoot, [Parameter(Mandatory = $true)][string]$TargetTenantId)
    return (Join-Path (Join-Path $RunRoot (Get-IbrSafeFileName -Name $TargetTenantId -MaxLength 120)) 'registers')
}

function Read-IbrImportedRegister {
    <#
    .SYNOPSIS
        Runs of the registers imported by this Windows account for a target tenant. The registers imported
        by another account are left out, with a warning. One that changed after its import stops the
        restore plan; with -ProblemSink (backup) it is reported there.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunRoot, [Parameter(Mandatory = $true)][string]$TargetTenantId, [AllowNull()][Collections.Generic.List[object]]$ProblemSink = $null)
    $folder = Get-IbrImportedRegisterFolder -RunRoot $RunRoot -TargetTenantId $TargetTenantId
    if (-not (Test-Path -LiteralPath $folder -PathType Container)) { return }
    foreach ($file in @(Get-ChildItem -LiteralPath $folder -Filter '*.json' -File | Sort-Object Name)) {
        $state = 'Altered'
        $register = $null
        try {
            $stored = Read-IbrJsonFile -Path $file.FullName
            $id = [string](Get-IbrPropertyText $stored 'registerId')
            $keyId = [string](Get-IbrPropertyText $stored 'keyId')
            $text = [string](Get-IbrPropertyText $stored 'register')
            # The name carries the key: changing the key inside the file does not make it the register of somebody else.
            if ($file.Name -ceq ('{0}.{1}.json' -f $id, $keyId)) {
                $state = Test-IbrSealedText -Name ('register|{0}|{1}' -f $TargetTenantId.ToLowerInvariant(), $id) -Text $text -KeyId $keyId -Seal ([string](Get-IbrPropertyText $stored 'seal'))
                if ($state -eq 'Valid') { $register = ConvertFrom-IbrJson -Json $text }
            }
        }
        catch { $state = 'Altered' }
        if ($state -eq 'OtherKey') { Write-IbrLog ('Imported register {0} not used: it was imported by another Windows account. Import the register again with this account.' -f $file.Name) -Level WARN; continue }
        if ($state -ne 'Valid') {
            $message = 'the imported register {0} is damaged or changed after its import: delete this file and import the register again' -f $file.FullName
            if ($null -eq $ProblemSink) { throw ('Restore plan stopped: {0}. Nothing was written.' -f $message) }
            $ProblemSink.Add([pscustomobject]@{ RunId = ''; Kind = 'Untrusted'; Key = ''; Message = $message })
            continue
        }
        foreach ($run in @($register.runs)) { $run }
    }
}

function Read-IbrJournalCreateEvidence {
    <#
    .SYNOPSIS
        Reads the restore journals of a target tenant under a run root and returns, per
        'TypeKey|SourceId', what they prove about the creations: Succeeded (target id, rollback
        state), Unknown (a CREATE started without a recorded outcome) and Untrusted (a run whose
        journal or plan is damaged or incoherent). Copy runs and runs of another source tenant
        are ignored. Journals are only read, never changed. The imported registers are read too: for a
        run known twice, the latest state is used, and a local run that is not trusted stays so.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$RunRoot,
        [Parameter(Mandatory = $true)][string]$TargetTenantId,
        [string]$SourceTenantId = '',
        # Also read Copy runs (the backup needs every object a restore created; the restore match does not).
        [switch]$IncludeCopy,
        # Receives one entry per problem (RunId, Kind Untrusted or Unknown, Message).
        [AllowNull()][Collections.Generic.List[object]]$ProblemSink = $null,
        # Receives the runs with what they prove, for the portable register.
        [AllowNull()][Collections.Generic.List[object]]$RecordSink = $null
    )
    $evidence = @{}
    $get = {
        param([string]$Key)
        if (-not $evidence.ContainsKey($Key)) { $evidence[$Key] = [pscustomobject]@{ Succeeded = [Collections.Generic.List[object]]::new(); Unknown = [Collections.Generic.List[string]]::new(); Untrusted = [Collections.Generic.List[string]]::new() } }
        return $evidence[$Key]
    }
    $newItem = {
        param([string]$Key, [string]$State, [string]$Message)
        [pscustomobject][ordered]@{ key = $Key; state = $State; message = $Message; seq = 0; targetId = ''; displayName = ''; rollback = ''; createdUtc = ''; copySuffix = ''; endpoint = '' }
    }
    $records = [Collections.Generic.List[object]]::new()
    $tenantFolder = Join-Path $RunRoot (Get-IbrSafeFileName -Name $TargetTenantId -MaxLength 120)
    if (-not $RunRoot -or -not (Test-Path -LiteralPath $tenantFolder -PathType Container)) { return $evidence }
    foreach ($folder in @(Get-ChildItem -LiteralPath $tenantFolder -Directory | Sort-Object Name)) {
        $journalPath = Join-Path $folder.FullName 'journal.jsonl'
        if (-not (Test-Path -LiteralPath $journalPath -PathType Leaf)) { continue }
        $runId = $folder.Name
        $items = [Collections.Generic.List[object]]::new()
        $problems = [Collections.Generic.List[string]]::new()
        $plan = $null
        $planPath = Join-Path $folder.FullName 'plan.json'
        if (Test-Path -LiteralPath $planPath -PathType Leaf) { try { $plan = Read-IbrJsonFile -Path $planPath } catch { $plan = $null } }
        if ($null -eq $plan) { $problems.Add('its plan.json is missing or unreadable') }
        else {
            if ([string](Get-IbrPropertyText $plan 'mode') -eq 'Copy' -and -not $IncludeCopy) { continue }
            if ($SourceTenantId -and (Get-IbrPropertyText $plan 'sourceTenantId') -and (Get-IbrPropertyText $plan 'sourceTenantId') -ne $SourceTenantId) { continue }
            if ((Get-IbrPropertyText $plan 'targetTenantId') -ne $TargetTenantId) { $problems.Add('its plan names another target tenant') }
        }
        if (Test-IbrRunSealEnabled) {
            $seal = Test-IbrRunSeal -RunFolder $folder.FullName -JournalOnly
            if ($seal.State -eq 'Altered') { $problems.Add(('its seal shows that it changed after the tool wrote it: {0}' -f $seal.Message)) }
        }
        $copySuffix = if ($null -ne $plan -and [string](Get-IbrPropertyText $plan 'mode') -eq 'Copy') { [string](Get-IbrPropertyText $plan 'copySuffix') } else { '' }
        $entries = [Collections.Generic.List[object]]::new()
        $lines = @([IO.File]::ReadAllLines($journalPath) | Where-Object { $_.Trim() })
        for ($index = 0; $index -lt $lines.Count; $index++) {
            try { $entries.Add((ConvertFrom-IbrJson -Json $lines[$index])) }
            catch { if ($index -lt $lines.Count - 1) { $problems.Add(('journal line {0} is damaged' -f ($index + 1))) } }
        }
        $bySeq = @{}
        $expectedSeq = 1
        foreach ($entry in $entries) {
            $seq = [int](Get-IbrPropertyText $entry 'seq')
            if ($seq -ne $expectedSeq) { $problems.Add(('journal seq {0} found where {1} was expected' -f $seq, $expectedSeq)) }
            $expectedSeq = $seq + 1
            if ((Get-IbrPropertyText $entry 'runId') -ne $runId) { $problems.Add(('journal seq {0} belongs to another run' -f $seq)) }
            $typeKey = Get-IbrPropertyText $entry 'typeKey'; $sourceId = Get-IbrPropertyText $entry 'sourceId'; $itemKey = Get-IbrPropertyText $entry 'itemKey'
            if ($itemKey -and $itemKey -ne ('{0}|{1}' -f $typeKey, $sourceId)) { $problems.Add(('journal seq {0}: itemKey does not match its type and source id' -f $seq)) }
            $bySeq[$seq] = $entry
        }
        foreach ($entry in $entries) {
            $refSeq = Get-IbrPropertyText $entry 'refSeq'
            if (-not $refSeq) { continue }
            $referenced = $bySeq[[int]$refSeq]
            $operation = [string](Get-IbrPropertyText $entry 'operation')
            if ($null -eq $referenced -or [int]$refSeq -ge [int](Get-IbrPropertyText $entry 'seq') -or (Get-IbrPropertyText $referenced 'itemKey') -ne (Get-IbrPropertyText $entry 'itemKey')) { $problems.Add(('journal seq {0} refers to seq {1}, which does not match' -f (Get-IbrPropertyText $entry 'seq'), $refSeq)); continue }
            if ($operation -eq 'ROLLBACK_CREATE' -and (Get-IbrPropertyText $referenced 'targetId') -ne (Get-IbrPropertyText $entry 'targetId')) { $problems.Add(('journal seq {0}: the rollback names another object than the creation seq {1}' -f (Get-IbrPropertyText $entry 'seq'), $refSeq)) }
            if ($operation -eq 'CREATE' -and (Get-IbrPropertyText $entry 'status') -eq 'Succeeded' -and -not (Get-IbrPropertyText $entry 'targetId')) { $problems.Add(('journal seq {0}: a creation that succeeded has no target id' -f (Get-IbrPropertyText $entry 'seq'))) }
        }
        $stateUtc = ''
        foreach ($entry in $entries) { $time = [string](Get-IbrPropertyText $entry 'timeUtc'); if ([string]::CompareOrdinal($time, $stateUtc) -gt 0) { $stateUtc = $time } }
        $records.Add([pscustomobject][ordered]@{
                runId = $runId; sourceTenantId = [string]$(if ($null -ne $plan) { Get-IbrPropertyText $plan 'sourceTenantId' }); copy = [bool]($null -ne $plan -and [string](Get-IbrPropertyText $plan 'mode') -eq 'Copy')
                stateUtc = $stateUtc; items = $items
            })
        if ($problems.Count -gt 0) {
            $reason = ('restore run {0} cannot be trusted: {1}' -f $runId, ($problems -join '; '))
            $keys = [Collections.Generic.HashSet[string]]::new()
            if ($null -ne $plan) { foreach ($item in @($plan.items)) { if ([string]$item.action -eq 'Create') { [void]$keys.Add([string]$item.key) } } }
            foreach ($entry in $entries) { if ((Get-IbrPropertyText $entry 'operation') -eq 'CREATE') { [void]$keys.Add(('{0}|{1}' -f (Get-IbrPropertyText $entry 'typeKey'), (Get-IbrPropertyText $entry 'sourceId'))) } }
            foreach ($key in $keys) { $items.Add((& $newItem $key 'Untrusted' $reason)) }
            if (-not $keys.Count -and $null -ne $ProblemSink) { $ProblemSink.Add([pscustomobject]@{ RunId = $runId; Kind = 'Untrusted'; Key = ''; Message = $reason }) }
            Write-IbrLog ('Journal matching: ' + $reason) -Level WARN
            continue
        }
        foreach ($started in @($entries | Where-Object { (Get-IbrPropertyText $_ 'operation') -eq 'CREATE' -and (Get-IbrPropertyText $_ 'status') -eq 'Started' })) {
            $startSeq = [int](Get-IbrPropertyText $started 'seq')
            $key = '{0}|{1}' -f (Get-IbrPropertyText $started 'typeKey'), (Get-IbrPropertyText $started 'sourceId')
            $itemKey = [string](Get-IbrPropertyText $started 'itemKey')
            $linked = @($entries | Where-Object { (Get-IbrPropertyText $_ 'refSeq') -eq [string]$startSeq -and (Get-IbrPropertyText $_ 'operation') -in @('CREATE', 'RECONCILE_CREATE') -and (Get-IbrPropertyText $_ 'status') -ne 'Started' })
            if ($linked.Count -eq 0) {
                # Journals written before refSeq was recorded on every outcome: the next CREATE entry of the same item.
                $linked = @($entries | Where-Object { [int](Get-IbrPropertyText $_ 'seq') -gt $startSeq -and (Get-IbrPropertyText $_ 'itemKey') -eq $itemKey -and (Get-IbrPropertyText $_ 'operation') -eq 'CREATE' } | Select-Object -First 1 | Where-Object { (Get-IbrPropertyText $_ 'status') -ne 'Started' -and -not (Get-IbrPropertyText $_ 'refSeq') })
            }
            # A reconciliation, made after a check outside the tool, decides; otherwise the outcome the run recorded.
            $outcome = @($linked | Where-Object { (Get-IbrPropertyText $_ 'operation') -eq 'RECONCILE_CREATE' }) | Select-Object -Last 1
            if ($null -eq $outcome) { $outcome = @($linked | Where-Object { (Get-IbrPropertyText $_ 'operation') -eq 'CREATE' }) | Select-Object -Last 1 }
            if ($null -eq $outcome) { $items.Add((& $newItem $key 'Unknown' (('restore run {0}: the creation seq {1} was sent but its outcome is not recorded; reconcile it first' -f $runId, $startSeq)))); continue }
            $status = [string](Get-IbrPropertyText $outcome 'status')
            if ($status -eq 'NotCreated') { continue }
            if ($status -eq 'Failed') {
                $result = [string](Get-IbrPropertyText $outcome 'createResult')
                if ($result -eq 'NotCreated' -or (-not $result -and [string](Get-IbrPropertyText $outcome 'message') -match ' refused: ')) { continue }
                $items.Add((& $newItem $key 'Unknown' (('restore run {0}: the creation seq {1} failed without proof that nothing was created (HTTP {2}); reconcile it first' -f $runId, $startSeq, $(if (Get-IbrPropertyText $outcome 'httpStatus') { Get-IbrPropertyText $outcome 'httpStatus' } else { 'status unknown' })))))
                continue
            }
            if ($status -notin @('Succeeded', 'Created')) { $items.Add((& $newItem $key 'Unknown' (('restore run {0}: the creation seq {1} has the unexpected outcome {2}' -f $runId, $startSeq, $status)))); continue }
            $createSeq = [string](Get-IbrPropertyText $outcome 'seq')
            $rollbacks = @($entries | Where-Object { (Get-IbrPropertyText $_ 'operation') -eq 'ROLLBACK_CREATE' -and (Get-IbrPropertyText $_ 'refSeq') -eq $createSeq })
            $rollback = if (@($rollbacks | Where-Object { (Get-IbrPropertyText $_ 'status') -eq 'Succeeded' }).Count) { 'Deleted' } elseif (@($rollbacks | Where-Object { (Get-IbrPropertyText $_ 'status') -eq 'Failed' }).Count) { 'Failed' } elseif ($rollbacks.Count) { 'Unknown' } else { 'None' }
            $created = & $newItem $key 'Created' ''
            $created.seq = [int]$createSeq; $created.targetId = [string](Get-IbrPropertyText $outcome 'targetId'); $created.displayName = [string](Get-IbrPropertyText $outcome 'displayName'); $created.rollback = $rollback
            $created.createdUtc = [string](Get-IbrPropertyText $outcome 'timeUtc'); $created.copySuffix = $copySuffix; $created.endpoint = [string](Get-IbrPropertyText $outcome 'endpoint')
            $items.Add($created)
        }
    }
    # Imported registers: what the restores of another computer did in the same tenant.
    $imported = @{}
    foreach ($run in @(Read-IbrImportedRegister -RunRoot $RunRoot -TargetTenantId $TargetTenantId -ProblemSink $ProblemSink)) {
        if ($run.copy -and -not $IncludeCopy) { continue }
        if ($SourceTenantId -and $run.sourceTenantId -and $run.sourceTenantId -ne $SourceTenantId) { continue }
        $known = $imported[[string]$run.runId]
        if ($null -eq $known -or [string]::CompareOrdinal([string]$run.stateUtc, [string]$known.stateUtc) -gt 0) { $imported[[string]$run.runId] = $run }
    }
    $fromRegister = [Collections.Generic.HashSet[object]]::new([Collections.Generic.ReferenceEqualityComparer]::Instance)
    foreach ($runId in @($imported.Keys | Sort-Object)) {
        $local = @($records | Where-Object { $_.runId -eq $runId }) | Select-Object -First 1
        if ($null -ne $local -and @($local.items | Where-Object state -eq 'Untrusted').Count -eq 0) {
            if ([string]::CompareOrdinal([string]$imported[$runId].stateUtc, [string]$local.stateUtc) -le 0) { continue }
            [void]$records.Remove($local)
        }
        $records.Add($imported[$runId])
        [void]$fromRegister.Add($imported[$runId])
    }
    foreach ($run in $records) {
        if ($null -ne $RecordSink) { $RecordSink.Add($run) }
        $told = [Collections.Generic.HashSet[string]]::new()
        foreach ($item in $run.items) {
            $entry = & $get ([string]$item.key)
            if ($item.state -eq 'Created') {
                $entry.Succeeded.Add([pscustomobject]@{ RunId = $run.runId; Seq = [int]$item.seq; TargetId = [string]$item.targetId; DisplayName = [string]$item.displayName; Rollback = [string]$item.rollback; CreatedUtc = [string]$item.createdUtc; CopySuffix = [string]$item.copySuffix; Endpoint = [string]$item.endpoint })
                continue
            }
            $message = [string]$item.message + $(if ($fromRegister.Contains($run)) { ' (imported register: settle it on the computer of that run, then export and import a new register)' })
            $entry.([string]$item.state).Add($message)
            if ($null -eq $ProblemSink) { continue }
            if ($item.state -eq 'Unknown') { $ProblemSink.Add([pscustomobject]@{ RunId = $run.runId; Kind = 'Unknown'; Key = [string]$item.key; Message = $message }) }
            elseif ($told.Add($message)) { $ProblemSink.Add([pscustomobject]@{ RunId = $run.runId; Kind = 'Untrusted'; Key = ''; Message = $message }) }
        }
    }
    return $evidence
}

function Get-IbrRegistryExpectedObject {
    <#
    .SYNOPSIS
        Registry of the objects the restores created in a tenant, for the backup: from the restore
        journals of the run root (Copy runs included), each creation that succeeded and was not
        deleted by a rollback that succeeded, within the last -WindowHours (Intune lists can lag
        behind a creation; after that the list is the reference). Returns Objects (typeKey, id,
        displayName, origin Journal, reference run id) and Problems (untrusted journals and creations
        whose outcome is unknown in that window): the backup checks the objects by their id and is
        Incomplete when a problem is left. Reads local files only.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$RunRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [ValidateRange(1, 720)][int]$WindowHours = 24,
        [datetime]$Now = [datetime]::UtcNow
    )
    $objects = [Collections.Generic.List[object]]::new()
    $problems = [Collections.Generic.List[string]]::new()
    $registry = [pscustomobject]@{ Source = 'Journal'; WindowHours = $WindowHours; Objects = $objects; Problems = $problems }
    if (-not $RunRoot) { return $registry }
    $limit = $Now.ToUniversalTime().AddHours(-$WindowHours)
    $inWindow = {
        param([string]$Text, [string]$Format)
        $parsed = [datetime]::MinValue
        $styles = [Globalization.DateTimeStyles]::AdjustToUniversal -bor [Globalization.DateTimeStyles]::AssumeUniversal
        $ok = if ($Format) { [datetime]::TryParseExact($Text, $Format, [Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed) } else { [datetime]::TryParse($Text, [Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed) }
        # A date that cannot be read is kept (never hides an object or a problem).
        return (-not $ok -or $parsed -ge $limit)
    }
    $found = [Collections.Generic.List[object]]::new()
    $evidence = Read-IbrJournalCreateEvidence -RunRoot $RunRoot -TargetTenantId $TenantId -IncludeCopy -ProblemSink $found
    foreach ($key in @($evidence.Keys | Sort-Object)) {
        $typeKey = $key.Split('|', 2)[0]
        foreach ($created in @($evidence[$key].Succeeded | Where-Object { $_.Rollback -ne 'Deleted' -and $_.TargetId })) {
            if (-not (& $inWindow $created.CreatedUtc '')) { continue }
            $objects.Add([pscustomobject][ordered]@{ typeKey = $typeKey; id = [string]$created.TargetId; displayName = ([string]$created.DisplayName + [string]$created.CopySuffix); origin = 'Journal'; reference = [string]$created.RunId; endpoint = [string]$created.Endpoint })
        }
    }
    foreach ($problem in $found) {
        $stamp = if ([string]$problem.RunId -match '^\d{8}-\d{6}') { $Matches[0] } else { '' }
        if ($stamp -and -not (& $inWindow $stamp 'yyyyMMdd-HHmmss')) { continue }
        if (-not $problems.Contains([string]$problem.Message)) { $problems.Add([string]$problem.Message) }
    }
    return $registry
}

function Resolve-IbrObjectIdEntry {
    <#
    .SYNOPSIS
        Same tenant only: a Missing entry whose object the list does not show is read by its own id
        (the backup id is the tenant id), for a backup object or for an object it only refers to.
        Found and claimed by exactly one type of the reference kind (the backup type when known):
        Mapped (method ObjectId), a name changed since the backup noted in reason. HTTP 404 on every
        endpoint of the kind: stays Missing. Any other error or another type: Unconfirmed (never
        created while that is unclear).
        -TargetId: the object chosen in a mapping file, in any tenant, read the same way by the id
        written there (method Manual) on every endpoint of its kind.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Entry, [Parameter(Mandatory = $true)][object[]]$Types, $SourceObject = $null, [string]$TargetId = '')
    $id = if ($TargetId) { $TargetId } else { [string]$Entry.sourceId }
    $method = if ($TargetId) { 'Manual' } else { 'ObjectId' }
    $chosen = if ($TargetId) { 'The object chosen in the mapping file: ' } else { '' }
    $object = $null
    $readError = ''
    $sourceKey = if ($null -ne $SourceObject) { [string](Get-IbrPropertyText $SourceObject '__ibrTypeKey') } else { '' }
    $sourceEndpoint = if ($null -ne $SourceObject -and -not $TargetId) { [string](Get-IbrPropertyText $SourceObject '__ibrSourceEndpoint') } else { '' }
    $places = @(foreach ($candidate in $Types) { foreach ($path in @(Get-IbrTypeReadEndpoint -Type $candidate -Known $(if ([string]$candidate.key -eq $sourceKey) { $sourceEndpoint } else { '' }))) { [pscustomobject]@{ Path = $path; Api = [string]$candidate.api; Several = (@($candidate.endpoints).Count -gt 1) } } })
    foreach ($endpoint in @($places | Sort-Object Path, Api -Unique)) {
        try { $object = Invoke-IbrGraphRequest -Method GET -Uri (Get-IbrItemUri -EndpointPath $endpoint.Path -Id $id) -Api $endpoint.Api -Step ('Object id match ' + $Entry.kind); break }
        catch {
            if (Test-IbrGraphObjectNotFound -ErrorRecord $_ -Id $id) { continue }
            # One collection per platform: an id of another platform is refused, the other collections are read before concluding.
            if ($endpoint.Several) { if (-not $readError) { $readError = $_.Exception.Message }; continue }
            Set-IbrMapResult -Entry $Entry -Status Unconfirmed -Method $method -Reason ('{0}Not in the list of the target and its read by id failed: {1}' -f $chosen, $_.Exception.Message)
            return
        }
    }
    if ($null -eq $object -and $readError) {
        Set-IbrMapResult -Entry $Entry -Status Unconfirmed -Method $method -Reason ('{0}Not in the list of the target and its read by id failed: {1}' -f $chosen, $readError)
        return
    }
    if ($null -eq $object) { $Entry.reason = ('{0} Not found by its id either.' -f $Entry.reason).Trim(); return }
    $claims = @($Types | Where-Object { Test-IbrPartitionMatch -Type $_ -Item $object })
    if ((Get-IbrPropertyText $object 'id') -ne $id -or $claims.Count -ne 1 -or ($sourceKey -and [string]$claims[0].key -ne $sourceKey)) {
        Set-IbrMapResult -Entry $Entry -Status Unconfirmed -Method $method -Reason ('{0}The object read by the id {1} is not of the expected type ({2}).' -f $chosen, $id, $(if ($sourceKey) { $sourceKey } else { $Entry.kind }))
        return
    }
    $type = $claims[0]
    if ($TargetId) {
        Set-IbrMapResult -Entry $Entry -Status Mapped -Method Manual -TargetId $id -TargetName (Get-IbrObjectDisplayName $object) -TargetType ([string]$type.key) -Candidates 1 -Reason 'Chosen in the mapping file: not yet in the list of the target, read by its id.'
        return
    }
    $note = if ($null -ne $SourceObject -and (Get-IbrMatchValue -InputObject $object -MatchKey @($type.matchKey) -Endpoint ([string]$endpoint.Path)) -ne (Get-IbrMatchValue -InputObject $SourceObject -MatchKey @($type.matchKey))) { ' Its name changed since the backup.' } else { '' }
    Set-IbrMapResult -Entry $Entry -Status Mapped -Method ObjectId -TargetId $id -TargetName (Get-IbrObjectDisplayName $object) -TargetType ([string]$type.key) -Candidates 1 -Reason ('Same tenant: not yet in the list of the target, read by its id.' + $note)
}

function Resolve-IbrJournalEntry {
    <#
    .SYNOPSIS
        Completes a Missing map entry from the journal evidence: each creation that succeeded and
        was not rolled back is read again by its id (GET) and checked (type, match key). One object
        confirmed: Mapped (Journal); several: Ambiguous; an outcome unknown or an untrusted journal:
        Unconfirmed (no new creation); nothing confirmed: stays Missing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Entry, [Parameter(Mandatory = $true)][psobject]$Evidence, [Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)]$SourceObject)
    if ($Evidence.Untrusted.Count -gt 0 -or $Evidence.Unknown.Count -gt 0) {
        Set-IbrMapResult -Entry $Entry -Status Unconfirmed -Method Journal -Reason ((@($Evidence.Untrusted) + @($Evidence.Unknown)) -join ' ')
        return
    }
    $notes = [Collections.Generic.List[string]]::new()
    $confirmed = [Collections.Generic.List[object]]::new()
    $sourceValue = Get-IbrMatchValue -InputObject $SourceObject -MatchKey @($Type.matchKey)
    foreach ($targetId in @($Evidence.Succeeded | Where-Object { $_.Rollback -ne 'Deleted' } | ForEach-Object TargetId | Select-Object -Unique)) {
        $runs = (@($Evidence.Succeeded | Where-Object TargetId -eq $targetId | ForEach-Object RunId) | Select-Object -Unique) -join ', '
        # The journal names the collection of the creation; an older line without it: the collection of the backup object.
        $known = [string]($Evidence.Succeeded | Where-Object TargetId -eq $targetId | ForEach-Object Endpoint | Where-Object { $_ } | Select-Object -First 1)
        if (-not $known) { $known = [string](Get-IbrPropertyText $SourceObject '__ibrSourceEndpoint') }
        $endpoint = [string]@(Get-IbrTypeReadEndpoint -Type $Type -Known $known)[0]
        try { $object = Invoke-IbrGraphRequest -Method GET -Uri (Get-IbrItemUri -EndpointPath $endpoint -Id $targetId) -Api ([string]$Type.api) -Step ('Journal match ' + $Type.key) }
        catch {
            if ([int](Get-IbrGraphErrorStatus -ErrorRecord $_) -eq 404) { $notes.Add(('object {0} created by run {1} no longer exists' -f $targetId, $runs)); continue }
            Set-IbrMapResult -Entry $Entry -Status Unconfirmed -Method Journal -Reason ('Object {0} created by run {1} could not be read again: {2}' -f $targetId, $runs, $_.Exception.Message)
            return
        }
        if (-not (Test-IbrPartitionMatch -Type $Type -Item $object)) { $notes.Add(('object {0} created by run {1} is not a {2} any more' -f $targetId, $runs, $Type.key)); continue }
        if ((Get-IbrMatchValue -InputObject $object -MatchKey @($Type.matchKey) -Endpoint ([string]$endpoint)) -ne $sourceValue) { $notes.Add(('object {0} created by run {1} no longer has the same name or match key' -f $targetId, $runs)); continue }
        $confirmed.Add([pscustomobject]@{ Object = $object; TargetId = $targetId; Runs = $runs })
    }
    if ($confirmed.Count -eq 1) {
        $found = $confirmed[0]
        Set-IbrMapResult -Entry $Entry -Status Mapped -Method Journal -TargetId $found.TargetId -TargetName (Get-IbrObjectDisplayName $found.Object) -TargetType ([string]$Type.key) -Candidates 1 -Reason ('Created by restore run {0} (journal), read again by its id; not yet in the list of the target.' -f $found.Runs)
    }
    elseif ($confirmed.Count -gt 1) {
        Set-IbrMapResult -Entry $Entry -Status Ambiguous -Method Journal -Candidates $confirmed.Count -Reason ('{0} objects created by earlier restores still exist: {1}.' -f $confirmed.Count, (@($confirmed | ForEach-Object { '{0} (run {1})' -f $_.TargetId, $_.Runs }) -join ', '))
    }
    elseif ($notes.Count -gt 0) { $Entry.reason = ('{0} Journal: {1}.' -f $Entry.reason, ($notes -join '; ')).Trim() }
}

function Resolve-IbrObjectEntry {
    <#
    .SYNOPSIS
        Resolves the map entry of one Intune object (not a group, not a global kind): mapping file,
        then list of the target, then read by its own id, then restore journals. The rows of the list
        the result comes from are kept in the lookup, for Confirm-IbrMapEntry.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Lookup, [Parameter(Mandatory = $true)][string]$Key, [Parameter(Mandatory = $true)]$Entry)
    $found = [Collections.Generic.List[object]]::new()
    $Lookup.Found[$Key] = $found
    $types = @($Lookup.Catalog.types | Where-Object { $_.referenceKind -eq $Entry.kind })
    if ($types.Count -eq 0) { Set-IbrMapResult -Entry $Entry -Status Missing -Reason ("Unknown reference kind {0}." -f $Entry.kind); return }
    if ($Lookup.Manual.ContainsKey($Key)) {
        $targetId = $Lookup.Manual[$Key]
        foreach ($row in @(Get-IbrInventoryItem -Inventory $Lookup.Inventory -TypeKey @($types | ForEach-Object { [string]$_.key }) | Where-Object { (Get-IbrPropertyText $_.Object 'id') -eq $targetId })) { $found.Add($row) }
        if ($found.Count -ge 1) { Set-IbrMapResult -Entry $Entry -Status Mapped -Method Manual -TargetId $targetId -TargetName (Get-IbrObjectDisplayName $found[0].Object) -TargetType $found[0].TypeKey -Candidates 1 }
        else {
            # Intune lists lag behind a creation: absent from the list does not prove that the chosen object does not exist.
            Set-IbrMapResult -Entry $Entry -Status Missing -Method Manual -Reason 'The object chosen in the mapping file does not exist in the target.'
            Resolve-IbrObjectIdEntry -Entry $Entry -Types $types -SourceObject $(if ($Lookup.SourceObjects.ContainsKey($Key)) { $Lookup.SourceObjects[$Key] } else { $null }) -TargetId $targetId
        }
        return
    }
    $sourceObject = if ($Lookup.SourceObjects.ContainsKey($Key)) { $Lookup.SourceObjects[$Key] } else { $null }
    Find-IbrInventoryMatch -Inventory $Lookup.Inventory -Types $types -Entry $Entry -SourceObject $sourceObject -SameTenant $Lookup.SameTenant -Found $found
    if ($Lookup.RunRoot -and $Lookup.SameTenant -and $Entry.status -eq 'Missing') { Resolve-IbrObjectIdEntry -Entry $Entry -Types $types -SourceObject $sourceObject }
    if ($Lookup.RunRoot -and $null -ne $sourceObject -and $Entry.status -eq 'Missing') {
        if ($null -eq $Lookup.JournalEvidence) { $Lookup.JournalEvidence = Read-IbrJournalCreateEvidence -RunRoot $Lookup.RunRoot -TargetTenantId $Lookup.TargetTenantId -SourceTenantId $Lookup.SourceTenantId }
        $evidenceKey = '{0}|{1}' -f (Get-IbrPropertyText $sourceObject '__ibrTypeKey'), $Entry.sourceId
        if ($Lookup.JournalEvidence.ContainsKey($evidenceKey)) {
            $itemType = @($types | Where-Object { $_.key -eq (Get-IbrPropertyText $sourceObject '__ibrTypeKey') }) | Select-Object -First 1
            if ($null -ne $itemType) { Resolve-IbrJournalEntry -Entry $Entry -Evidence $Lookup.JournalEvidence[$evidenceKey] -Type $itemType -SourceObject $sourceObject }
        }
    }
}

function Test-IbrListedObject {
    <#
    .SYNOPSIS
        Reads by its id an object that a list of the target shows (GET only): Intune can still list
        an object for a few seconds after its deletion. Returns state and message. Deleted needs two
        reads that say not found: the collection that listed it, then the read the restore uses.
        Any other error is Unknown: it proves nothing, and the caller keeps the object as existing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)]$Object)
    $id = Get-IbrPropertyText $Object 'id'
    $path = [string](Get-IbrPropertyText $Object '__ibrEndpoint')
    if (-not $path) { $path = [string]@(Get-IbrTypeReadEndpoint -Type $Type)[0] }
    try {
        [void](Invoke-IbrGraphRequest -Method GET -Uri (Get-IbrItemUri -EndpointPath $path -Id $id) -Api ([string]$Type.api) -Step ('Existence check ' + $Type.key))
        return [pscustomobject]@{ state = 'Present'; message = '' }
    }
    catch {
        if (-not (Test-IbrGraphObjectNotFound -ErrorRecord $_ -Id $id)) { return [pscustomobject]@{ state = 'Unknown'; message = [string]$_.Exception.Message } }
    }
    try { $state = Get-IbrTargetObjectState -Type $Type -EndpointPath $path -TargetId $id }
    catch { return [pscustomobject]@{ state = 'Unknown'; message = [string]$_.Exception.Message } }
    return [pscustomobject]@{ state = $(if ($null -eq $state) { 'Deleted' } else { 'Present' }); message = '' }
}

function Confirm-IbrMapEntry {
    <#
    .SYNOPSIS
        Confirms by id the objects a map entry was resolved to from a list of the target. An object
        that no longer exists is taken out of the inventory and the entry is resolved again. Each
        entry and each object is read once. Returns deleted (ids) and message (read not conclusive).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Map, [Parameter(Mandatory = $true)][string]$Key)
    $lookup = if ($Map.PSObject.Properties['Lookup']) { $Map.Lookup } else { $null }
    if ($null -eq $lookup -or -not $Map.Entries.Contains($Key) -or -not $lookup.Found.ContainsKey($Key)) { return [pscustomobject]@{ deleted = @(); message = '' } }
    if ($lookup.Confirmed.ContainsKey($Key)) { return $lookup.Confirmed[$Key] }
    $entry = $Map.Entries[$Key]
    $deleted = [Collections.Generic.List[string]]::new()
    $message = ''
    while ($entry.method -ne 'CreatedInRun') {
        $gone = 0
        foreach ($row in @($lookup.Found[$Key])) {
            $id = Get-IbrPropertyText $row.Object 'id'
            $objectKey = '{0}|{1}' -f $row.TypeKey, $id
            if (-not $lookup.Checked.ContainsKey($objectKey)) {
                $type = @($lookup.Catalog.types | Where-Object { $_.key -eq $row.TypeKey })[0]
                $lookup.Checked[$objectKey] = Test-IbrListedObject -Type $type -Object $row.Object
                if ($lookup.Checked[$objectKey].state -eq 'Deleted') { Write-IbrLog ('{0} {1} is still in the list of the target but no longer exists (read by its id): not taken as existing.' -f $row.TypeKey, $id) -Level WARN }
            }
            $check = $lookup.Checked[$objectKey]
            if ($check.state -eq 'Deleted') { [void]$lookup.Inventory.Items[[string]$row.TypeKey].Remove($row.Object); $deleted.Add($id); $gone++ }
            elseif ($check.state -eq 'Unknown') { $message = 'Taken as existing from the list of the target; its read by id failed: ' + $check.message }
        }
        if ($gone -eq 0) { break }
        Resolve-IbrObjectEntry -Lookup $lookup -Key $Key -Entry $entry
    }
    $lookup.Confirmed[$Key] = [pscustomobject]@{ deleted = $deleted.ToArray(); message = $message }
    return $lookup.Confirmed[$Key]
}

function New-IbrReferenceMap {
    <#
    .SYNOPSIS
        Builds the map of every object of the restore source and every object it references.
        Keys are 'Kind|SourceId'.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Source,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][psobject]$Inventory,
        [Parameter(Mandatory = $true)][string]$TargetTenantId,
        [psobject]$MappingFile,
        # Run root of the restore journals: objects the target list does not show yet are looked up there.
        [string]$RunRoot = ''
    )

    $sourceTenantId = [string]$Source.Manifest.tenantId
    $sameTenant = $sourceTenantId -and $sourceTenantId -eq $TargetTenantId
    $globalKinds = @($Catalog.externalReferenceKinds | Where-Object { $_ -ne 'Group' })
    $entries = [ordered]@{}
    $sourceObjects = @{}
    foreach ($item in $Source.Items) {
        if ($null -eq $item.Type) { continue }
        $key = '{0}|{1}' -f $item.Type.referenceKind, $item.SourceId
        # A file refused by the integrity check has no content: nothing to map.
        if ($null -eq $item.Envelope) { continue }
        $copy = Copy-IbrJsonValue $item.Envelope.object
        $copy | Add-Member -NotePropertyName '__ibrTypeKey' -NotePropertyValue $item.TypeKey -Force
        $copy | Add-Member -NotePropertyName '__ibrSourceEndpoint' -NotePropertyValue ([string](Get-IbrPropertyText $item.Envelope 'ibr.endpoint')) -Force
        $sourceObjects[$key] = $copy
        if (-not $entries.Contains($key)) { $entries[$key] = New-IbrMapEntry -Kind ([string]$item.Type.referenceKind) -SourceId $item.SourceId -SourceName $item.DisplayName }
        foreach ($reference in @($item.Envelope.ibr.references)) {
            $refKey = '{0}|{1}' -f $reference.kind, $reference.id
            if ($entries.Contains($refKey)) { continue }
            $name = ''
            if ($Source.References -and $Source.References.PSObject.Properties[[string]$reference.kind]) {
                $known = $Source.References.([string]$reference.kind).PSObject.Properties[[string]$reference.id]
                if ($null -ne $known) { $name = [string](Get-IbrPropertyText $known.Value 'displayName') }
            }
            $entries[$refKey] = New-IbrMapEntry -Kind ([string]$reference.kind) -SourceId ([string]$reference.id) -SourceName $name
        }
    }

    $manual = @{}
    if ($null -ne $MappingFile) {
        foreach ($entry in @($MappingFile.entries)) {
            $target = [string](Get-IbrPropertyText $entry 'targetId')
            if ($target) { $manual['{0}|{1}' -f $entry.kind, $entry.sourceId] = $target }
        }
    }

    $groupEntries = [Collections.Generic.List[object]]::new()
    $lookup = [pscustomobject]@{
        Inventory = $Inventory; Catalog = $Catalog; SourceObjects = $sourceObjects; Manual = $manual; SameTenant = [bool]$sameTenant; RunRoot = $RunRoot
        TargetTenantId = $TargetTenantId; SourceTenantId = $sourceTenantId; JournalEvidence = $null; Found = @{}; Checked = @{}; Confirmed = @{}
    }
    foreach ($key in @($entries.Keys)) {
        $entry = $entries[$key]
        if ($entry.kind -in $globalKinds -or ($entry.kind -eq 'ScopeTag' -and $entry.sourceId -eq $script:IbrDefaultScopeTagId)) {
            Set-IbrMapResult -Entry $entry -Status Mapped -Method Global -TargetId $entry.sourceId -TargetName $entry.sourceName
            continue
        }
        if ($entry.kind -eq 'Group') { $groupEntries.Add($entry); continue }
        Resolve-IbrObjectEntry -Lookup $lookup -Key $key -Entry $entry
    }

    if ($groupEntries.Count -gt 0) {
        $sourceGroups = if ($Source.References -and $Source.References.PSObject.Properties['Group']) { $Source.References.Group } else { $null }
        $manualGroupIds = @($groupEntries | ForEach-Object { $manual['Group|' + $_.sourceId] } | Where-Object { $_ })
        $idLookupIds = @($manualGroupIds)
        if ($sameTenant) { $idLookupIds += @($groupEntries | ForEach-Object sourceId) }
        $byId = if ($idLookupIds.Count -gt 0) { Resolve-IbrGroupName -Id @($idLookupIds | Select-Object -Unique) } else { @{} }
        foreach ($entry in $groupEntries) {
            $key = 'Group|' + $entry.sourceId
            if ($manual.ContainsKey($key)) {
                $found = $byId[$manual[$key]]
                if ($null -ne $found -and $found.resolved) { Set-IbrMapResult -Entry $entry -Status Mapped -Method Manual -TargetId $manual[$key] -TargetName ([string]$found.displayName) -TargetType 'Group' -Candidates 1 }
                else { Set-IbrMapResult -Entry $entry -Status Missing -Method Manual -Reason 'The group chosen in the mapping file does not exist in the target.' }
                continue
            }
            if ($sameTenant) {
                $found = $byId[$entry.sourceId]
                if ($null -ne $found -and $found.resolved) { Set-IbrMapResult -Entry $entry -Status Mapped -Method Id -TargetId $entry.sourceId -TargetName ([string]$found.displayName) -TargetType 'Group' -Candidates 1 }
                else { Set-IbrMapResult -Entry $entry -Status Missing -Reason 'The group no longer exists in the tenant. Groups are never created.' }
                continue
            }
            $sourceGroup = $null
            if ($null -ne $sourceGroups -and $sourceGroups.PSObject.Properties[$entry.sourceId]) { $sourceGroup = $sourceGroups.($entry.sourceId) }
            Resolve-IbrGroupEntry -Entry $entry -SourceGroup $sourceGroup
        }
    }

    return [pscustomobject]@{
        SourceTenantId = $sourceTenantId
        TargetTenantId = $TargetTenantId
        SameTenant     = [bool]$sameTenant
        Entries        = $entries
        Lookup         = $lookup
    }
}

function Get-IbrMapEntry {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Map, [Parameter(Mandatory = $true)][string]$Kind, [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Id)
    $key = '{0}|{1}' -f $Kind, $Id
    if ($Map.Entries.Contains($key)) { return $Map.Entries[$key] }
    return $null
}

function Resolve-IbrMappedId {
    <#
    .SYNOPSIS
        Returns the target id of a source reference, or $null when it is not (yet) mapped.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Map, [Parameter(Mandatory = $true)][string]$Kind, [AllowEmptyString()][string]$Id)
    if (-not $Id) { return $null }
    $entry = Get-IbrMapEntry -Map $Map -Kind $Kind -Id $Id
    if ($null -eq $entry) {
        if ($Map.SameTenant) { return $Id }
        return $null
    }
    if ($entry.status -eq 'Mapped' -and $entry.targetId) { return [string]$entry.targetId }
    return $null
}

function Set-IbrCreatedInRun {
    <#
    .SYNOPSIS
        Records the id of an object created by the run, so later references point to it.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory = $true)][psobject]$Map, [Parameter(Mandatory = $true)][string]$Kind, [Parameter(Mandatory = $true)][string]$SourceId, [Parameter(Mandatory = $true)][string]$TargetId, [string]$TargetName = '', [string]$TargetType = '')
    $key = '{0}|{1}' -f $Kind, $SourceId
    if (-not $PSCmdlet.ShouldProcess($key, 'Record created object')) { return }
    if (-not $Map.Entries.Contains($key)) { $Map.Entries[$key] = New-IbrMapEntry -Kind $Kind -SourceId $SourceId -SourceName $TargetName }
    Set-IbrMapResult -Entry $Map.Entries[$key] -Status Mapped -Method CreatedInRun -TargetId $TargetId -TargetName $TargetName -TargetType $TargetType -Candidates 1
}

#endregion

#region Mapping file

function Export-IbrReferenceMap {
    <#
    .SYNOPSIS
        Writes the map as a mapping file (JSON). The file can be edited and given back with
        -MappingFile: entries with a targetId become Manual mappings.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory = $true)][psobject]$Map, [Parameter(Mandatory = $true)][string]$Path)
    $document = [pscustomobject][ordered]@{
        mappingSchemaVersion = $script:IbrMappingSchemaVersion
        sourceTenantId       = $Map.SourceTenantId
        targetTenantId       = $Map.TargetTenantId
        entries              = @($Map.Entries.Values | Where-Object { $_.method -ne 'Global' } | ForEach-Object {
                [pscustomobject][ordered]@{ kind = $_.kind; sourceId = $_.sourceId; sourceName = $_.sourceName; targetId = $_.targetId; targetName = $_.targetName; method = $_.method; status = $_.status; reason = $_.reason }
            })
    }
    if ($PSCmdlet.ShouldProcess($Path, 'Write mapping file')) { Save-IbrJsonFile -Path $Path -InputObject $document -Confirm:$false }
}

function Import-IbrMappingFile {
    <#
    .SYNOPSIS
        Reads a mapping file and checks its schema and tenants.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [string]$SourceTenantId = '', [string]$TargetTenantId = '')
    $document = Read-IbrJsonFile -Path $Path
    $version = [int](Get-IbrPropertyText $document 'mappingSchemaVersion')
    if ($version -ne $script:IbrMappingSchemaVersion) { throw ("Mapping file {0}: schema version {1} is not supported." -f $Path, $version) }
    if ($SourceTenantId -and (Get-IbrPropertyText $document 'sourceTenantId') -and (Get-IbrPropertyText $document 'sourceTenantId') -ne $SourceTenantId) { throw "Mapping file $Path was made for another source tenant." }
    if ($TargetTenantId -and (Get-IbrPropertyText $document 'targetTenantId') -and (Get-IbrPropertyText $document 'targetTenantId') -ne $TargetTenantId) { throw "Mapping file $Path was made for another target tenant." }
    foreach ($entry in @($document.entries)) {
        foreach ($name in @('kind', 'sourceId')) { if (-not (Get-IbrPropertyText $entry $name)) { throw "Mapping file ${Path}: an entry has no $name." } }
        $target = Get-IbrPropertyText $entry 'targetId'
        if ($target -and [string]$entry.kind -eq 'Group' -and -not (Test-IbrGuid $target)) { throw ("Mapping file {0}: target group id '{1}' is not a GUID." -f $Path, $target) }
    }
    return $document
}

#endregion

Export-ModuleMember -Function @(
    'Get-IbrMatchValue', 'Test-IbrExactName', 'Get-IbrTargetInventory', 'Find-IbrInventoryMatch', 'Resolve-IbrGroupEntry',
    'New-IbrReferenceMap', 'Read-IbrJournalCreateEvidence', 'Get-IbrImportedRegisterFolder', 'Get-IbrRegistryExpectedObject', 'Resolve-IbrObjectIdEntry', 'Resolve-IbrJournalEntry', 'Test-IbrListedObject', 'Confirm-IbrMapEntry', 'Get-IbrMapEntry', 'Resolve-IbrMappedId', 'Set-IbrCreatedInRun',
    'Export-IbrReferenceMap', 'Import-IbrMappingFile'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDxGvQL0p7lBYVB
# y5KJ+eayjz7UfBgMBC3anNxqBQ08o6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIJZ+R4djn2PDL7tXue4/P8ipt721swI3dviG59NIOnxOMA0GCSqG
# SIb3DQEBAQUABIIBgJ7cRZvFvmtzT21QsCYjkGV8SYx1X445DBvQ/QLYjnkhu2Pl
# tl5SZie0QAAE+NYw5nF/dlvzIrFTVqGEicwpPnKvIpVdghu7QsZUHUttKozS65g+
# lNzvyOUxcUMjkzcfQ4aDHblbi3s/PSj0cD/hgapinAzp9+SXFfJX/BF5SmXpkM0E
# GcrQQ21tIxV756yjnmg6WoeUH/TDIq9JeIZ7snxVp0G1RVdzhdwE946i1sHmBHO7
# nIBSvvslWfNTivHSI678umsp11I5XKi9XDtVxNJAU7ij+o8PnBwWY0MlAnL5+A7V
# waCdM8H+nEvGoNk2X63Zi6XS9pTbq9Zcg3Cgt5Mo8OJdZHGnYhTlDnkPmsnbnHEO
# O5PvJgkQ/Lyw31Nnq2Dm4IvmClYJ8CbtDpvwcjIarQHvvh5QA0J9Qs9hlsejCcNJ
# dMiReIK93AIHDEMEnmoty/w1sVWPe3lCvjqGZbrTFsobPzqTLEzKs3XB2njypExf
# Kv0n5xCOabbZW2wAWKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTFaMC8GCSqGSIb3DQEJBDEiBCBCe+3P5uVLM63Ke1TqMjBA4jMu8oA+zI26JuZj
# lzE+PzANBgkqhkiG9w0BAQEFAASCAgCEKzY6pxxNiP1EWX417qjlyjAWsbkWai2d
# kAkf1d6KNUK95V0djdYav80pYsEvgsLHc46jqVLLVJb5/1sRlnl5yGDWefwkgGE9
# QZlRpMsmUix+M2EF/a3XfWk4ZRGmL0mNmTqCwwIeGeVNl+E/135Dsx6ZGD+FSBwp
# 2LRGdEY7lEavnKgmcFkGIf1GIlnEAzN/0dnTT1w4MJYFKq+zTdSfp71X7YuPMBXv
# G94WkllBv47Q1uA34kmNErkj99auGWcilUDbLDpyy9Db277zNuZYAfIZLOxdRhlt
# xW3fqTvsISMnPRx3NmKkzbDQcsXYuQGhqDQ2ho5+/6mOcCgS74saq0tZ8XbUJwLQ
# i3ySGorO0IAW9XXdgodOHVX9xDFk8zSaqplndIRSE80VWrYXfZu1N9RBYSBWTRcZ
# uzBj4S6Ef48tmfG9pAcCnN8VMYz1gJ7niNgWScw+snFRdFxRs8p3WhkK2r6DyjDj
# ctRge50vaHFq0xJ0qRFO+QLwZLid98oaw9VcI+p2VCGw0KJxruj1oHhxsY4/vqIq
# cjMimTbf1DwwYxLMt7otHL9MNzZw1gktzz3F/7qDbdWqPmMGYQOARROajN+fdcou
# DlPvnBDMytamzHyHAX8PF5+a8qFeKbH9B2GhC9FU78nwNKSAEaIkWCNwt8E5aZxc
# eZ5wKLcHOQ==
# SIG # End signature block
