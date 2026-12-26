#Requires -Version 7.5
<#
.SYNOPSIS
    Loads and validates the Smart Intune Backup & Recovery type catalog, and evaluates
    the catalog rules (partitions, exclusions, flags) on Graph objects.

.DESCRIPTION
    A broken catalog stops the tool. supportValidated is the only level used at run time
    to allow future writes; it must stay None until a recorded restore test provides
    validationEvidence.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local

$script:IbrSupportRank = @{ None = 0; ExportOnly = 1; Partial = 2; Full = 3 }
$script:IbrSupportTargets = @('Full', 'Partial', 'ExportOnly')
$script:IbrRequiredTypeFields = @(
    'key', 'matrixId', 'displayName', 'domain', 'adapter', 'api', 'endpoints', 'itemRead', 'children', 'assignments',
    'contentFiles', 'flags', 'excludeWhen', 'matchKey', 'generatedProperties', 'secretProperties', 'references',
    'referenceKind', 'readPermissions', 'writePermissions', 'restoreLayer', 'supportTarget', 'supportValidated', 'knownLimitations'
)

# Apps whose content (package) Microsoft Graph never returns, so never backed up. Held here and not in the catalog:
# a change of the catalog cannot switch the assignments only rule off.
$script:IbrContentAppTypes = @(
    '#microsoft.graph.win32LobApp', '#microsoft.graph.win32CatalogApp', '#microsoft.graph.windowsMobileMSI', '#microsoft.graph.windowsUniversalAppX',
    '#microsoft.graph.windowsAppX', '#microsoft.graph.macOSLobApp', '#microsoft.graph.macOSPkgApp', '#microsoft.graph.macOSDmgApp', '#microsoft.graph.iosLobApp',
    '#microsoft.graph.androidLobApp', '#microsoft.graph.managedAndroidLobApp', '#microsoft.graph.managedIOSLobApp'
)
# The only restore properties such a type may have; any other one could write the app itself.
$script:IbrContentAppRestoreProperties = @('update', 'allowedActions', 'removeOnWrite', 'assign', 'assignmentReads')

function Get-IbrCatalogProperty {
    param($Object, [string]$Name, $Default = $null)
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property) { return $Default }
    return $property.Value
}

function Get-IbrContentAppType {
    <#
    .SYNOPSIS
        Returns the Graph types of the apps whose content is not backed up.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param()
    return [string[]]$script:IbrContentAppTypes
}

function Test-IbrAppContentNotBackedUp {
    <#
    .SYNOPSIS
        Returns $true when the catalog type claims at least one app whose content is not backed up. The apps it
        claims decide, not its name nor its support levels; a partition that does not select apps by their Graph
        type could claim them, so it counts as claiming them.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][psobject]$Type)

    if ([string](Get-IbrCatalogProperty $Type 'key' '') -eq 'AppWithContent') { return $true }
    $apps = @(@(Get-IbrCatalogProperty $Type 'endpoints' @()) | Where-Object { [string](Get-IbrCatalogProperty $_ 'path' '') -match '^/deviceAppManagement/mobileApps(/|$)' })
    if ($apps.Count -eq 0) { return $false }
    $partition = Get-IbrCatalogProperty $Type 'partition'
    if ($null -eq $partition -or [string](Get-IbrCatalogProperty $partition 'path' '') -ne '@odata.type') { return $true }
    foreach ($odataType in $script:IbrContentAppTypes) {
        if (Test-IbrPartitionMatch -Type $Type -Item ([pscustomobject]@{ '@odata.type' = $odataType })) { return $true }
    }
    return $false
}

function Test-IbrContentAppRestoreSpec {
    <#
    .SYNOPSIS
        Returns the problems of the restore block of a type whose app content is not backed up: only the assignments
        may be written. The app is never created, updated or deleted, whatever supportTarget and supportValidated are.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Spec)

    $rule = 'app content is not backed up, only its assignments may be restored'
    $allowed = @(Get-IbrCatalogProperty $Spec 'allowedActions' @())
    if ($allowed.Count -ne 1 -or [string]$allowed[0] -cne 'AssignOnly') { "${rule}: restore.allowedActions must be AssignOnly alone." }
    $update = [string](Get-IbrCatalogProperty $Spec 'update' '')
    if ($update -cne 'None') { "${rule}: restore.update '$update' must be None." }
    foreach ($name in @($Spec.PSObject.Properties.Name | Where-Object { $_ -notin $script:IbrContentAppRestoreProperties })) { "${rule}: restore.$name is not allowed." }
    $assign = Get-IbrCatalogProperty $Spec 'assign'
    $method = if ($null -ne $assign) { [string](Get-IbrCatalogProperty $assign 'method' '') } else { '' }
    $body = if ($null -ne $assign) { [string](Get-IbrCatalogProperty $assign 'bodyProperty' '') } else { '' }
    if ($method -cne 'Action' -or $body -cne 'mobileAppAssignments') { "${rule}: restore.assign must be the assign action with mobileAppAssignments." }
}

function Test-IbrRestoreSpec {
    <#
    .SYNOPSIS
        Checks the restore block of a catalog type. ExportOnly types without allowed actions
        must have no restore block; other types must have one.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Type)

    $problems = [Collections.Generic.List[string]]::new()
    $spec = Get-IbrCatalogProperty $Type 'restore'
    $target = [string](Get-IbrCatalogProperty $Type 'supportTarget' '')
    if ($null -eq $spec) {
        if ($target -ne 'ExportOnly') { $problems.Add('restore block is required unless supportTarget is ExportOnly.') }
        return [string[]]$problems.ToArray()
    }
    $update = [string](Get-IbrCatalogProperty $spec 'update' '')
    if ($update -notin @('PATCH', 'PUT', 'None', 'Adapter')) { $problems.Add("restore.update '$update' must be PATCH, PUT, None or Adapter.") }
    $allowed = @(Get-IbrCatalogProperty $spec 'allowedActions' @())
    foreach ($action in $allowed) { if ($action -notin @('Create', 'Update', 'AssignOnly')) { $problems.Add("restore.allowedActions value '$action' is unknown.") } }
    if ($target -eq 'ExportOnly' -and (@($allowed) -contains 'Create' -or @($allowed) -contains 'Update' -or $allowed.Count -eq 0)) {
        $problems.Add('an ExportOnly type may only allow AssignOnly.')
    }
    # Independent of the support levels: an app recreated or changed without its content would be broken.
    if (Test-IbrAppContentNotBackedUp -Type $Type) { foreach ($problem in @(Test-IbrContentAppRestoreSpec -Spec $spec)) { $problems.Add($problem) } }
    $createPath = [string](Get-IbrCatalogProperty $spec 'createPath' '')
    if ($createPath -and (-not $createPath.StartsWith('/') -or $createPath.Contains('?'))) { $problems.Add("restore.createPath '$createPath' must start with / and contain no query.") }
    $childNames = @(@($Type.children) | ForEach-Object { [string]$_.name })
    $bodyChildren = @(Get-IbrCatalogProperty $spec 'bodyChildren' @())
    $itemExpand = [string](Get-IbrCatalogProperty $Type 'itemExpand' '')
    foreach ($name in $bodyChildren) {
        if ($name -notin $childNames -and $itemExpand -notlike "*$name*") { $problems.Add("restore.bodyChildren '$name' is neither a child nor an expanded property.") }
    }
    foreach ($child in @(Get-IbrCatalogProperty $spec 'childrenAfterCreate' @())) {
        if ([string]$child.name -notin $childNames) { $problems.Add("restore.childrenAfterCreate '$($child.name)' is not a child of the type.") }
    }
    foreach ($child in @(Get-IbrCatalogProperty $spec 'linkedChildren' @())) {
        if ([string]$child.name -notin $childNames) { $problems.Add("restore.linkedChildren '$($child.name)' is not a child of the type.") }
        $linkedPath = [string](Get-IbrCatalogProperty $child 'path' '')
        if (-not $linkedPath.StartsWith('/') -or $linkedPath.Contains('?')) { $problems.Add("restore.linkedChildren path '$linkedPath' must start with / and contain no query.") }
        foreach ($name in 'parentProperty', 'label') { if (-not [string](Get-IbrCatalogProperty $child $name '')) { $problems.Add("restore.linkedChildren '$($child.name)' needs $name.") } }
    }
    foreach ($rule in @(Get-IbrCatalogProperty $spec 'unorderedLists' @())) {
        if (-not [string](Get-IbrCatalogProperty $rule 'name' '') -or @(Get-IbrCatalogProperty $rule 'key' @()).Count -eq 0) { $problems.Add('restore.unorderedLists entries need name and key.') }
    }
    $assignmentSpec = Get-IbrCatalogProperty $Type 'assignments'
    if ($null -ne $assignmentSpec -and [string](Get-IbrCatalogProperty $assignmentSpec 'read' 'path') -notin @('path', 'expand')) { $problems.Add("assignments.read must be path or expand.") }
    $assign = Get-IbrCatalogProperty $spec 'assign'
    if ($null -ne $assign) {
        if ($null -eq (Get-IbrCatalogProperty $Type 'assignments')) { $problems.Add('restore.assign is set but the type exports no assignments.') }
        $method = [string](Get-IbrCatalogProperty $assign 'method' '')
        if ($method -eq 'Action') { if (-not [string](Get-IbrCatalogProperty $assign 'bodyProperty' '')) { $problems.Add('restore.assign Action needs bodyProperty.') }; if ([string](Get-IbrCatalogProperty $assign 'action' 'assign') -notmatch '^[A-Za-z]+$') { $problems.Add('restore.assign.action must be the name of a Graph action.') } }
        elseif ($method -eq 'PerAssignment') { if (-not [string](Get-IbrCatalogProperty $assign 'path' '')) { $problems.Add('restore.assign PerAssignment needs path.') } }
        else { $problems.Add("restore.assign.method '$method' must be Action or PerAssignment.") }
        # Assignments Intune refuses or does not keep as sent: the plan blocks the object before any write.
        # A rule names one target type (odataType) or any target with an assignment filter (withFilter true), never both.
        foreach ($rule in @(Get-IbrCatalogProperty $assign 'refusedTargets' @())) {
            $odataType = [string](Get-IbrCatalogProperty $rule 'odataType' '')
            $withFilter = Get-IbrCatalogProperty $rule 'withFilter' $null
            $label = if ($null -ne $withFilter) { 'withFilter' } else { $odataType }
            if ($null -ne $withFilter) {
                if ($withFilter -isnot [bool] -or -not $withFilter) { $problems.Add('restore.assign.refusedTargets withFilter must be true.') }
                if ($odataType) { $problems.Add("restore.assign.refusedTargets: a rule has withFilter or odataType ('$odataType'), not both.") }
            }
            elseif ($odataType -notmatch '^#microsoft\.graph\.[A-Za-z0-9]+$') { $problems.Add("restore.assign.refusedTargets odataType '$odataType' is not a Graph type.") }
            if (-not [string](Get-IbrCatalogProperty $rule 'reason' '')) { $problems.Add("restore.assign.refusedTargets '$label' needs a reason.") }
        }
    }
    $removeOnWrite = @(Get-IbrCatalogProperty $spec 'removeOnWrite' @())
    foreach ($name in @(Get-IbrCatalogProperty $spec 'sideWritten' @())) {
        if ($name -notin $removeOnWrite) { $problems.Add("restore.sideWritten '$name' must also be in removeOnWrite.") }
    }
    foreach ($name in @(Get-IbrCatalogProperty $spec 'sendOnCreate' @())) {
        if ($name -ne 'version') { $problems.Add("restore.sendOnCreate '$name': only version can be sent on create.") }
    }
    foreach ($path in @(Get-IbrCatalogProperty $spec 'deferredReferencePaths' @())) {
        if (-not @(@($Type.references) | Where-Object { ([string]$_.path).StartsWith([string]$path) })) { $problems.Add("restore.deferredReferencePaths '$path' matches no reference of the type.") }
    }
    foreach ($rule in @(Get-IbrCatalogProperty $spec 'createOnly' @())) {
        $name = [string](Get-IbrCatalogProperty $rule 'path' '')
        $odataType = [string](Get-IbrCatalogProperty $rule 'odataType' '')
        if ($name -notmatch '^[A-Za-z][A-Za-z0-9]*$') { $problems.Add("restore.createOnly path '$name' must be a top-level property name.") }
        if ($odataType -and $odataType -notmatch '^#microsoft\.graph\.[A-Za-z0-9]+$') { $problems.Add("restore.createOnly odataType '$odataType' is not a Graph type.") }
        if (-not [string](Get-IbrCatalogProperty $rule 'reason' '')) { $problems.Add("restore.createOnly '$name' needs a reason.") }
        if ($name -in $removeOnWrite) { $problems.Add("restore.createOnly '$name' is also in removeOnWrite.") }
    }
    foreach ($rule in @(Get-IbrCatalogProperty $spec 'omitWhenNull' @())) {
        $name = [string](Get-IbrCatalogProperty $rule 'path' '')
        $odataType = [string](Get-IbrCatalogProperty $rule 'odataType' '')
        if ($name -notmatch '^[A-Za-z][A-Za-z0-9]*$') { $problems.Add("restore.omitWhenNull path '$name' must be a top-level property name.") }
        if ($odataType -notmatch '^#microsoft\.graph\.[A-Za-z0-9]+$') { $problems.Add("restore.omitWhenNull '$name' needs the Graph type it applies to.") }
        if (-not [string](Get-IbrCatalogProperty $rule 'reason' '')) { $problems.Add("restore.omitWhenNull '$name' needs a reason.") }
    }
    foreach ($rule in @(Get-IbrCatalogProperty $spec 'refusedCharacters' @())) {
        $name = [string](Get-IbrCatalogProperty $rule 'path' '')
        if ($name -notmatch '^[A-Za-z][A-Za-z0-9]*$') { $problems.Add("restore.refusedCharacters path '$name' must be a top-level property name.") }
        if (-not [string](Get-IbrCatalogProperty $rule 'characters' '')) { $problems.Add("restore.refusedCharacters '$name' needs the refused characters.") }
        if (-not [string](Get-IbrCatalogProperty $rule 'reason' '')) { $problems.Add("restore.refusedCharacters '$name' needs a reason.") }
    }
    $unassign = Get-IbrCatalogProperty $spec 'unassignBeforeDelete' $null
    if ($null -ne $unassign) {
        if ([string](Get-IbrCatalogProperty (Get-IbrCatalogProperty $spec 'assign' $null) 'method' '') -ne 'PerAssignment') { $problems.Add('restore.unassignBeforeDelete needs restore.assign with the method PerAssignment.') }
        if (-not [string](Get-IbrCatalogProperty $unassign 'reason' '')) { $problems.Add('restore.unassignBeforeDelete needs a reason.') }
    }
    # Waits between the post-restore reads of a type whose assignments Intune shows late (GET only, capped at 10 minutes).
    $assignmentReads = Get-IbrCatalogProperty $spec 'assignmentReads' $null
    if ($null -ne $assignmentReads) {
        if ($null -eq (Get-IbrCatalogProperty $spec 'assign' $null)) { $problems.Add('restore.assignmentReads needs restore.assign.') }
        $delays = @(Get-IbrCatalogProperty $assignmentReads 'delaysSeconds' @())
        if ($delays.Count -eq 0 -or $delays.Count -gt 20) { $problems.Add('restore.assignmentReads.delaysSeconds must hold 1 to 20 waits.') }
        $total = 0
        foreach ($delay in $delays) {
            if ($delay -isnot [int] -and $delay -isnot [long]) { $problems.Add("restore.assignmentReads.delaysSeconds value '$delay' must be a whole number of seconds."); continue }
            if ($delay -lt 0 -or $delay -gt 300) { $problems.Add("restore.assignmentReads.delaysSeconds value $delay must be between 0 and 300.") }
            $total += [int]$delay
        }
        if ($total -gt 600) { $problems.Add("restore.assignmentReads.delaysSeconds total $total s exceeds 600 s.") }
        if (-not [string](Get-IbrCatalogProperty $assignmentReads 'reason' '')) { $problems.Add('restore.assignmentReads needs a reason.') }
        # The AssignmentsPending exception was removed in 0.3.0 (the late assignments were a key mismatch): refused, never ignored.
        if ($null -ne (Get-IbrCatalogProperty $assignmentReads 'pending' $null)) { $problems.Add('restore.assignmentReads.pending is no longer supported: assignments are verified by the post-restore reads only.') }
    }
    foreach ($path in $removeOnWrite + @(Get-IbrCatalogProperty $spec 'removeOnUpdate' @()) + @(Get-IbrCatalogProperty $spec 'compareIgnore' @())) {
        try { [void](Split-IbrObjectPath -Path ([string]$path)) } catch { $problems.Add("restore: invalid path '$path'.") }
    }
    return [string[]]$problems.ToArray()
}

function Get-IbrRequiredWritePermission {
    <#
    .SYNOPSIS
        Union of write permissions of the given types (restore), plus Group.Read.All for group mapping.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Types)
    $permissions = [Collections.Generic.SortedSet[string]]::new([StringComparer]::Ordinal)
    foreach ($type in $Types) { foreach ($permission in @($type.writePermissions)) { [void]$permissions.Add([string]$permission) } }
    [void]$permissions.Add('Group.Read.All')
    return [string[]]@($permissions)
}

function Test-IbrCatalog {
    <#
    .SYNOPSIS
        Returns the list of catalog errors (empty when the catalog is valid).
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        # Adapter names that are registered; when empty, adapter names are not checked.
        [string[]]$KnownAdapters = @()
    )

    $errors = [Collections.Generic.List[string]]::new()
    $version = [string](Get-IbrCatalogProperty $Catalog 'catalogVersion' '')
    if ($version -notmatch '^\d+\.\d+\.\d+$') { $errors.Add("catalogVersion '$version' is not a MAJOR.MINOR.PATCH version.") }
    $types = @(Get-IbrCatalogProperty $Catalog 'types' @())
    if ($types.Count -eq 0) { $errors.Add('The catalog has no types.'); return [string[]]$errors.ToArray() }

    $externalKinds = @(Get-IbrCatalogProperty $Catalog 'externalReferenceKinds' @())
    $keys = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $matrixIds = [Collections.Generic.HashSet[int]]::new()
    $kinds = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($kind in $externalKinds) { [void]$kinds.Add([string]$kind) }
    foreach ($type in $types) {
        $kind = [string](Get-IbrCatalogProperty $type 'referenceKind' '')
        if ($kind) { [void]$kinds.Add($kind) }
    }

    $endpointOwners = @{}
    foreach ($type in $types) {
        $key = [string](Get-IbrCatalogProperty $type 'key' '')
        $label = if ($key) { $key } else { '<no key>' }
        $missing = @($script:IbrRequiredTypeFields | Where-Object { $null -eq $type.PSObject.Properties[$_] })
        if ($missing.Count -gt 0) { $errors.Add(("Type {0}: missing fields {1}." -f $label, ($missing -join ', '))); continue }

        if ($key -notmatch '^[A-Za-z][A-Za-z0-9]+$') { $errors.Add("Type ${label}: key must be alphanumeric.") }
        if (-not $keys.Add($key)) { $errors.Add("Type ${label}: duplicate key.") }
        if (-not $matrixIds.Add([int]$type.matrixId)) { $errors.Add("Type ${label}: duplicate matrixId $($type.matrixId).") }
        if ($KnownAdapters.Count -gt 0 -and [string]$type.adapter -notin $KnownAdapters) { $errors.Add("Type ${label}: unknown adapter '$($type.adapter)'.") }
        if ([string]$type.api -notin @('beta', 'v1.0')) { $errors.Add("Type ${label}: api must be beta or v1.0.") }
        if ([int]$type.restoreLayer -lt 1 -or [int]$type.restoreLayer -gt 9) { $errors.Add("Type ${label}: restoreLayer must be between 1 and 9.") }
        if (@($type.matchKey).Count -eq 0) { $errors.Add("Type ${label}: matchKey is empty.") }
        foreach ($key in @(Get-IbrCatalogProperty $type 'matchKeyOptional' @() | Where-Object { $_ })) { if ($key -notin @($type.matchKey) -or $key -eq 'displayName') { $errors.Add("Type ${label}: matchKeyOptional '$key' must be a match key other than displayName.") } }
        if (@($type.matchKey | Where-Object { $_ -notin @(Get-IbrCatalogProperty $type 'matchKeyOptional' @()) }).Count -eq 0) { $errors.Add("Type ${label}: at least one match key must be required.") }
        $matchKeyMode = [string](Get-IbrCatalogProperty $type 'matchKeyMode' 'AllOf')
        if ($matchKeyMode -notin @('AllOf', 'AnyOf')) { $errors.Add("Type ${label}: matchKeyMode must be AllOf or AnyOf.") }
        if (@($type.readPermissions).Count -eq 0) { $errors.Add("Type ${label}: readPermissions is empty.") }

        $target = [string]$type.supportTarget
        $validated = [string]$type.supportValidated
        if ($target -notin $script:IbrSupportTargets) { $errors.Add("Type ${label}: supportTarget '$target' must be Full, Partial or ExportOnly.") }
        $evidenceText = [string](Get-IbrCatalogProperty $type 'validationEvidence' '')
        if ($evidenceText) {
            # The catalog is public: the evidence summarizes a recorded test, it never names a tenant or an object.
            if ($evidenceText -notmatch '^\d{4}-\d{2}-\d{2}, tool \d+\.\d+\.\d+') { $errors.Add("Type ${label}: validationEvidence must start with the test date and the tool version ('yyyy-MM-dd, tool x.y.z').") }
            if ($evidenceText.Length -gt 800) { $errors.Add("Type ${label}: validationEvidence is longer than 800 characters.") }
            if ($evidenceText -match '[^\x20-\x7E]') { $errors.Add("Type ${label}: validationEvidence must be printable ASCII on one line.") }
            if ($evidenceText -match '[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}|\.onmicrosoft\.com|[A-Za-z]:\\|\\\\') { $errors.Add("Type ${label}: validationEvidence names a tenant, an object id or a path; keep those in the private evidence.") }
        }
        if (-not $script:IbrSupportRank.ContainsKey($validated)) { $errors.Add("Type ${label}: supportValidated '$validated' must be None, ExportOnly, Partial or Full.") }
        elseif ($validated -ne 'None') {
            $evidence = [string](Get-IbrCatalogProperty $type 'validationEvidence' '')
            if (-not $evidence) { $errors.Add("Type ${label}: supportValidated $validated requires validationEvidence (recorded restore test).") }
            if ($script:IbrSupportTargets -contains $target -and $script:IbrSupportRank[$validated] -gt $script:IbrSupportRank[$target]) {
                $errors.Add("Type ${label}: supportValidated $validated is above supportTarget $target.")
            }
        }

        $endpoints = @($type.endpoints)
        if ($endpoints.Count -eq 0) { $errors.Add("Type ${label}: no endpoint.") }
        foreach ($endpoint in $endpoints) {
            $path = [string](Get-IbrCatalogProperty $endpoint 'path' '')
            if (-not $path.StartsWith('/') -or $path.Contains('?')) { $errors.Add("Type ${label}: endpoint path '$path' must start with / and contain no query.") ; continue }
            # A singleton is one object without id nor name (settings of the tenant): the catalog gives both. The tool never writes it:
            # a type that restores other objects marks it as built-in, and its address is never one of the write addresses.
            $singleton = Get-IbrCatalogProperty $endpoint 'singleton'
            if ($null -ne $singleton) {
                if ([string](Get-IbrCatalogProperty $singleton 'id' '') -notmatch '^[A-Za-z][A-Za-z0-9]*$' -or -not [string](Get-IbrCatalogProperty $singleton 'displayName' '')) { $errors.Add("Type ${label}: the singleton '$path' needs an id (letters and digits) and a displayName.") }
                $kept = @(@($type.flags) | Where-Object { $null -ne $_ -and [string]$_.path -eq 'id' -and [string]$_.equals -eq [string](Get-IbrCatalogProperty $singleton 'id' '') -and [string]$_.flag -eq 'BuiltIn' }).Count -gt 0
                if (($null -ne (Get-IbrCatalogProperty $type 'restore') -and -not $kept) -or [bool]$type.itemRead -or @($type.children).Count -gt 0 -or $null -ne $type.assignments) { $errors.Add("Type ${label}: a type with a singleton endpoint is backup only, without item read, children nor assignments.") }
            }
            $endpointKey = '{0} {1}' -f $type.api, $path
            if (-not $endpointOwners.ContainsKey($endpointKey)) { $endpointOwners[$endpointKey] = [Collections.Generic.List[object]]::new() }
            $endpointOwners[$endpointKey].Add($type)
        }

        foreach ($reference in @($type.references)) {
            $refKind = [string](Get-IbrCatalogProperty $reference 'kind' '')
            $refPath = [string](Get-IbrCatalogProperty $reference 'path' '')
            if (-not $refPath) { $errors.Add("Type ${label}: reference without path.") }
            if (-not $kinds.Contains($refKind)) { $errors.Add("Type ${label}: reference kind '$refKind' is not provided by any type or external kind.") }
        }
        foreach ($navigation in @(Get-IbrCatalogProperty $type 'navigationReferences' @())) {
            if (-not $kinds.Contains([string]$navigation.kind)) { $errors.Add("Type ${label}: navigation reference kind '$($navigation.kind)' is unknown.") }
        }
        foreach ($content in @($type.contentFiles)) {
            if (-not [string](Get-IbrCatalogProperty $content 'path' '') -or -not [string](Get-IbrCatalogProperty $content 'extension' '')) { $errors.Add("Type ${label}: content file entries need path and extension.") }
        }
        foreach ($child in @($type.children)) {
            if (-not [string](Get-IbrCatalogProperty $child 'name' '') -or -not [string](Get-IbrCatalogProperty $child 'path' '')) { $errors.Add("Type ${label}: children entries need name and path.") }
            # Graph refuses a nested $expand on a child collection (HTTP 400, depth 1 at most: definitionValues, test
            # tenant 2026-12-21); a per-value read (perItem) reads the next level, one GET per child value.
            $childPaths = @([string](Get-IbrCatalogProperty $child 'path' ''))
            foreach ($perItem in @(Get-IbrCatalogProperty $child 'perItem' @())) {
                if (-not [string](Get-IbrCatalogProperty $perItem 'name' '') -or -not [string](Get-IbrCatalogProperty $perItem 'path' '')) { $errors.Add("Type ${label}: perItem entries of the child '$($child.name)' need name and path.") }
                $childPaths += [string](Get-IbrCatalogProperty $perItem 'path' '')
            }
            foreach ($childPath in $childPaths) {
                if ($childPath -match '\(\s*\$expand=') { $errors.Add("Type ${label}: the child path '$childPath' nests an `$expand; Graph allows a depth of 1 on a child collection, read the next level with perItem.") }
            }
        }
        foreach ($rule in @($type.excludeWhen)) {
            if (-not [string](Get-IbrCatalogProperty $rule 'reason' '')) { $errors.Add("Type ${label}: excludeWhen rules need a reason.") }
        }
        foreach ($path in @($type.matchKey) + @($type.generatedProperties) + @($type.secretProperties)) {
            try { [void](Split-IbrObjectPath -Path ([string]$path)) } catch { $errors.Add("Type ${label}: invalid path '$path'.") }
        }
        foreach ($problem in @(Test-IbrRestoreSpec -Type $type)) { $errors.Add("Type ${label}: $problem") }
    }

    foreach ($endpointKey in $endpointOwners.Keys) {
        $owners = @($endpointOwners[$endpointKey])
        if ($owners.Count -lt 2) { continue }
        foreach ($owner in $owners) {
            if ($null -eq (Get-IbrCatalogProperty $owner 'partition')) { $errors.Add(("Endpoint {0} is shared by {1}: type {2} needs a partition." -f $endpointKey, (($owners | ForEach-Object key) -join ', '), $owner.key)) }
        }
        $literals = @{}
        foreach ($owner in $owners) {
            $partition = Get-IbrCatalogProperty $owner 'partition'
            if ($null -eq $partition) { continue }
            foreach ($value in @(Get-IbrCatalogProperty $partition 'include' @())) {
                if ($literals.ContainsKey($value)) { $errors.Add("Endpoint ${endpointKey}: partition value '$value' is included by $($literals[$value]) and $($owner.key).") }
                else { $literals[$value] = $owner.key }
            }
        }
    }
    return [string[]]$errors.ToArray()
}

function Import-IbrCatalog {
    <#
    .SYNOPSIS
        Reads and validates the catalog; throws when it is invalid.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [string[]]$KnownAdapters = @()
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Catalog not found: $Path" }
    $catalog = Read-IbrJsonFile -Path $Path
    $errors = @(Test-IbrCatalog -Catalog $catalog -KnownAdapters $KnownAdapters)
    if ($errors.Count -gt 0) { throw ("Catalog '{0}' is invalid:`n - {1}" -f $Path, ($errors -join "`n - ")) }
    return $catalog
}

function Select-IbrCatalogType {
    <#
    .SYNOPSIS
        Returns the catalog types selected by key and/or domain (all types when nothing is given).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [string[]]$Key = @(),
        [string[]]$Domain = @()
    )

    $types = @($Catalog.types)
    foreach ($requested in $Key) {
        if (-not ($types | Where-Object { $_.key -eq $requested })) { throw ("Unknown type '{0}'. Known types: {1}" -f $requested, (($types | ForEach-Object key) -join ', ')) }
    }
    foreach ($requested in $Domain) {
        if (-not ($types | Where-Object { $_.domain -eq $requested })) { throw ("Unknown domain '{0}'. Known domains: {1}" -f $requested, ((@($types | ForEach-Object domain) | Select-Object -Unique) -join ', ')) }
    }
    if ($Key.Count -eq 0 -and $Domain.Count -eq 0) { return $types }
    return @($types | Where-Object { $_.key -in $Key -or $_.domain -in $Domain })
}

function Test-IbrRuleValue {
    param($Item, [string]$Path, $Expected)
    foreach ($entry in @(Get-IbrPathValue -InputObject $Item -Path $Path)) {
        if ($null -eq $entry.Value -and $null -eq $Expected) { return $true }
        if ($null -eq $entry.Value -or $null -eq $Expected) { continue }
        if ($Expected -is [bool] -or $entry.Value -is [bool]) {
            if ([string]$entry.Value -eq [string]$Expected) { return $true }
            continue
        }
        if ([string]$entry.Value -ceq [string]$Expected) { return $true }
    }
    return $false
}

function Test-IbrPartitionMatch {
    <#
    .SYNOPSIS
        Returns $true when the item belongs to the type according to its partition (wildcards allowed).
        A missing partition property is evaluated as an empty string.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)]$Item)

    $partition = Get-IbrCatalogProperty $Type 'partition'
    if ($null -eq $partition) { return $true }
    $value = Get-IbrPropertyText -InputObject $Item -Path ([string]$partition.path)
    $include = @(Get-IbrCatalogProperty $partition 'include' @())
    $exclude = @(Get-IbrCatalogProperty $partition 'exclude' @())
    if ($include.Count -gt 0 -and -not @($include | Where-Object { $value -like $_ }).Count) { return $false }
    if (@($exclude | Where-Object { $value -like $_ }).Count) { return $false }
    return $true
}

function Get-IbrExclusionReason {
    <#
    .SYNOPSIS
        Returns the reason of the first matching excludeWhen rule, or an empty string.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)]$Item)

    foreach ($rule in @($Type.excludeWhen)) {
        if (Test-IbrRuleValue -Item $Item -Path ([string]$rule.path) -Expected $rule.equals) { return [string]$rule.reason }
    }
    return ''
}

function Get-IbrItemFlag {
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)]$Item)

    $flags = [Collections.Generic.List[string]]::new()
    foreach ($rule in @($Type.flags)) {
        if (Test-IbrRuleValue -Item $Item -Path ([string]$rule.path) -Expected $rule.equals) { $flags.Add([string]$rule.flag) }
    }
    return [string[]]$flags.ToArray()
}

function Get-IbrEndpointGroup {
    <#
    .SYNOPSIS
        Groups types by endpoint (api + path). Each group lists every catalog type that reads
        the endpoint (used for partitions) and the selected ones (used for export).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][object[]]$SelectedTypes
    )

    $selectedKeys = @($SelectedTypes | ForEach-Object key)
    $groups = [ordered]@{}
    foreach ($type in @($Catalog.types)) {
        foreach ($endpoint in @($type.endpoints)) {
            $groupKey = '{0} {1}' -f $type.api, $endpoint.path
            if (-not $groups.Contains($groupKey)) {
                $groups[$groupKey] = [pscustomobject]@{ Key = $groupKey; Api = [string]$type.api; Path = [string]$endpoint.path; Singleton = (Get-IbrCatalogProperty $endpoint 'singleton'); Types = [Collections.Generic.List[object]]::new(); Selected = [Collections.Generic.List[object]]::new() }
            }
            $groups[$groupKey].Types.Add($type)
            if ($type.key -in $selectedKeys) { $groups[$groupKey].Selected.Add($type) }
        }
    }
    return @($groups.Values | Where-Object { $_.Selected.Count -gt 0 })
}

function Get-IbrTypeReadEndpoint {
    <#
    .SYNOPSIS
        Endpoint paths where an object of a type can be read by its id: the known one (journal, backup)
        when it is an endpoint of the type, otherwise every endpoint of the type in catalog order. App
        protection has one collection per platform, and Intune answers HTTP 400 BadRequest, not 404, when
        the id of an Android policy is read in the iOS collection (test tenant, 2026-12-23).
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Type, [AllowEmptyString()][AllowNull()][string]$Known = '')
    $paths = @($Type.endpoints | ForEach-Object { [string]$_.path })
    if ($Known -and $Known -in $paths) { return @($Known) }
    return $paths
}

function Assert-IbrTypeEndpoint {
    <#
    .SYNOPSIS
        Stops when an address read from a backup or a journal is not one of the endpoints the
        catalog gives for the type: those files are not signed, so their content is not trusted
        to choose where a request goes.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Type, [AllowEmptyString()][AllowNull()][string]$Endpoint)
    if ($Endpoint -cin @($Type.endpoints | ForEach-Object { [string]$_.path })) { return }
    throw ("The Graph address '{0}' is not an address of type {1} in the catalog. Nothing is sent to it." -f $Endpoint, $Type.key)
}

function Get-IbrGraphDestination {
    <#
    .SYNOPSIS
        Graph addresses the tool may use, for Set-IbrGraphDestination: the endpoints of the
        catalog types (read and write), the templates that create endpoint security intents,
        and the lists that are only read (tenant name, groups, setting and template definitions, Windows update catalog).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Catalog)
    $write = [Collections.Generic.SortedSet[string]]::new([StringComparer]::Ordinal)
    $listed = [Collections.Generic.SortedSet[string]]::new([StringComparer]::Ordinal)
    foreach ($type in @($Catalog.types)) {
        $restore = $type.PSObject.Properties['restore']
        # The lists of a type without restore (roles, settings of the tenant) are read, never written.
        foreach ($endpoint in @($type.endpoints)) {
            $address = '/{0}{1}' -f [string]$type.api, [string]$endpoint.path
            [void]$listed.Add($address)
            # The settings of the tenant (singleton) are never written, even when the type restores other objects.
            if ($null -ne $restore -and $null -ne $restore.Value -and $null -eq (Get-IbrCatalogProperty $endpoint 'singleton')) { [void]$write.Add($address) }
        }
        if ($null -ne $restore -and $null -ne $restore.Value) {
            $createPath = $restore.Value.PSObject.Properties['createPath']
            if ($null -ne $createPath -and $createPath.Value) { [void]$write.Add(('/{0}{1}' -f [string]$type.api, [string]$createPath.Value)) }
            foreach ($child in @(Get-IbrCatalogProperty $restore.Value 'linkedChildren' @())) { [void]$write.Add(('/{0}{1}' -f [string]$type.api, [string]$child.path)) }
        }
    }
    [void]$write.Add('/beta/deviceManagement/templates')
    $read = @(@($write) + @($listed) | Select-Object -Unique) + @('/v1.0/organization', '/v1.0/groups') + @('configurationSettings', 'complianceSettings', 'configurationPolicyTemplates', 'groupPolicyDefinitions', 'windowsUpdateCatalogItems', 'roleAssignments' | ForEach-Object { '/beta/deviceManagement/' + $_ })
    return [pscustomobject]@{ Read = [string[]]$read; Write = [string[]]@($write) }
}

function Get-IbrRequiredReadPermission {
    <#
    .SYNOPSIS
        Returns the delegated read permissions needed to back up the selected types.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][object[]]$Types)

    $permissions = [Collections.Generic.SortedSet[string]]::new([StringComparer]::Ordinal)
    foreach ($type in $Types) { foreach ($permission in @($type.readPermissions)) { [void]$permissions.Add([string]$permission) } }
    # Group names are saved with assignments so groups can be mapped during a cross-tenant restore.
    [void]$permissions.Add('Group.Read.All')
    return [string[]]@($permissions)
}

Export-ModuleMember -Function @(
    'Test-IbrCatalog', 'Import-IbrCatalog', 'Select-IbrCatalogType', 'Test-IbrPartitionMatch',
    'Get-IbrExclusionReason', 'Get-IbrItemFlag', 'Get-IbrEndpointGroup', 'Get-IbrTypeReadEndpoint', 'Assert-IbrTypeEndpoint', 'Get-IbrGraphDestination', 'Get-IbrRequiredReadPermission',
    'Test-IbrRestoreSpec', 'Test-IbrAppContentNotBackedUp', 'Get-IbrContentAppType', 'Get-IbrRequiredWritePermission'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDZr4kQvWmFt2LZ
# nYM1yePwC9b/pDXYL/Y5YhX15tRDHKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIHdGEEqSBbC7U3rzR0zuBU5Pr6K5+HRE8z7BlXgWkv05MA0GCSqG
# SIb3DQEBAQUABIIBgGTVjtPBpCE6Ux7S4//Z/u3vYyJQjFvvt87fF1agmhLvQaI8
# 5oYSavstmuuR1VHJWKh+lyZ+zHIqdGJ1OnbFVxmorZ9Ve2hR/FxSElXliUxHmMox
# wYgai5P4E+azOSgzThJT+N1XWPBlM23uKlHhfxUzV1o2uFLStBDZ7boAz34CL13K
# +//OxOmjuNuWE2F5qeg1/t+9WvM+/JZDTxZ6CI02UAbJAGCmzQrH6lwY5zlQn67t
# xomKdu4mI/hcqZG52NbhCFsn38Vqoi7c7ff8mSv6RdI6BiJLNXH+ZBUJUfovdZxS
# rbjGBRc6MavC5zBo7ZzWPW37xiKWUBxvXuHnn3NEOfR+EGf+ddZcEiw8ew0dpRMp
# /R6Ig3oBtUCAvkAcduNdcBs679m6D78G3zDab1nhtMuJH9k8XX9hkvhvj973FP6G
# nj/grEIV1iDnSFytofCjMBqHoRtWZlFpsp+kcgK4Baw2fqztZA6sRvHfCO3BwM46
# 5kNGCCze8vDoeTfkK6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTBaMC8GCSqGSIb3DQEJBDEiBCAVwWY1TR4xz3XQSzPiKeW8u4JfXFx7Yg3cHlk1
# ETNqfDANBgkqhkiG9w0BAQEFAASCAgBxZ9YLuRh/j+rEjuXLXaG23GECcIstANAH
# hfC8/5ZT7cPtWg5RoQBlCAXH/rqI9ls9R1TM3bCMsp7rLlx27PJ0V9qppSCNM8YE
# KixMwDMNoqq/r7W6zMQ4jAfhjngLsBat8y8e+osvseJJUT2knecRTA8B3ZVpVeX/
# 1b+UERpcq0xLJF+nmHuJXs3VVi1VnleDLn8TdDvmc5/VgalhNZULYVo+a0atlD1B
# CgPkT94RF0qQFYoCHV60EbWP0QkDp9zsOlmbIXEOYyL966GyTL/5nd7mk0xbSzO4
# ctyfqf3k8xos05oeS/V5cO73ebdpDWsJ8gPiaPqs+jzBBy0hqX25sIoJvVFu7Bcu
# 2Gi24Du9fLjXNp+cJAGRtL1TzMeMd/5hry5j9YsnytBxhUcqT1Tdn7hwRBPiShfb
# FYKPGjcZ68vqqcDL6eR381cUtwfYdz+xouncw4hAoyJvDaxGVMgmGCVYMZCDJH44
# N9nVin1sPDl9LMAK/kPTtf7OdxPjE/vS5o/Z50NL8Ql0bjld3ch/W+6G9158lNjG
# TF3qS78XeQ22yWS9LbQdAv6GwRMB9sfEQHA86WHWbNTAPoz0uxGd+vvwCJ+Hbm6L
# yyo0nk0XGjj2ezQg7F3s5oGYgqBJj9DZvsD4MP9aaT2A9+BuiujlORvIoe1bWKZo
# 2u19arxTaw==
# SIG # End signature block
