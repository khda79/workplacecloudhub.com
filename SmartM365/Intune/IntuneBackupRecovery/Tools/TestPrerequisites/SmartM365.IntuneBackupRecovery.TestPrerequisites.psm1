#Requires -Version 7.2
Set-StrictMode -Version Latest

<#
    Test prerequisites of Smart Intune Backup & Recovery: fictitious IBR-TEST groups, assignment
    filters and scope tags in a Test tenant, for the restore validation scenarios.

    Safety rules, enforced here and tested:
    - every object name starts with 'IBR-TEST - ';
    - every created object carries a marker with its key in its description;
    - creation is idempotent: an object that already carries the marker of its key is reused;
    - an object this tool did not create is never changed or deleted: removal works only from
      the inventory file, and only when the object still has the IBR-TEST name and its marker;
    - the inventory (JSON) lists every created object with its id, written after each creation.
    Graph requests go through Invoke-IbrGraphRequest (SmartM365.IntuneBackupRecovery.Graph).
#>

$script:IbrPrereqPrefix = 'IBR-TEST - '
$script:IbrPrereqMarker = 'IBR-TEST prerequisite'
$script:IbrPrereqInventorySchema = 1
$script:IbrPrereqRequestJournal = $null
$script:IbrPrereqGuardState = $null
$script:IbrPrereqKinds = @{
    Group            = [pscustomobject]@{ Api = 'v1.0'; List = '/groups?$filter=startswith(displayName,''IBR-TEST'')&$select=id,displayName,description,mailNickname,securityEnabled,mailEnabled,groupTypes'; Item = '/groups/{0}'; Create = '/groups'; Read = 'Group.Read.All'; Write = 'Group.ReadWrite.All' }
    AssignmentFilter = [pscustomobject]@{ Api = 'beta'; List = '/deviceManagement/assignmentFilters'; Item = '/deviceManagement/assignmentFilters/{0}'; Create = '/deviceManagement/assignmentFilters'; Read = 'DeviceManagementConfiguration.Read.All'; Write = 'DeviceManagementConfiguration.ReadWrite.All' }
    ScopeTag         = [pscustomobject]@{ Api = 'beta'; List = '/deviceManagement/roleScopeTags'; Item = '/deviceManagement/roleScopeTags/{0}'; Create = '/deviceManagement/roleScopeTags'; Read = 'DeviceManagementRBAC.Read.All'; Write = 'DeviceManagementRBAC.ReadWrite.All' }
}
# Creation order: groups, then scope tags, then filters.
$script:IbrPrereqKindOrder = @('Group', 'ScopeTag', 'AssignmentFilter')

function Get-IbrPrereqProperty {
    param($InputObject, [string]$Name, $Default = $null)
    if ($null -eq $InputObject) { return $Default }
    if ($InputObject -is [Collections.IDictionary]) { if ($InputObject.Contains($Name)) { return $InputObject[$Name] } else { return $Default } }
    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return $Default }
    return $property.Value
}

function Get-IbrPrereqPrefix { return $script:IbrPrereqPrefix }

function Get-IbrPrereqMarker {
    <#
    .SYNOPSIS
        Description written on every object created by the tool; its key proves the ownership.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Key)
    return ('{0} [key={1}]. Fictitious test object created by the Smart Intune Backup & Recovery test prerequisites script; safe to delete.' -f $script:IbrPrereqMarker, $Key)
}

function Test-IbrPrereqOwned {
    <#
    .SYNOPSIS
        True when the object has the IBR-TEST name and the marker of the key (or of any key
        when Key is empty).
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)]$Object, [string]$Key = '')
    $name = [string](Get-IbrPrereqProperty $Object 'displayName' '')
    $description = [string](Get-IbrPrereqProperty $Object 'description' '')
    if (-not $name.StartsWith($script:IbrPrereqPrefix, [StringComparison]::Ordinal)) { return $false }
    if (-not $description.StartsWith($script:IbrPrereqMarker + ' [key=', [StringComparison]::Ordinal)) { return $false }
    if (-not $Key) { return $true }
    return $description.StartsWith(('{0} [key={1}].' -f $script:IbrPrereqMarker, $Key), [StringComparison]::Ordinal)
}

function Import-IbrPrereqDefinition {
    <#
    .SYNOPSIS
        Reads and checks the list of IBR-TEST objects. Refuses any name without the IBR-TEST
        prefix, duplicate keys, unknown kinds and names shared without allowDuplicateName.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Definition file not found: $Path" }
    $definition = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) | ConvertFrom-Json -Depth 20
    if ([int](Get-IbrPrereqProperty $definition 'schemaVersion' 0) -ne 1) { throw 'Definition error: schemaVersion must be 1.' }
    $objects = @(Get-IbrPrereqProperty $definition 'objects' @())
    if ($objects.Count -eq 0) { throw 'Definition error: no object.' }
    $keys = @{}
    foreach ($object in $objects) {
        $key = [string](Get-IbrPrereqProperty $object 'key' '')
        $kind = [string](Get-IbrPrereqProperty $object 'kind' '')
        $name = [string](Get-IbrPrereqProperty $object 'displayName' '')
        if ($key -notmatch '^[a-z0-9][a-z0-9-]{1,40}$') { throw "Definition error: invalid key '$key' (lower case letters, digits and dashes)." }
        if ($keys.ContainsKey($key)) { throw "Definition error: key '$key' is used twice." }
        $keys[$key] = $true
        if (-not $script:IbrPrereqKinds.ContainsKey($kind)) { throw "Definition error: object '$key' has an unknown kind '$kind' (Group, AssignmentFilter or ScopeTag)." }
        if (-not $name.StartsWith($script:IbrPrereqPrefix, [StringComparison]::Ordinal) -or $name.Length -le $script:IbrPrereqPrefix.Length) { throw "Definition error: object '$key' must be named '$($script:IbrPrereqPrefix)...' (found '$name')." }
        if ($kind -eq 'Group' -and [string](Get-IbrPrereqProperty $object 'mailNickname' '') -notmatch '^ibr-test-[a-z0-9-]+$') { throw "Definition error: group '$key' needs a mailNickname starting with 'ibr-test-'." }
        if ($kind -eq 'AssignmentFilter' -and (-not [string](Get-IbrPrereqProperty $object 'platform' '') -or -not [string](Get-IbrPrereqProperty $object 'rule' ''))) { throw "Definition error: filter '$key' needs a platform and a rule." }
    }
    foreach ($group in ($objects | Group-Object { '{0}|{1}' -f $_.kind, $_.displayName } | Where-Object Count -gt 1)) {
        foreach ($object in $group.Group) {
            if (-not [bool](Get-IbrPrereqProperty $object 'allowDuplicateName' $false)) { throw ("Definition error: name '{0}' is used by several objects: set allowDuplicateName on each of them." -f $object.displayName) }
        }
    }
    $nicknames = @($objects | Where-Object kind -eq 'Group' | ForEach-Object mailNickname)
    if (@($nicknames | Select-Object -Unique).Count -ne $nicknames.Count) { throw 'Definition error: two groups have the same mailNickname.' }
    foreach ($absent in @(Get-IbrPrereqProperty $definition 'mustNotExist' @())) {
        if (-not ([string]$absent.displayName).StartsWith($script:IbrPrereqPrefix, [StringComparison]::Ordinal)) { throw "Definition error: mustNotExist name '$($absent.displayName)' must start with '$($script:IbrPrereqPrefix)'." }
        if (-not $script:IbrPrereqKinds.ContainsKey([string]$absent.kind)) { throw "Definition error: mustNotExist kind '$($absent.kind)' is unknown." }
        if (@($objects | Where-Object { $_.kind -eq $absent.kind -and $_.displayName -eq $absent.displayName }).Count -gt 0) { throw "Definition error: '$($absent.displayName)' is both created and expected to be absent." }
    }
    return $definition
}

function Get-IbrPrereqPermission {
    <#
    .SYNOPSIS
        Delegated Microsoft Graph permissions needed: read for -WhatIf, read and write to create
        or remove.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([string[]]$Kind = $script:IbrPrereqKindOrder, [switch]$Write)
    $scopes = foreach ($name in $Kind) { if ($Write) { $script:IbrPrereqKinds[$name].Write } else { $script:IbrPrereqKinds[$name].Read } }
    return @($scopes | Select-Object -Unique)
}

function Get-IbrPrereqMissingPermission {
    <#
    .SYNOPSIS
        Required permissions that the signed-in session does not have (a ReadWrite scope covers
        its Read scope).
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([string[]]$Required, [string[]]$Granted)
    return @($Required | Where-Object { $_ -notin $Granted -and ($_ -replace '\.Read\.All$', '.ReadWrite.All') -notin $Granted })
}

function Assert-IbrPrereqTargetProfile {
    <#
    .SYNOPSIS
        Refuses any tenant profile that is not a delegated Test profile allowed to restore.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$TenantProfile)
    $environment = [string](Get-IbrPrereqProperty $TenantProfile 'Environment' '')
    $usage = [string](Get-IbrPrereqProperty $TenantProfile 'Usage' 'BackupAndRestore')
    $authMode = [string](Get-IbrPrereqProperty $TenantProfile 'AuthMode' '')
    if ($environment -ne 'Test') { throw ("Tenant profile '{0}' has Environment={1}: IBR-TEST prerequisites are created only in a tenant profile with Environment=Test." -f $TenantProfile.Name, $environment) }
    if ($usage -eq 'BackupOnly') { throw ("Tenant profile '{0}' is BackupOnly: nothing is ever written to it." -f $TenantProfile.Name) }
    if ($authMode -ne 'Delegated') { throw ("Tenant profile '{0}' uses AuthMode={1}: IBR-TEST prerequisites need a delegated sign-in." -f $TenantProfile.Name, $authMode) }
}

function Assert-IbrPrereqConfirmTenant {
    <#
    .SYNOPSIS
        Checks the typed target tenant id: a GUID, equal to the connected tenant when known.
    #>
    [CmdletBinding()]
    param([AllowEmptyString()][string]$ConfirmTenant, [string]$ConnectedTenantId = '')
    $guid = [guid]::Empty
    if (-not $ConfirmTenant) { throw 'This script writes to the tenant: give -ConfirmTenant with the id (GUID) of the target tenant. Run it with -WhatIf first to see the connected tenant id.' }
    if (-not [guid]::TryParse($ConfirmTenant, [ref]$guid)) { throw "-ConfirmTenant must be the tenant id (GUID), not '$ConfirmTenant'." }
    if ($ConnectedTenantId -and $guid -ne [guid]$ConnectedTenantId) { throw ("-ConfirmTenant {0} does not match the connected tenant {1}. Nothing was written." -f $ConfirmTenant, $ConnectedTenantId) }
}

function Resolve-IbrPrereqTenantId {
    <#
    .SYNOPSIS
        Tenant id of a domain from the public OpenID configuration of Microsoft Entra ID
        (no Graph request, no permission).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Domain)
    $document = Invoke-RestMethod -Method Get -Uri ("https://login.microsoftonline.com/{0}/v2.0/.well-known/openid-configuration" -f [Uri]::EscapeDataString($Domain)) -TimeoutSec 30 -ErrorAction Stop
    $match = [regex]::Match([string]$document.issuer, '/([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})/')
    if (-not $match.Success) { throw "The tenant id of $Domain could not be read from its OpenID configuration." }
    return $match.Groups[1].Value
}

function Assert-IbrPrereqConnectedTenant {
    <#
    .SYNOPSIS
        Checks that the connected tenant is the tenant of the profile (its id, or the id of its
        domain), before any request. Returns the checked tenant id.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)][psobject]$TenantProfile,
        [Parameter(Mandatory = $true)][string]$ConnectedTenantId,
        [scriptblock]$Resolver = { param($Domain) Resolve-IbrPrereqTenantId -Domain $Domain }
    )
    $configured = [string](Get-IbrPrereqProperty $TenantProfile 'TenantId' '')
    if (-not $configured) { throw ("Tenant profile '{0}' has no TenantId: the connected tenant cannot be checked." -f $TenantProfile.Name) }
    $guid = [guid]::Empty
    $expected = if ([guid]::TryParse($configured, [ref]$guid)) { $configured } else { [string](& $Resolver $configured) }
    if (-not [guid]::TryParse($expected, [ref]$guid)) { throw "The tenant id of $configured could not be resolved." }
    if ([guid]$ConnectedTenantId -ne $guid) { throw ("Connected tenant {0} is not the tenant of profile '{1}' ({2} = {3}). Nothing is read or written." -f $ConnectedTenantId, $TenantProfile.Name, $configured, $expected) }
    return $guid.ToString()
}

# Requests the tool may send: the three collections and their items, nothing else.
$script:IbrPrereqReadPattern = @('^GET /v1\.0/groups$', '^GET /v1\.0/groups/[0-9a-fA-F-]{36}$', '^GET /beta/deviceManagement/(assignmentFilters|roleScopeTags)(/[A-Za-z0-9-]{1,64})?$')
$script:IbrPrereqCreatePattern = @('^POST /v1\.0/groups$', '^POST /beta/deviceManagement/(assignmentFilters|roleScopeTags)$')
$script:IbrPrereqRemovePattern = @('^DELETE /v1\.0/groups/[0-9a-fA-F-]{36}$', '^DELETE /beta/deviceManagement/(assignmentFilters|roleScopeTags)/[A-Za-z0-9-]{1,64}$')

function Enable-IbrPrereqRequestGuard {
    <#
    .SYNOPSIS
        Request lock, in the Graph transport and not only in the calling script. Every request
        is journaled (method, path, query, outcome). Only the GET requests of the tool and the
        writes of the mode are sent: Read (simulation: the engine session is also read only),
        Create (POST to the three collections) or Remove (DELETE of one item). Anything else
        is refused before it leaves the computer and trips the guard: the run stops.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][ValidateSet('Read', 'Create', 'Remove')][string]$Mode, [scriptblock]$InnerTransport)
    $allowed = @($script:IbrPrereqReadPattern)
    if ($Mode -eq 'Create') { $allowed += $script:IbrPrereqCreatePattern }
    if ($Mode -eq 'Remove') { $allowed += $script:IbrPrereqRemovePattern }
    $readOnly = $Mode -eq 'Read'
    Set-IbrGraphSessionMode -Mode $(if ($readOnly) { 'ReadOnly' } else { 'ReadWrite' }) -WhatIf:$false -Confirm:$false
    $journal = [Collections.Generic.List[object]]::new()
    $state = [pscustomobject]@{ Tripped = $false; Mode = $Mode }
    $script:IbrPrereqRequestJournal = $journal
    $script:IbrPrereqGuardState = $state
    $inner = $InnerTransport
    Set-IbrGraphTransport -Transport {
        param($Method, $Uri, $Body)
        $parsed = [Uri]$Uri
        $entry = [pscustomobject]@{ time = [datetime]::UtcNow.ToString('HH:mm:ss'); method = [string]$Method; path = $parsed.AbsolutePath; query = [Uri]::UnescapeDataString($parsed.Query); outcome = '' }
        $journal.Add($entry)
        $key = '{0} {1}' -f $Method, $parsed.AbsolutePath
        if ($state.Tripped -or -not @($allowed | Where-Object { $key -match $_ }).Count) {
            $entry.outcome = 'Refused'
            $state.Tripped = $true
            throw ("[Request guard] {0} refused: not an expected request of the {1} mode. The run stops." -f $key, $state.Mode)
        }
        try {
            $response = if ($null -ne $inner) { & $inner $Method $Uri $Body }
            elseif (-not [string]::IsNullOrEmpty($Body)) { Invoke-MgGraphRequest -Method $Method -Uri $Uri -Body $Body -ContentType 'application/json' -OutputType Json -ErrorAction Stop }
            else { Invoke-MgGraphRequest -Method $Method -Uri $Uri -OutputType Json -ErrorAction Stop }
            $entry.outcome = 'OK'
            return $response
        }
        catch {
            $status = $null
            $responseProperty = $_.Exception.PSObject.Properties['Response']
            if ($null -ne $responseProperty -and $null -ne $responseProperty.Value) { $status = [int]$responseProperty.Value.StatusCode }
            $entry.outcome = if ($status) { "HTTP $status" } else { 'Error' }
            throw
        }
    }.GetNewClosure()
    if ($readOnly -and (Get-IbrGraphSessionMode) -ne 'ReadOnly') { throw 'The Graph session could not be set read only: simulation stopped.' }
}

function Enable-IbrPrereqReadOnlyGuard {
    <#
    .SYNOPSIS
        Simulation lock: read-only engine session and GET-only transport (see Enable-IbrPrereqRequestGuard).
    #>
    [CmdletBinding()]
    param([scriptblock]$InnerTransport)
    Enable-IbrPrereqRequestGuard -Mode Read -InnerTransport $InnerTransport
}

function Test-IbrPrereqGuardTripped {
    [CmdletBinding()]
    [OutputType([bool])]
    param()
    return ($null -ne $script:IbrPrereqGuardState -and [bool]$script:IbrPrereqGuardState.Tripped)
}
function Get-IbrPrereqRequestJournal {
    [CmdletBinding()]
    param()
    if ($null -eq $script:IbrPrereqRequestJournal) { return @() }
    return $script:IbrPrereqRequestJournal.ToArray()
}

function Disable-IbrPrereqReadOnlyGuard {
    [CmdletBinding()]
    param()
    Set-IbrGraphTransport -Transport $null
    $script:IbrPrereqGuardState = $null
}

function Get-IbrPrereqDefaultInventoryPath {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$TenantId)
    $root = [Environment]::GetFolderPath('LocalApplicationData')
    return (Join-Path $root ('SmartM365\IntuneBackupRecovery\TestPrerequisites\{0}.inventory.json' -f $TenantId))
}

function New-IbrPrereqInventory {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$TenantId, [string]$TenantProfileName = '')
    return [pscustomobject]@{
        schemaVersion = $script:IbrPrereqInventorySchema
        tool          = 'Smart Intune Backup & Recovery test prerequisites'
        tenantId      = $TenantId
        tenantProfile = $TenantProfileName
        createdUtc    = [datetime]::UtcNow.ToString('o')
        updatedUtc    = [datetime]::UtcNow.ToString('o')
        objects       = [Collections.Generic.List[object]]::new()
    }
}

function Read-IbrPrereqInventory {
    <#
    .SYNOPSIS
        Reads an inventory file; returns $null when it does not exist. Refuses another tenant.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [string]$TenantId = '')
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    $raw = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) | ConvertFrom-Json -Depth 20
    if ([int](Get-IbrPrereqProperty $raw 'schemaVersion' 0) -ne $script:IbrPrereqInventorySchema) { throw "Inventory $Path has an unsupported schemaVersion." }
    if ($TenantId -and [string]$raw.tenantId -ne $TenantId) { throw ("Inventory {0} belongs to tenant {1}, not to the connected tenant {2}. Nothing was changed." -f $Path, $raw.tenantId, $TenantId) }
    $list = [Collections.Generic.List[object]]::new()
    foreach ($entry in @(Get-IbrPrereqProperty $raw 'objects' @())) {
        if ($null -eq $entry) { continue }
        if (-not $script:IbrPrereqKinds.ContainsKey([string]$entry.kind)) { throw "Inventory $Path has an unknown kind '$($entry.kind)'." }
        if ([string]$entry.id -notmatch '^[A-Za-z0-9-]{1,64}$') { throw "Inventory $Path has an invalid id for '$($entry.key)'." }
        $list.Add($entry)
    }
    $raw.objects = $list
    return $raw
}

function Save-IbrPrereqInventory {
    <#
    .SYNOPSIS
        Writes the inventory atomically (temporary file, then replace).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Inventory, [Parameter(Mandatory = $true)][string]$Path)
    $Inventory.updatedUtc = [datetime]::UtcNow.ToString('o')
    $directory = Split-Path -Path $Path -Parent
    if ($directory) { [IO.Directory]::CreateDirectory($directory) | Out-Null }
    $json = ConvertTo-Json -InputObject $Inventory -Depth 20
    $temporary = $Path + '.tmp'
    [IO.File]::WriteAllText($temporary, $json, [Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $temporary -Destination $Path -Force
}

function Get-IbrPrereqTenantObject {
    <#
    .SYNOPSIS
        Reads the IBR-TEST objects (name prefix) of each kind in the tenant. GET only.
    #>
    [CmdletBinding()]
    param([string[]]$Kind = $script:IbrPrereqKindOrder)
    $result = @{}
    foreach ($name in $Kind) {
        $spec = $script:IbrPrereqKinds[$name]
        $items = @(Get-IbrGraphCollection -Uri $spec.List -Api $spec.Api -Step "Read $name")
        $result[$name] = @($items | Where-Object { ([string](Get-IbrPrereqProperty $_ 'displayName' '')).StartsWith($script:IbrPrereqPrefix, [StringComparison]::Ordinal) })
    }
    return $result
}

function Get-IbrPrereqInventoryEntry {
    param($Inventory, [string]$Key)
    if ($null -eq $Inventory) { return $null }
    return @($Inventory.objects | Where-Object { $_.key -eq $Key }) | Select-Object -First 1
}

function New-IbrPrereqPlan {
    <#
    .SYNOPSIS
        Compares the definition with the tenant and the inventory. Actions per object:
        Exists (marker found and in the inventory), Adopt (marker found, not yet in the
        inventory), Create, Conflict (never written: same name without the marker, or the
        marker on several objects). mustNotExist names found are reported as Warning.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Definition,
        [Parameter(Mandatory = $true)][hashtable]$Existing,
        $Inventory
    )
    $plan = [Collections.Generic.List[object]]::new()
    $objects = @($Definition.objects | Sort-Object { [array]::IndexOf($script:IbrPrereqKindOrder, [string]$_.kind) })
    foreach ($object in $objects) {
        $kind = [string]$object.kind
        $inKind = @($Existing[$kind])
        $owned = @($inKind | Where-Object { Test-IbrPrereqOwned -Object $_ -Key $object.key })
        $foreign = @($inKind | Where-Object { $_.displayName -eq $object.displayName -and -not (Test-IbrPrereqOwned -Object $_) })
        $entry = Get-IbrPrereqInventoryEntry -Inventory $Inventory -Key $object.key
        $item = [pscustomobject]@{ key = [string]$object.key; kind = $kind; displayName = [string]$object.displayName; action = ''; id = ''; reason = '' }
        if ($owned.Count -gt 1) {
            $item.action = 'Conflict'
            $item.reason = ('{0} objects carry the marker of {1}: nothing is created or changed; check them by hand.' -f $owned.Count, $object.key)
        }
        elseif ($owned.Count -eq 1) {
            $item.id = [string]$owned[0].id
            if ($null -ne $entry -and [string]$entry.id -eq $item.id -and [string]$entry.status -ne 'Removed') { $item.action = 'Exists'; $item.reason = 'Already created by this script.' }
            else { $item.action = 'Adopt'; $item.reason = 'Found with the marker of this key: added to the inventory, not changed.' }
        }
        elseif ($foreign.Count -gt 0 -and -not [bool](Get-IbrPrereqProperty $object 'allowDuplicateName' $false)) {
            $item.action = 'Conflict'
            $item.reason = ('An object named {0} that this script did not create exists (id {1}): it is not touched and nothing is created for this key.' -f $object.displayName, (($foreign | ForEach-Object id) -join ', '))
        }
        else {
            $item.action = 'Create'
            $item.reason = if ($null -ne $entry -and [string]$entry.status -ne 'Removed') { 'In the inventory but no longer in the tenant: created again.' } else { 'Not in the tenant.' }
        }
        $plan.Add($item)
    }
    foreach ($absent in @(Get-IbrPrereqProperty $Definition 'mustNotExist' @())) {
        $found = @(@($Existing[[string]$absent.kind]) | Where-Object { $_.displayName -eq $absent.displayName })
        $item = [pscustomobject]@{ key = ''; kind = [string]$absent.kind; displayName = [string]$absent.displayName; action = 'Absent'; id = ''; reason = 'Must not exist: not found, as expected.' }
        if ($found.Count -gt 0) {
            $item.action = 'Warning'
            $item.id = (($found | ForEach-Object id) -join ', ')
            $item.reason = 'Must not exist for the unresolved mapping scenario, but exists: it is not touched; rename or delete it by hand if it is a test object.'
        }
        $plan.Add($item)
    }
    return $plan.ToArray()
}

function New-IbrPrereqBody {
    param([Parameter(Mandatory = $true)][psobject]$Object)
    $marker = Get-IbrPrereqMarker -Key $Object.key
    switch ([string]$Object.kind) {
        'Group' { return [ordered]@{ displayName = $Object.displayName; description = $marker; mailEnabled = $false; mailNickname = $Object.mailNickname; securityEnabled = $true; groupTypes = @() } }
        'AssignmentFilter' { return [ordered]@{ displayName = $Object.displayName; description = $marker; platform = $Object.platform; rule = $Object.rule; assignmentFilterManagementType = 'devices'; roleScopeTagIds = @('0') } }
        'ScopeTag' { return [ordered]@{ displayName = $Object.displayName; description = $marker } }
    }
}

function Test-IbrPrereqCreatedObject {
    <#
    .SYNOPSIS
        Reads a created object back by id and compares it with its definition. Returns the
        differences (empty when the object is as expected).
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Object, [Parameter(Mandatory = $true)][string]$Id)
    $spec = $script:IbrPrereqKinds[[string]$Object.kind]
    $current = Invoke-IbrGraphRequest -Method GET -Uri ($spec.Item -f $Id) -Api $spec.Api -Step ("Verify $($Object.kind)")
    $problems = [Collections.Generic.List[string]]::new()
    if ([string](Get-IbrPrereqProperty $current 'id' '') -ne $Id) { $problems.Add('id') }
    if (-not (Test-IbrPrereqOwned -Object $current -Key $Object.key)) { $problems.Add('name or marker') }
    if ([string](Get-IbrPrereqProperty $current 'displayName' '') -cne [string]$Object.displayName) { $problems.Add('displayName') }
    switch ([string]$Object.kind) {
        'Group' {
            if (-not [bool](Get-IbrPrereqProperty $current 'securityEnabled' $false)) { $problems.Add('securityEnabled') }
            if ([bool](Get-IbrPrereqProperty $current 'mailEnabled' $true)) { $problems.Add('mailEnabled') }
            if ([string](Get-IbrPrereqProperty $current 'mailNickname' '') -ne [string]$Object.mailNickname) { $problems.Add('mailNickname') }
            if (@(Get-IbrPrereqProperty $current 'groupTypes' @()).Count -ne 0) { $problems.Add('groupTypes') }
        }
        'AssignmentFilter' {
            if ([string](Get-IbrPrereqProperty $current 'platform' '') -ne [string]$Object.platform) { $problems.Add('platform') }
            if ([string](Get-IbrPrereqProperty $current 'rule' '') -ne [string]$Object.rule) { $problems.Add('rule') }
        }
    }
    return $problems.ToArray()
}

function Set-IbrPrereqInventoryEntry {
    param($Inventory, [psobject]$PlanItem, [string]$Status, [string]$Verified = '')
    $now = [datetime]::UtcNow.ToString('o')
    $previous = Get-IbrPrereqInventoryEntry -Inventory $Inventory -Key $PlanItem.key
    if ($null -ne $previous) { [void]$Inventory.objects.Remove($previous) }
    $Inventory.objects.Add([pscustomobject]@{ key = $PlanItem.key; kind = $PlanItem.kind; displayName = $PlanItem.displayName; id = $PlanItem.id; status = $Status; verified = $Verified; recordedUtc = $now; removedUtc = '' })
}

function Invoke-IbrPrereqCreate {
    <#
    .SYNOPSIS
        Applies the Create and Adopt items of a plan. Refuses a plan with a Conflict. Each
        created object is saved in the inventory at once (an interrupted run loses nothing),
        then read back and checked. The run stops at the first failure, failed check or
        unexpected request.
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory = $true)][psobject]$Definition,
        [Parameter(Mandatory = $true)][object[]]$Plan,
        [Parameter(Mandatory = $true)][psobject]$Inventory,
        [Parameter(Mandatory = $true)][string]$InventoryPath
    )
    if ((Get-IbrGraphSessionMode) -eq 'ReadOnly') { throw 'The Graph session is read only (simulation): nothing is written.' }
    if (@($Plan | Where-Object action -eq 'Conflict').Count -gt 0) { throw 'The plan has conflicts: nothing is written. Resolve them by hand (see the plan), then run again.' }
    $results = [Collections.Generic.List[object]]::new()
    foreach ($item in $Plan) {
        if ($item.action -eq 'Adopt') {
            Set-IbrPrereqInventoryEntry -Inventory $Inventory -PlanItem $item -Status 'Adopted'
            Save-IbrPrereqInventory -Inventory $Inventory -Path $InventoryPath
            $results.Add([pscustomobject]@{ key = $item.key; displayName = $item.displayName; action = 'Adopt'; status = 'Adopted'; id = $item.id; message = '' })
            continue
        }
        if ($item.action -ne 'Create') { continue }
        $object = @($Definition.objects | Where-Object key -eq $item.key)[0]
        $spec = $script:IbrPrereqKinds[$item.kind]
        if (-not $PSCmdlet.ShouldProcess($item.displayName, ('Create {0} ({1})' -f $item.kind, $item.key))) { continue }
        try {
            $created = Invoke-IbrGraphRequest -Method POST -Uri $spec.Create -Api $spec.Api -Body (New-IbrPrereqBody -Object $object) -Step ("Create $($item.kind)") -MaxRetries 0
            $item.id = [string](Get-IbrPrereqProperty $created 'id' '')
            if (-not $item.id) { throw 'Graph returned no id.' }
        }
        catch {
            Write-IbrLog ('Creation of {0} {1} failed: {2}' -f $item.kind, $item.displayName, $_.Exception.Message) -Level ERROR
            $results.Add([pscustomobject]@{ key = $item.key; displayName = $item.displayName; action = 'Create'; status = 'Failed'; id = ''; message = $_.Exception.Message })
            break
        }
        Set-IbrPrereqInventoryEntry -Inventory $Inventory -PlanItem $item -Status 'Created' -Verified 'Pending'
        Save-IbrPrereqInventory -Inventory $Inventory -Path $InventoryPath
        Write-IbrLog ('Created {0} {1} ({2}), id {3}; recorded in the inventory.' -f $item.kind, $item.displayName, $item.key, $item.id)
        $problems = @()
        $checkError = ''
        # Directory replication: a new group can take a few seconds to be readable by id.
        for ($attempt = 1; $attempt -le 4; $attempt++) {
            try { $problems = @(Test-IbrPrereqCreatedObject -Object $object -Id $item.id); $checkError = ''; break }
            catch {
                $checkError = $_.Exception.Message
                if ((Get-IbrGraphErrorStatus -ErrorRecord $_) -ne 404 -or (Test-IbrPrereqGuardTripped)) { break }
                Start-Sleep -Seconds (3 * $attempt)
            }
        }
        $verified = if ($checkError) { 'Failed' } elseif ($problems.Count -gt 0) { 'Different' } else { 'Verified' }
        (Get-IbrPrereqInventoryEntry -Inventory $Inventory -Key $item.key).verified = $verified
        Save-IbrPrereqInventory -Inventory $Inventory -Path $InventoryPath
        $message = if ($checkError) { 'Check failed: ' + $checkError } elseif ($problems.Count -gt 0) { 'Different from the definition: ' + ($problems -join ', ') } else { '' }
        $results.Add([pscustomobject]@{ key = $item.key; displayName = $item.displayName; action = 'Create'; status = $(if ($verified -eq 'Verified') { 'Created' } else { 'CreatedNotVerified' }); verified = $verified; id = $item.id; message = $message })
        if ($verified -ne 'Verified') {
            Write-IbrLog ('Check of {0} {1} ({2}): {3}. The run stops.' -f $item.kind, $item.displayName, $item.id, $message) -Level ERROR
            break
        }
        Write-IbrLog ('Checked {0} {1}: read back by id, name, marker and properties as defined.' -f $item.kind, $item.displayName)
    }
    return $results.ToArray()
}

function New-IbrPrereqRemovalPlan {
    <#
    .SYNOPSIS
        Removal plan built from the inventory only. An object is removed only when it still
        exists with the IBR-TEST name and the marker of its key; otherwise it is skipped.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Inventory, [string[]]$Key = @())
    $plan = [Collections.Generic.List[object]]::new()
    $entries = @($Inventory.objects | Where-Object { [string]$_.status -in @('Created', 'Adopted') -and ($Key.Count -eq 0 -or $_.key -in $Key) })
    $entries = @($entries | Sort-Object { - [array]::IndexOf($script:IbrPrereqKindOrder, [string]$_.kind) })
    foreach ($entry in $entries) {
        $spec = $script:IbrPrereqKinds[[string]$entry.kind]
        $item = [pscustomobject]@{ key = [string]$entry.key; kind = [string]$entry.kind; displayName = [string]$entry.displayName; id = [string]$entry.id; action = ''; reason = '' }
        try {
            $current = Invoke-IbrGraphRequest -Method GET -Uri ($spec.Item -f $entry.id) -Api $spec.Api -Step ("Read $($entry.kind)") -MaxRetries 2
            if (Test-IbrPrereqOwned -Object $current -Key $entry.key) { $item.action = 'Remove'; $item.reason = 'Created by this script; name and marker unchanged.' }
            else { $item.action = 'Skip'; $item.reason = ('Changed since its creation (now {0}): its name or marker is no longer the IBR-TEST one, so it is not deleted.' -f [string](Get-IbrPrereqProperty $current 'displayName' '')) }
        }
        catch {
            if ((Get-IbrGraphErrorStatus -ErrorRecord $_) -eq 404) { $item.action = 'AlreadyGone'; $item.reason = 'No longer in the tenant.' }
            else { $item.action = 'Skip'; $item.reason = 'Could not be read: ' + $_.Exception.Message }
        }
        $plan.Add($item)
    }
    return $plan.ToArray()
}

function Invoke-IbrPrereqRemove {
    <#
    .SYNOPSIS
        Deletes the Remove items of a removal plan (by id, never by name) and records each one
        in the inventory. Groups go to the Entra ID deleted items (restorable for 30 days).
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory = $true)][object[]]$Plan,
        [Parameter(Mandatory = $true)][psobject]$Inventory,
        [Parameter(Mandatory = $true)][string]$InventoryPath
    )
    if ((Get-IbrGraphSessionMode) -eq 'ReadOnly') { throw 'The Graph session is read only (simulation): nothing is deleted.' }
    $results = [Collections.Generic.List[object]]::new()
    foreach ($item in $Plan) {
        $entry = Get-IbrPrereqInventoryEntry -Inventory $Inventory -Key $item.key
        if ($item.action -eq 'AlreadyGone') {
            $entry.status = 'Removed'; $entry.removedUtc = [datetime]::UtcNow.ToString('o')
            Save-IbrPrereqInventory -Inventory $Inventory -Path $InventoryPath
            $results.Add([pscustomobject]@{ key = $item.key; displayName = $item.displayName; status = 'AlreadyGone'; id = $item.id; message = '' })
            continue
        }
        if ($item.action -ne 'Remove') { continue }
        if ($null -eq $entry -or [string]$entry.id -ne $item.id) { throw "The plan item $($item.key) does not match the inventory: nothing more is deleted." }
        if (-not $PSCmdlet.ShouldProcess(('{0} ({1})' -f $item.displayName, $item.id), ('Delete {0}' -f $item.kind))) { continue }
        $spec = $script:IbrPrereqKinds[$item.kind]
        try {
            Invoke-IbrGraphRequest -Method DELETE -Uri ($spec.Item -f $item.id) -Api $spec.Api -Step ("Delete $($item.kind)") | Out-Null
            $status = 'Removed'
        }
        catch {
            if ((Get-IbrGraphErrorStatus -ErrorRecord $_) -eq 404) { $status = 'AlreadyGone' }
            else {
                Write-IbrLog ('Deletion of {0} {1} failed: {2}' -f $item.kind, $item.displayName, $_.Exception.Message) -Level ERROR
                $results.Add([pscustomobject]@{ key = $item.key; displayName = $item.displayName; status = 'Failed'; id = $item.id; message = $_.Exception.Message })
                continue
            }
        }
        $entry.status = 'Removed'; $entry.removedUtc = [datetime]::UtcNow.ToString('o')
        Save-IbrPrereqInventory -Inventory $Inventory -Path $InventoryPath
        Write-IbrLog ('Deleted {0} {1} ({2}), id {3}.' -f $item.kind, $item.displayName, $item.key, $item.id)
        $results.Add([pscustomobject]@{ key = $item.key; displayName = $item.displayName; status = $status; id = $item.id; message = '' })
    }
    return $results.ToArray()
}

Export-ModuleMember -Function @(
    'Get-IbrPrereqPrefix', 'Get-IbrPrereqMarker', 'Test-IbrPrereqOwned', 'Import-IbrPrereqDefinition',
    'Get-IbrPrereqPermission', 'Get-IbrPrereqMissingPermission', 'Assert-IbrPrereqTargetProfile', 'Assert-IbrPrereqConfirmTenant',
    'Resolve-IbrPrereqTenantId', 'Assert-IbrPrereqConnectedTenant', 'Enable-IbrPrereqRequestGuard', 'Enable-IbrPrereqReadOnlyGuard', 'Disable-IbrPrereqReadOnlyGuard', 'Test-IbrPrereqGuardTripped', 'Get-IbrPrereqRequestJournal',
    'Get-IbrPrereqDefaultInventoryPath', 'New-IbrPrereqInventory', 'Read-IbrPrereqInventory', 'Save-IbrPrereqInventory',
    'Get-IbrPrereqTenantObject', 'New-IbrPrereqPlan', 'Invoke-IbrPrereqCreate', 'New-IbrPrereqRemovalPlan', 'Invoke-IbrPrereqRemove'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBqDpqStmmpL9Ov
# zI6UMBjc/DepF4HoXejGZZKCGsDCxqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIJQKx/IYk2SVObzd9oCIJiZjMCYgw0/0SPes+OTDTqjrMA0GCSqG
# SIb3DQEBAQUABIIBgDV8W6qqqb+HMQ/IP3BYsi3MOTyK0fBFltOaK15tspCHhIkG
# 5S8L7SnG716aPmxE63O5Jy7VpIxxJwAUHCPA5kP8gL+k6ye5Y7I96Dv6UViqVqBX
# +PspyJPFV/XNjilUNnVlJ7y3nJUBYwMfilmK/awT+yQ8uc74AgWRXgQUHwIm8Wtk
# gI5V2J7kyfmRaa958V2IaO0jo5WI53O4a8twLBQSR3RBEQk4KEpJ224ZFnfRF+Mf
# EZTjZMOBjH0u5bpx6jmPKE2gC92gq8+tAOrvcxJVoHccPPWPuo+lsJI8oLudVNYj
# fsPFsNwygLHrqbLFEGymDzDHXYPQ4XGJxKZYTueM5B82wDUWVkUAj3Q39OMzUZKk
# qZWmKcPbI47XdHA0OhXjJUggsH8elz0DVMC66GV6rPuQmM71WXBqvJgKfNHVpTIX
# GoypOJoUbZggCYCMM6EKq/dunkrQ1ak2CaQR6Xo5/vBU7FJnizLPOdzYo/uhi9z9
# 0tHcC44S3rJLLVUw+KGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MjBaMC8GCSqGSIb3DQEJBDEiBCBziMofnz9FWtQG0y99P4iNNDQowtxvLVjq5xkO
# qXbmzDANBgkqhkiG9w0BAQEFAASCAgCAXWaOjFSD5edctnOxqoHwI41ZgRexBdGX
# 3llcYbcAlq7WVT7yBzF03TP4Z53nxG0A+/epk7eui8KGVWj1XUaoC4dT9X+YooFy
# a+06fEG0sqycIN738z5+Bafj86HwEBhjB9UP5cA8THreAmc2b0aOMxDVhu8Hp5D0
# w9+GpSro5Q4E2HELE4Jkph79y4kNcTG8qF5BTBQoMmleODimBYEt05Mhe2A0Af5m
# adlUkMwHe7hszBqlbVq5NGWjQAqxxG/0GahRsU+6fhayxtI1/Qr1V41XE+2zrgUh
# +Zz96BtGfZ6zupjzDT9DfG6el3NDFHWfQ+Mj+X+DHc4yXCGbDffMEficxdSE38ts
# knbqmUGcZiRJEsg6BkSzwT5TxbO5Yp/oQMPLjjqP0lXbP4+INhU03e8EJRbwUzLc
# YfGndJnmbipRE+f4ZXq+qjMKtaEHTmQCkNQzveJlurTuoB2LxvX2Ji7oflqgcKXk
# lwB4dC4jJiAuefcpqFs72qbaCNd8R1C9xeWRYW9MB5KQV5Qlks2zhWafcD1OCn7L
# MqAeP3WUczgXSaV6aFU4AYtvL3LeO/NSYy1KPJC3VP7fpCBYayg0+kjbZ3vU0eN6
# X3vs2mE1D64DkGrAJl0HHvynk7g1osAjqAj1m82H0isk6VkBe7X3JfhSkYeFUoKc
# 86MLfm1Faw==
# SIG # End signature block
