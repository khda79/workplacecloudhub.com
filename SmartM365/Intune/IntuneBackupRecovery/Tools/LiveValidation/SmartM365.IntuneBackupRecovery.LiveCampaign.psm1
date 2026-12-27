#Requires -Version 7.5
<#
.SYNOPSIS
    Live validation campaign: several live scenarios (restore, rollback, read-only verification)
    run one after the other in one PowerShell session with one Microsoft Graph sign-in.

.DESCRIPTION
    The campaign file lists the steps. Before the sign-in every step is checked offline (tool,
    parameters, unique scenario names, a dry run before each write, writes allowed with
    -AllowWrite only) and the scopes of all steps are joined, so the sign-in asks once for every
    permission the campaign needs. Then, per step: the session is still signed in to the
    confirmed tenant (checked before the step), the step gets its own evidence folder and log,
    and runs through the scenario functions of the live validation module (guard, dry run in the
    same session before any write, write policy limited to the planned writes, validation,
    idempotence). The campaign stops at the first step that does not pass, never repeats a step
    and never retries a write; an expired session stops it cleanly (SessionExpired). The session
    is disconnected at the end, whatever happened.

    Placeholders let a step use the result of an earlier step of the same campaign:
    {{runFolder:<scenario>}}, {{journalSha256:<scenario>}} (journal of that run folder, taken when
    that step ended), {{summary:<scenario>}} (summary.json of that step) and
    {{targetId:<scenario>[:<type>[:<n>]]}} (id of the object, or of the n-th one, the step wrote).

    Probe campaigns ("probe": true) diagnose a create that Graph refuses: a restore step that
    writes may accept a refusal (acceptRefusal: an HTTP 4xx status other than 408 and 429). The
    step ends Refused only when its one write was the planned POST, Graph answered exactly that
    status, the restore journal records the creation as not done (NotCreated) and nothing else
    was written; the cause is then isolated, the next steps are skipped up to the steps of the
    Final phase (read only), which still run. Any other failure stops the campaign as usual.

.VERSION
    1.1.0
#>

Set-StrictMode -Version Latest

$script:IbrLiveCampaignParameter = @{
    Restore  = @('BackupPath', 'Mode', 'AssignmentMode', 'IncludeType', 'IncludeKey', 'MappingFile', 'ExpectedAction', 'ExpectedBlocked', 'ExpectedWrite', 'MaxWrites', 'PrerequisiteInventory', 'Execute', 'AcceptPartial', 'SkipIdempotence', 'IdempotenceAttempts', 'IdempotenceDelaySeconds', 'ExpectedNotSent', 'ResumeRunFolder', 'Packages')
    Rollback = @('RunFolder', 'Seq', 'ExpectedOperation', 'ExpectedWrite', 'MaxWrites', 'ExpectedJournalSha256', 'PrerequisiteInventory', 'Execute', 'VerifyAttempts', 'VerifyDelaySeconds')
    Verify   = @('RunFolder', 'RefSeq', 'PrerequisiteInventory', 'PrerequisiteBaseline', 'AppendReconciliation')
    Backup   = @('IncludeType', 'ExpectPresent', 'ExpectAbsentPrefix', 'CompareWith', 'PrerequisiteInventory', 'PackageSource', 'ExpectPackage')
}
$script:IbrLiveCampaignArray = @('IncludeType', 'IncludeKey', 'ExpectedAction', 'ExpectedBlocked', 'ExpectedWrite', 'ExpectedNotSent', 'ExpectedOperation', 'Seq', 'RefSeq', 'ExpectPresent', 'ExpectPackage')
$script:IbrLiveCampaignSwitch = @('Execute', 'AcceptPartial', 'SkipIdempotence', 'AppendReconciliation', 'Packages')
$script:IbrLiveCampaignPlaceholder = '\{\{(runFolder|journalSha256|summary|targetId|backupPath):([A-Za-z0-9-]{1,40})(?::([A-Za-z0-9]+)(?::([0-9]{1,2}))?)?\}\}'
# Step properties that describe the step (report, plan) and are not tool parameters.
$script:IbrLiveCampaignMeta = @('tool', 'scenario', 'afterDryRun', 'phase', 'typeKey', 'purpose', 'sideWrite', 'acceptRefusal')
$script:IbrLiveCampaignMaxSteps = 600

#region Campaign file

function Import-IbrLiveCampaign {
    <#
    .SYNOPSIS
        Reads a campaign file and returns it with normalized steps: Tool, Scenario, AfterDryRun and
        Parameters (parameter names of the scenario tools). Checks nothing against a tenant.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    $document = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    return (ConvertTo-IbrLiveCampaign -Document $document)
}

function ConvertTo-IbrLiveCampaign {
    <#
    .SYNOPSIS
        Normalizes a campaign document (parsed JSON or hashtable): names, tenant, steps.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][object]$Document)
    $document = if ($Document -is [Collections.IDictionary]) { [pscustomobject]$Document } else { $Document }
    $get = { param($Object, [string]$Name) $property = $Object.PSObject.Properties[$Name]; if ($null -eq $property) { return $null }; return $property.Value }
    $steps = [Collections.Generic.List[object]]::new()
    $index = 0
    foreach ($raw in @(& $get $document 'steps')) {
        $index++
        if ($null -eq $raw) { continue }
        $rawObject = if ($raw -is [Collections.IDictionary]) { [pscustomobject]$raw } else { $raw }
        $tool = [string](& $get $rawObject 'tool')
        $parameters = [ordered]@{}
        $unknown = [Collections.Generic.List[string]]::new()
        $known = @(if ($script:IbrLiveCampaignParameter.ContainsKey($tool)) { $script:IbrLiveCampaignParameter[$tool] })
        foreach ($property in $rawObject.PSObject.Properties) {
            if ($property.Name -in $script:IbrLiveCampaignMeta) { continue }
            $name = @($known | Where-Object { $_ -eq $property.Name })
            if ($name.Count -eq 0) { $unknown.Add($property.Name); continue }
            $value = $property.Value
            if ($name[0] -in $script:IbrLiveCampaignArray) { $value = @($value | Where-Object { $null -ne $_ } | ForEach-Object { if ($name[0] -in @('Seq', 'RefSeq')) { [int]$_ } else { [string]$_ } }) }
            elseif ($name[0] -in $script:IbrLiveCampaignSwitch) { $value = [bool]$value }
            elseif ($name[0] -in @('MaxWrites', 'VerifyAttempts', 'VerifyDelaySeconds', 'IdempotenceAttempts', 'IdempotenceDelaySeconds')) { $value = [int]$value }
            else { $value = [string]$value }
            $parameters[$name[0]] = $value
        }
        $steps.Add([pscustomobject]@{
                Index = $index; Tool = $tool; Scenario = [string](& $get $rawObject 'scenario'); AfterDryRun = [string](& $get $rawObject 'afterDryRun')
                Phase = [string](& $get $rawObject 'phase'); TypeKey = [string](& $get $rawObject 'typeKey'); Purpose = [string](& $get $rawObject 'purpose')
                Parameters = $parameters; Unknown = @($unknown); AcceptRefusal = [int](& $get $rawObject 'acceptRefusal')
            })
    }
    $allowList = @(@(& $get $document 'allowList') | Where-Object { $null -ne $_ } | ForEach-Object {
            $entry = if ($_ -is [Collections.IDictionary]) { [pscustomobject]$_ } else { $_ }
            [pscustomobject]@{ method = [string](& $get $entry 'method'); path = [string](& $get $entry 'path') }
        })
    return [pscustomobject]@{
        Name = [string](& $get $document 'name'); Tenant = [string](& $get $document 'tenant'); ConfirmTenant = [string](& $get $document 'confirmTenant')
        PrerequisiteInventory = [string](& $get $document 'prerequisiteInventory'); NamePrefix = [string](& $get $document 'namePrefix')
        ContinueAfterDryRunProblem = [bool](& $get $document 'continueAfterDryRunProblem')
        Probe = [bool](& $get $document 'probe')
        AllowAssignmentsPending = [bool](& $get $document 'allowAssignmentsPending')
        IsolateTypeFailures = [bool](& $get $document 'isolateTypeFailures')
        SharedTypes = @(@(& $get $document 'sharedTypes') | Where-Object { $_ } | ForEach-Object { [string]$_ })
        RegistryFrom = [string](& $get $document 'registryFrom')
        RegistryExpect = @(@(& $get $document 'registryExpect') | Where-Object { $null -ne $_ })
        RegistryProbe = @(@(& $get $document 'registryProbe') | Where-Object { $_ } | ForEach-Object { [string]$_ })
        DiagnosticRead = @(@(& $get $document 'diagnosticRead') | Where-Object { $_ } | ForEach-Object { [string]$_ })
        AllowList = $allowList; Types = @(@(& $get $document 'types') | Where-Object { $null -ne $_ }); Steps = @($steps)
    }
}

function New-IbrLiveTypeCampaign {
    <#
    .SYNOPSIS
        Builds the D1 to D5 campaign document of one object of one type: D1 create (MissingOnly),
        D2 update (MissingAndUpdate, only with -UpdateBackup), D3 rollback of the update, D4
        rollback of the creation, D5 read-only verification of the D1 run. Each write step comes
        after its dry run with the same parameters; every write is expected on the collection of
        the type and on the id created by D1 only. Returns a hashtable (ConvertTo-Json -Depth 8
        writes the campaign file).
    .PARAMETER CreateChildWrite
        Child writes of the creation, as the dry run lists them (for example
        'POST <collection>/<new id>/localizedNotificationMessages').
    .PARAMETER UpdateChildWrite
        Child writes of the update and of its rollback. {{targetId:d1}} stands for the created id,
        <child id> for the id of a child item created by D1 (localized message of a template).
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory = $true)][ValidatePattern('^[A-Za-z0-9-]{1,30}$')][string]$Name,
        [Parameter(Mandatory = $true)][string]$Tenant,
        [Parameter(Mandatory = $true)][string]$ConfirmTenant,
        [Parameter(Mandatory = $true)][string]$TypeKey,
        [Parameter(Mandatory = $true)][string]$SourceId,
        [Parameter(Mandatory = $true)][ValidatePattern('^/(beta|v1\.0)/')][string]$CollectionPath,
        [Parameter(Mandatory = $true)][string]$CreateBackup,
        [string]$UpdateBackup = '',
        [ValidateSet('PATCH', 'PUT')][string]$UpdateMethod = 'PATCH',
        [string[]]$CreateChildWrite = @(),
        [string[]]$UpdateChildWrite = @(),
        [string]$PrerequisiteInventory = '',
        [ValidateRange(0, 60)][int]$VerifyDelaySeconds = 3
    )
    $d = { param([string]$Step) '{0}-{1}' -f $Name, $Step }
    $created = '{{targetId:' + (& $d 'd1') + '}}'
    $key = '{0}|{1}' -f $TypeKey, $SourceId
    $create = [ordered]@{ backupPath = $CreateBackup; mode = 'MissingOnly'; includeKey = @($key); expectedAction = @("Create:$TypeKey"); expectedWrite = @(@("POST $CollectionPath") + @($CreateChildWrite)) }
    $steps = [Collections.Generic.List[object]]::new()
    $steps.Add(([ordered]@{ tool = 'Restore'; scenario = (& $d 'd1-dry') } + $create))
    $steps.Add(([ordered]@{ tool = 'Restore'; scenario = (& $d 'd1'); afterDryRun = (& $d 'd1-dry'); execute = $true; maxWrites = @($create.expectedWrite).Count } + $create))
    if ($UpdateBackup) {
        $updateWrites = @(@("$UpdateMethod $CollectionPath/$created") + @($UpdateChildWrite | ForEach-Object { $_.Replace('{{targetId:d1}}', $created) }))
        $update = [ordered]@{ backupPath = $UpdateBackup; mode = 'MissingAndUpdate'; includeKey = @($key); expectedAction = @("Update:$TypeKey"); expectedWrite = $updateWrites }
        $steps.Add(([ordered]@{ tool = 'Restore'; scenario = (& $d 'd2-dry') } + $update))
        $steps.Add(([ordered]@{ tool = 'Restore'; scenario = (& $d 'd2'); afterDryRun = (& $d 'd2-dry'); execute = $true; maxWrites = $updateWrites.Count } + $update))
        $undoUpdate = [ordered]@{ runFolder = '{{runFolder:' + (& $d 'd2') + '}}'; expectedOperation = @("UPDATE:$TypeKey"); expectedWrite = $updateWrites; expectedJournalSha256 = '{{journalSha256:' + (& $d 'd2') + '}}'; verifyDelaySeconds = $VerifyDelaySeconds }
        $steps.Add(([ordered]@{ tool = 'Rollback'; scenario = (& $d 'd3-dry') } + $undoUpdate))
        $steps.Add(([ordered]@{ tool = 'Rollback'; scenario = (& $d 'd3'); afterDryRun = (& $d 'd3-dry'); execute = $true; maxWrites = $updateWrites.Count } + $undoUpdate))
    }
    $undoCreate = [ordered]@{ runFolder = '{{runFolder:' + (& $d 'd1') + '}}'; expectedOperation = @("CREATE:$TypeKey"); expectedWrite = @("DELETE $CollectionPath/$created"); expectedJournalSha256 = '{{journalSha256:' + (& $d 'd1') + '}}'; verifyDelaySeconds = $VerifyDelaySeconds }
    $steps.Add(([ordered]@{ tool = 'Rollback'; scenario = (& $d 'd4-dry') } + $undoCreate))
    $steps.Add(([ordered]@{ tool = 'Rollback'; scenario = (& $d 'd4'); afterDryRun = (& $d 'd4-dry'); execute = $true; maxWrites = 1 } + $undoCreate))
    $steps.Add([ordered]@{ tool = 'Verify'; scenario = (& $d 'd5'); runFolder = '{{runFolder:' + (& $d 'd1') + '}}'; prerequisiteBaseline = '{{summary:' + (& $d 'd1-dry') + '}}' })
    $document = [ordered]@{ name = $Name; tenant = $Tenant; confirmTenant = $ConfirmTenant; steps = @($steps) }
    if ($PrerequisiteInventory) { $document['prerequisiteInventory'] = $PrerequisiteInventory }
    return $document
}

function Test-IbrLiveCampaign {
    <#
    .SYNOPSIS
        Offline checks of a campaign; returns the problems (empty when it may start). A step that
        writes needs -AllowWrite, MaxWrites of at least 1, its expected writes and actions, and a
        passed dry run of the same tool with the same parameters earlier in the campaign.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Campaign, [switch]$AllowWrite)
    $problems = [Collections.Generic.List[string]]::new()
    if ($Campaign.Name -notmatch '^[A-Za-z0-9-]{1,30}$') { $problems.Add('The campaign name must be 1 to 30 letters, digits or dashes.') }
    if (-not $Campaign.Tenant) { $problems.Add('The campaign names no tenant profile (tenant).') }
    $confirmed = [guid]::Empty
    if (-not [guid]::TryParse($Campaign.ConfirmTenant, [ref]$confirmed) -or $confirmed -eq [guid]::Empty) { $problems.Add('confirmTenant must be the tenant id (GUID) of the test tenant.') }
    if (@($Campaign.Steps).Count -eq 0) { $problems.Add('The campaign has no step.') }
    $registryFrom = [string](Get-IbrLiveCampaignValue -Object $Campaign -Name 'RegistryFrom')
    if ($registryFrom) {
        if (-not (Test-Path -LiteralPath $registryFrom -PathType Leaf)) { $problems.Add(('registryFrom: the registry of created objects is not found: {0}' -f $registryFrom)) }
        if (@(Get-IbrLiveCampaignValue -Object $Campaign -Name 'AllowList').Count -eq 0) { $problems.Add('registryFrom needs an allow list: the writes are limited to the objects of that registry.') }
    }
    $registryExpect = @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'RegistryExpect' | Where-Object { $null -ne $_ })
    if ($registryExpect.Count -gt 0 -and -not $registryFrom) { $problems.Add('registryExpect needs registryFrom.') }
    # Diagnostic reads of the Intune service (subscription, branding): GET only, read-only campaigns only.
    $diagnosticRead = @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'DiagnosticRead' | Where-Object { $_ })
    if ($diagnosticRead.Count -gt 0 -and @($Campaign.Steps | Where-Object { [bool]$_.Parameters['Execute'] }).Count -gt 0) { $problems.Add('diagnosticRead is allowed only in a campaign without any write step.') }
    foreach ($read in $diagnosticRead) {
        if ([string]$read -notmatch '^/(beta|v1\.0)/deviceManagement(/[A-Za-z0-9/._-]+)?(\?[^\s#]*)?$') { $problems.Add(('diagnosticRead: {0} is not a /beta or /v1.0 deviceManagement path (GET only).' -f $read)) }
    }
    foreach ($probe in @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'RegistryProbe' | Where-Object { $_ })) {
        if (-not $registryFrom) { $problems.Add('registryProbe needs registryFrom.'); break }
        if ([string]$probe -notmatch '^/(beta|v1\.0)/deviceManagement/[A-Za-z0-9/._-]+(\?[^\s#]*)?$') { $problems.Add(('registryProbe: {0} is not a /beta or /v1.0 deviceManagement path (GET only).' -f $probe)) }
    }
    # Ids a write may name with {id}: those of registryFrom (cleanup of an earlier run), checked offline.
    $registeredIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if ($registryFrom -and (Test-Path -LiteralPath $registryFrom -PathType Leaf)) {
        foreach ($entry in @((Get-Content -LiteralPath $registryFrom -Raw | ConvertFrom-Json).objects)) { if ($entry.state -eq 'Present') { [void]$registeredIds.Add([string]$entry.id) } }
        foreach ($expect in $registryExpect) {
            $expectId = [string](Get-IbrLiveCampaignValue -Object $expect -Name 'id')
            if (-not $registeredIds.Contains($expectId)) { $problems.Add(('registryExpect: {0} is not an object Present in the registry.' -f $expectId)) }
        }
    }
    if ([bool](Get-IbrLiveCampaignValue -Object $Campaign -Name 'ContinueAfterDryRunProblem') -and @($Campaign.Steps | Where-Object { [bool]$_.Parameters['Execute'] }).Count -gt 0) { $problems.Add('continueAfterDryRunProblem is allowed only in a campaign without any write step.') }
    $probeCampaign = [bool](Get-IbrLiveCampaignValue -Object $Campaign -Name 'Probe')
    foreach ($step in @($Campaign.Steps)) {
        $accept = [int](Get-IbrLiveCampaignValue -Object $step -Name 'AcceptRefusal')
        if ($accept -eq 0) { continue }
        $label = 'Step {0} ({1})' -f $step.Index, $step.Scenario
        if (-not $probeCampaign) { $problems.Add("${label}: acceptRefusal is allowed only in a probe campaign (probe: true).") }
        if ($accept -lt 400 -or $accept -gt 499 -or $accept -in @(408, 429)) { $problems.Add("${label}: acceptRefusal must be an HTTP 4xx status other than 408 and 429.") }
        if ($step.Tool -ne 'Restore' -or -not [bool]$step.Parameters['Execute']) { $problems.Add("${label}: acceptRefusal is only for a restore step that writes.") }
        elseif ([int]$step.Parameters['MaxWrites'] -ne 1 -or @($step.Parameters['ExpectedWrite']).Count -ne 1 -or -not ([string]@($step.Parameters['ExpectedWrite'])[0]).StartsWith('POST ')) { $problems.Add("${label}: a step that accepts a refusal sends exactly one write, a POST (MaxWrites 1).") }
    }
    if ($probeCampaign) {
        $final = @($Campaign.Steps | Where-Object { $_.Phase -eq 'Final' })
        if ($final.Count -eq 0) { $problems.Add('A probe campaign ends with at least one step of the Final phase (read-only check).') }
        if (@($final | Where-Object { [bool]$_.Parameters['Execute'] }).Count -gt 0) { $problems.Add('The Final phase of a probe campaign never writes.') }
        $firstFinal = if ($final.Count -gt 0) { @($final)[0].Index } else { 0 }
        if (@($Campaign.Steps | Where-Object { $_.Index -gt $firstFinal -and $_.Phase -ne 'Final' }).Count -gt 0 -and $firstFinal -gt 0) { $problems.Add('In a probe campaign the steps of the Final phase come last.') }
    }
    # AssignmentsPending was removed in 0.3.0: the late assignments of global-run7 to run9 were a key mismatch (intent).
    if ([bool](Get-IbrLiveCampaignValue -Object $Campaign -Name 'AllowAssignmentsPending')) { $problems.Add('allowAssignmentsPending is no longer supported: assignments are verified by the post-restore reads only.') }
    if ([bool](Get-IbrLiveCampaignValue -Object $Campaign -Name 'IsolateTypeFailures') -and $probeCampaign) { $problems.Add('isolateTypeFailures is not allowed in a probe campaign (a probe stops at its first refusal).') }
    if (@($Campaign.Steps).Count -gt $script:IbrLiveCampaignMaxSteps) { $problems.Add(('A campaign has at most {0} steps.' -f $script:IbrLiveCampaignMaxSteps)) }
    $allowList = @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'AllowList')
    foreach ($entry in $allowList) { if ($entry.method -notin @('POST', 'PATCH', 'PUT', 'DELETE') -or $entry.path -notmatch '^/(beta|v1\.0)/') { $problems.Add(('Allow list entry "{0} {1}": a write method and a Graph path are expected.' -f $entry.method, $entry.path)) } }
    $seen = @{}
    foreach ($step in @($Campaign.Steps)) {
        $label = 'Step {0} ({1})' -f $step.Index, $(if ($step.Scenario) { $step.Scenario } else { 'no scenario' })
        if (-not $script:IbrLiveCampaignParameter.ContainsKey($step.Tool)) { $problems.Add("${label}: tool must be Restore, Rollback, Verify or Backup."); continue }
        if ($step.Scenario -notmatch '^[A-Za-z0-9-]{1,40}$') { $problems.Add("${label}: scenario must be 1 to 40 letters, digits or dashes.") }
        elseif ($seen.ContainsKey($step.Scenario)) { $problems.Add("${label}: the scenario name is already used by step $($seen[$step.Scenario].Index); a campaign never runs a step twice.") }
        foreach ($name in @($step.Unknown)) { $problems.Add("${label}: unknown parameter '$name' for the $($step.Tool) tool.") }
        $p = $step.Parameters
        switch ($step.Tool) {
            'Restore' { if (-not $p.Contains('BackupPath')) { $problems.Add("${label}: BackupPath is required.") } elseif ([string]$p['BackupPath'] -match '\.ibrenc$') { $problems.Add("${label}: encrypted archives are not accepted by the live validation tools.") } }
            'Rollback' { if (-not $p.Contains('RunFolder')) { $problems.Add("${label}: RunFolder is required.") }; if (-not $p.Contains('ExpectedOperation')) { $problems.Add("${label}: ExpectedOperation is required.") } }
            'Verify' { if (-not $p.Contains('RunFolder')) { $problems.Add("${label}: RunFolder is required.") } }
            'Backup' { if (@($p['IncludeType']).Count -eq 0) { $problems.Add("${label}: IncludeType is required.") } }
        }
        foreach ($match in @(Get-IbrLiveCampaignReference -Parameters $p)) {
            if (-not $seen.ContainsKey($match.Scenario)) { $problems.Add("${label}: {{$($match.Kind):$($match.Scenario)}} names no earlier step.") }
            elseif ($match.Kind -in @('runFolder', 'journalSha256', 'targetId') -and -not ($seen[$match.Scenario].Tool -eq 'Restore' -and [bool]$seen[$match.Scenario].Parameters['Execute'])) { $problems.Add("${label}: {{$($match.Kind):$($match.Scenario)}} needs a Restore step with Execute.") }
            elseif ($match.Kind -eq 'backupPath' -and $seen[$match.Scenario].Tool -ne 'Backup') { $problems.Add("${label}: {{backupPath:$($match.Scenario)}} needs a Backup step.") }
        }
        $execute = [bool]$p['Execute']
        if ($execute) {
            if (-not $AllowWrite) { $problems.Add("${label}: the step writes (Execute) and the campaign was not started with -AllowWrite.") }
            if (-not $p.Contains('MaxWrites') -or [int]$p['MaxWrites'] -lt 1) { $problems.Add("${label}: a step that writes needs MaxWrites of at least 1.") }
            if (@($p['ExpectedWrite']).Count -eq 0) { $problems.Add("${label}: a step that writes needs its ExpectedWrite list.") }
            if ($step.Tool -eq 'Restore' -and @($p['ExpectedBlocked'] | Where-Object { $_ }).Count -gt 0) { $problems.Add("${label}: a restore that writes cannot expect a blocked item.") }
            if ($step.Tool -eq 'Restore' -and @($p['ExpectedAction']).Count -eq 0) { $problems.Add("${label}: a restore that writes needs its ExpectedAction list.") }
            if ($step.Tool -eq 'Rollback' -and -not $p.Contains('ExpectedJournalSha256')) { $problems.Add("${label}: a rollback that writes needs ExpectedJournalSha256.") }
            if ($step.Tool -eq 'Restore' -and @($p['ExpectedNotSent'] | Where-Object { $_ }).Count -gt 0) {
                # Interrupted restore (F5): stopped by the engine write policy at a creation POST, nothing sent after it.
                if ($p.Contains('ResumeRunFolder')) { $problems.Add("${label}: a restore is either interrupted (ExpectedNotSent) or a resume (ResumeRunFolder).") }
                if (-not ([string]@($p['ExpectedNotSent'])[0]).StartsWith('POST ')) { $problems.Add("${label}: the first write of ExpectedNotSent must be the creation POST where the run stops.") }
                if ([int]$p['MaxWrites'] -ne @($p['ExpectedWrite']).Count) { $problems.Add("${label}: an interrupted restore sends exactly its ExpectedWrite list (MaxWrites = their number).") }
                if ($p.Contains('Mode') -and [string]$p['Mode'] -ne 'MissingOnly') { $problems.Add("${label}: an interrupted restore runs in MissingOnly mode.") }
                if ($allowList.Count -gt 0) { foreach ($write in @($p['ExpectedNotSent'])) { $general = ConvertTo-IbrLiveCampaignGeneralWrite -Write ([string]$write); if (-not @($allowList | Where-Object { ('{0} {1}' -f $_.method, $_.path) -ceq $general }).Count) { $problems.Add("${label}: $general (not sent) is outside the allow list.") } } }
            }
            if ($step.Tool -eq 'Restore' -and $p.Contains('ResumeRunFolder')) {
                $resumed = [regex]::Match([string]$p['ResumeRunFolder'], '^\{\{runFolder:([A-Za-z0-9-]{1,40})\}\}$')
                if (-not $resumed.Success) { $problems.Add("${label}: ResumeRunFolder must name the interrupted step of this campaign ({{runFolder:<scenario>}}).") }
                elseif ($seen.ContainsKey($resumed.Groups[1].Value)) {
                    $interrupted = $seen[$resumed.Groups[1].Value]
                    if (@($interrupted.Parameters['ExpectedNotSent'] | Where-Object { $_ }).Count -eq 0) { $problems.Add("${label}: the step it resumes ($($interrupted.Scenario)) is not an interrupted restore (ExpectedNotSent).") }
                    foreach ($name in @('BackupPath', 'IncludeType', 'IncludeKey', 'MappingFile', 'AssignmentMode', 'Packages')) { if ((ConvertTo-Json -InputObject $interrupted.Parameters[$name] -Compress -Depth 5) -ne (ConvertTo-Json -InputObject $p[$name] -Compress -Depth 5)) { $problems.Add("${label}: the resume differs from the interrupted step on $name.") } }
                }
            }
            if ($step.Tool -eq 'Verify') { $problems.Add("${label}: a verification never writes.") }
            if ($step.Tool -eq 'Backup') { $problems.Add("${label}: a live backup never writes.") }
            if ($allowList.Count -gt 0) {
                foreach ($write in @($p['ExpectedWrite'])) {
                    $general = ConvertTo-IbrLiveCampaignGeneralWrite -Write ([string]$write)
                    if (-not @($allowList | Where-Object { ('{0} {1}' -f $_.method, $_.path) -ceq $general }).Count -and -not ($registeredIds.Count -gt 0 -and (Test-IbrLiveCampaignWriteAllowed -Write $general -AllowList $allowList -CreatedId $registeredIds))) { $problems.Add("${label}: the write '$general' is not in the allow list of the campaign.") }
                }
            }
            if (-not $step.AfterDryRun) { $problems.Add("${label}: a step that writes names its dry run (afterDryRun).") }
            elseif (-not $seen.ContainsKey($step.AfterDryRun)) { $problems.Add("${label}: afterDryRun '$($step.AfterDryRun)' names no earlier step.") }
            else {
                $dry = $seen[$step.AfterDryRun]
                $difference = Compare-IbrLiveCampaignParameter -Write $step -DryRun $dry
                if ($difference) { $problems.Add("${label}: $difference") }
            }
        }
        elseif ($step.AfterDryRun) { $problems.Add("${label}: afterDryRun is only for a step that writes.") }
        if ($step.Scenario -match '^[A-Za-z0-9-]{1,40}$' -and -not $seen.ContainsKey($step.Scenario)) { $seen[$step.Scenario] = $step }
    }
    return @($problems)
}

function Get-IbrLiveCampaignReference {
    <#
    .SYNOPSIS
        Placeholders used in the parameters of a step: Kind, Scenario, TypeKey.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][Collections.IDictionary]$Parameters)
    foreach ($value in @($Parameters.Values)) {
        foreach ($text in @($value)) {
            foreach ($match in [regex]::Matches([string]$text, $script:IbrLiveCampaignPlaceholder)) {
                [pscustomobject]@{ Kind = $match.Groups[1].Value; Scenario = $match.Groups[2].Value; TypeKey = $match.Groups[3].Value }
            }
        }
    }
}

function Compare-IbrLiveCampaignParameter {
    <#
    .SYNOPSIS
        Returns why a write step does not match its dry run (same tool, dry run without Execute,
        same parameters apart from Execute and MaxWrites), or an empty string.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$Write, [Parameter(Mandatory = $true)][psobject]$DryRun)
    if ($DryRun.Tool -ne $Write.Tool) { return ("its dry run '{0}' is a {1} step, not {2}." -f $DryRun.Scenario, $DryRun.Tool, $Write.Tool) }
    if ([bool]$DryRun.Parameters['Execute']) { return ("its dry run '{0}' writes (Execute)." -f $DryRun.Scenario) }
    $names = @(@($Write.Parameters.Keys) + @($DryRun.Parameters.Keys) | Where-Object { $_ -notin @('Execute', 'MaxWrites') } | Select-Object -Unique)
    foreach ($name in $names) {
        $a = ConvertTo-Json -InputObject $Write.Parameters[$name] -Compress -Depth 5
        $b = ConvertTo-Json -InputObject $DryRun.Parameters[$name] -Compress -Depth 5
        if ($a -ne $b) { return ("its dry run '{0}' differs on {1}." -f $DryRun.Scenario, $name) }
    }
    return ''
}

function Resolve-IbrLiveCampaignParameter {
    <#
    .SYNOPSIS
        Replaces the placeholders of a step with the results of the earlier steps (just before the
        step starts). Throws when a value is not known.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][Collections.IDictionary]$Parameters, [Parameter(Mandatory = $true)][Collections.IDictionary]$Results)
    $resolve = {
        param([string]$Text)
        return [regex]::Replace($Text, $script:IbrLiveCampaignPlaceholder, {
                param($match)
                $kind = $match.Groups[1].Value; $scenario = $match.Groups[2].Value; $typeKey = $match.Groups[3].Value
                if (-not $Results.Contains($scenario)) { throw "No result for step '$scenario'." }
                $result = $Results[$scenario]
                switch ($kind) {
                    'summary' { return [string]$result.SummaryFile }
                    'backupPath' { if (-not $result.BackupPath) { throw "Step '$scenario' left no backup." }; return [string]$result.BackupPath }
                    'runFolder' { if (-not $result.RunFolder) { throw "Step '$scenario' left no run folder." }; return [string]$result.RunFolder }
                    'journalSha256' { if (-not $result.JournalSha256) { throw "Step '$scenario' left no journal." }; return [string]$result.JournalSha256 }
                    'targetId' {
                        $ids = @($result.Targets | Where-Object { $_.targetId -and (-not $typeKey -or $_.typeKey -eq $typeKey) } | ForEach-Object { [string]$_.targetId } | Select-Object -Unique)
                        # {{targetId:<scenario>:<type>:<n>}}: the n-th object that step wrote.
                        if ($match.Groups[4].Success) { $n = [int]$match.Groups[4].Value; if ($n -lt 1 -or $n -gt $ids.Count) { throw ("Step '{0}' wrote {1} object(s) of type {2}: no number {3}." -f $scenario, $ids.Count, $typeKey, $n) }; return $ids[$n - 1] }
                        if ($ids.Count -ne 1) { throw ("Step '{0}' wrote {1} object(s){2}: {{targetId}} needs exactly one." -f $scenario, $ids.Count, $(if ($typeKey) { " of type $typeKey" } else { '' })) }
                        return $ids[0]
                    }
                }
            })
    }
    $resolved = [ordered]@{}
    foreach ($name in @($Parameters.Keys)) {
        $value = $Parameters[$name]
        if ($value -is [string]) { $resolved[$name] = & $resolve $value }
        elseif ($value -is [array] -and $name -notin @('Seq', 'RefSeq')) { $resolved[$name] = [string[]]@($value | ForEach-Object { & $resolve ([string]$_) }) }
        else { $resolved[$name] = $value }
    }
    return $resolved
}

function ConvertTo-IbrLiveCampaignGeneralWrite {
    <#
    .SYNOPSIS
        Write of a step in the form of the allow list: {{targetId:...}} becomes {id}.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Write)
    return [regex]::Replace($Write, '\{\{targetId:[^}]+\}\}', '{id}')
}

function Test-IbrLiveCampaignWriteAllowed {
    <#
    .SYNOPSIS
        True when a write ("METHOD /beta/path") matches an entry of the allow list, segment by
        segment: {id} only matches an id created by this campaign, <new id> the same or the literal
        placeholder of a dry run, <child id> any segment; everything else is compared exactly.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory = $true)][string]$Write,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$AllowList,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][Collections.Generic.HashSet[string]]$CreatedId
    )
    $method, $path = $Write.Split(' ', 2)
    if (-not $path) { return $false }
    $segments = $path.Trim('/').Split('/')
    foreach ($entry in @($AllowList)) {
        if ([string]$entry.method -cne $method) { continue }
        $expected = ([string]$entry.path).Trim('/').Split('/')
        if ($expected.Count -ne $segments.Count) { continue }
        $match = $true
        for ($i = 0; $i -lt $expected.Count -and $match; $i++) {
            $e = $expected[$i]; $s = $segments[$i]
            $match = switch ($e) {
                '{id}' { $CreatedId.Contains($s) }
                '<new id>' { $s -ceq '<new id>' -or $CreatedId.Contains($s) }
                '<child id>' { [bool]$s }
                default { $e -ceq $s }
            }
        }
        if ($match) { return $true }
    }
    return $false
}

function Test-IbrLiveCampaignRefusal {
    <#
    .SYNOPSIS
        True when a failed probe step is exactly the refusal it accepts: its only write was the
        planned POST, Graph answered that HTTP status, and the restore journal records the
        creation as not done (CREATE Failed, createResult NotCreated, no creation succeeded).
    #>
    [CmdletBinding()]
    param([AllowEmptyString()][string]$SummaryFile, [AllowEmptyString()][string]$RunFolder, [Parameter(Mandatory = $true)][string]$ExpectedWrite, [Parameter(Mandatory = $true)][int]$Status)
    $why = { param($Text) [pscustomobject]@{ Accepted = $false; Reason = $Text; Diagnostic = '' } }
    $sent = @(Get-IbrLiveCampaignSentWrite -SummaryFile $SummaryFile)
    if ($sent.Count -ne 1 -or $sent[0] -cne $ExpectedWrite) { return (& $why ('writes sent: {0}' -f $(if ($sent.Count) { $sent -join ', ' } else { 'none' }))) }
    $summary = Get-Content -LiteralPath $SummaryFile -Raw | ConvertFrom-Json
    $line = @(@($summary.requests.list) | Where-Object { ([string]$_).StartsWith($ExpectedWrite + ' -> ') })
    $match = if ($line.Count -eq 1) { [regex]::Match([string]$line[0], ' -> HTTP (?<s>\d{3})(?: \((?<d>.*)\))?$') } else { $null }
    if ($null -eq $match -or -not $match.Success -or [int]$match.Groups['s'].Value -ne $Status) { return (& $why ('Graph did not answer HTTP {0}: {1}' -f $Status, ($line -join ' | '))) }
    $journalFile = if ($RunFolder) { Join-Path $RunFolder 'journal.jsonl' } else { '' }
    if (-not $journalFile -or -not (Test-Path -LiteralPath $journalFile -PathType Leaf)) { return (& $why 'no restore journal') }
    $entries = @(Get-Content -LiteralPath $journalFile | Where-Object { $_.Trim() } | ForEach-Object { $_ | ConvertFrom-Json })
    $created = @($entries | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Succeeded' })
    $failed = @($entries | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Failed' -and $_.PSObject.Properties['createResult'] -and [string]$_.createResult -eq 'NotCreated' -and [int]$_.httpStatus -eq $Status })
    if ($created.Count -gt 0 -or $failed.Count -ne 1) { return (& $why 'the journal does not record exactly one creation refused and not done') }
    return [pscustomobject]@{ Accepted = $true; Reason = ''; Diagnostic = [string]$match.Groups['d'].Value }
}

function Get-IbrLiveCampaignSentWrite {
    <#
    .SYNOPSIS
        Writes a step really sent, read from its summary (request journal): "METHOD /path".
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([AllowEmptyString()][string]$SummaryFile)
    if (-not $SummaryFile -or -not (Test-Path -LiteralPath $SummaryFile -PathType Leaf)) { return @() }
    $summary = Get-Content -LiteralPath $SummaryFile -Raw | ConvertFrom-Json
    $requests = $summary.PSObject.Properties['requests']
    if ($null -eq $requests -or $null -eq $requests.Value) { return @() }
    # "METHOD path -> outcome (diagnosis)": a write refused by the write policy or throttled (HTTP 429) never reached Intune.
    return @(@($requests.Value.list) | ForEach-Object { [regex]::Match([string]$_, '^(?<m>[A-Z]+) (?<p>[^ ?]+)(\?\S*)? -> (?<o>.*?)( \(.*\))?$') } | Where-Object { $_.Success -and $_.Groups['m'].Value -ne 'GET' -and $_.Groups['o'].Value -notin @('Refused', 'HTTP 429') } | ForEach-Object { '{0} {1}' -f $_.Groups['m'].Value, $_.Groups['p'].Value })
}

#endregion

#region Session

function Test-IbrLiveSessionExpired {
    <#
    .SYNOPSIS
        True when a message says the Graph session is no longer signed in (expired token, refresh
        that needs an interaction, HTTP 401): the campaign stops instead of signing in again.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowEmptyCollection()][AllowNull()][string[]]$Message)
    $text = (@($Message) -join "`n")
    return ($text -match '(?i)HTTP 401|InvalidAuthenticationToken|token is expired|Lifetime validation failed|InteractionRequired|interaction_required|AADSTS70043|AADSTS700082|AADSTS50173|AADSTS50078|Authentication needed|not signed in|No Graph session')
}

function Assert-IbrLiveCampaignSession {
    <#
    .SYNOPSIS
        Before each step: the Graph session is still open and signed in to the confirmed tenant
        and, for a certificate profile, as the application of the profile.
        Throws with Data['IbrSessionExpired'] when the session is gone.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Connection, [Parameter(Mandatory = $true)][string]$ConfirmTenant, [AllowNull()][object]$Context, [AllowNull()][psobject]$TenantProfile = $null)
    if ($null -eq $Context) {
        $exception = [InvalidOperationException]::new('No Graph session (signed out or expired): the campaign stops, nothing more is read or written.')
        $exception.Data['IbrSessionExpired'] = $true
        throw $exception
    }
    $contextTenant = [string]$(if ($Context -is [Collections.IDictionary]) { $Context['TenantId'] } else { $Context.TenantId })
    Assert-IbrLiveConnectedTenant -Connection $Connection -ConfirmTenant $ConfirmTenant -ContextTenantId $contextTenant
    if ($null -ne $TenantProfile -and [string]$TenantProfile.AuthMode -eq 'Certificate') {
        if ([string](Get-IbrLiveCampaignValue -Object $Context -Name 'ClientId') -ne [string]$TenantProfile.ClientId -or [string](Get-IbrLiveCampaignValue -Object $Context -Name 'AuthType') -ne 'AppOnly') { throw ("The Graph session is not the application of tenant profile '{0}': stopped before any request." -f $TenantProfile.Name) }
    }
}

# Name without a hyphen, allowed by the product owner on 2026-12-23 for Autopilot profiles only: Intune refuses
# the IBR-TEST prefix in them. The exact name, and only the collection given here.
$script:IbrLiveExactName = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
$script:IbrLiveExactName['IBRTEST G Autopilot'] = '/beta/deviceManagement/windowsAutopilotDeploymentProfiles'

function Test-IbrLiveCampaignApplicationWrite {
    <#
    .SYNOPSIS
        True when a campaign is bounded enough for writes with a certificate sign-in: an allow list
        and a name prefix that starts with IBR-TEST, or the exact name without a hyphen
        with an allow list limited to its collection. The tenant profile is checked apart.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][psobject]$Campaign)
    $allowed = @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'AllowList' | Where-Object { $null -ne $_ })
    if ($allowed.Count -eq 0) { return $false }
    $prefix = [string](Get-IbrLiveCampaignValue -Object $Campaign -Name 'NamePrefix')
    if (-not $script:IbrLiveExactName.ContainsKey($prefix)) { return $prefix.StartsWith('IBR-TEST', [StringComparison]::Ordinal) }
    $collection = $script:IbrLiveExactName[$prefix]
    return (@($allowed | Where-Object { [string]$_.path -cne $collection -and -not ([string]$_.path).StartsWith("$collection/", [StringComparison]::Ordinal) }).Count -eq 0)
}

#endregion

#region Steps

function Get-IbrLiveCampaignPreparationArgument {
    <#
    .SYNOPSIS
        Arguments of Get-IbrLiveStepPreparation for a campaign step (its tool and its parameters).
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param([Parameter(Mandatory = $true)][psobject]$Step, [Parameter(Mandatory = $true)][Collections.IDictionary]$Parameters, [string]$ConfirmTenant = '')
    $arguments = @{ Tool = $Step.Tool; Execute = [bool]$Parameters['Execute'] }
    foreach ($name in @('BackupPath', 'MappingFile', 'RunFolder', 'PrerequisiteInventory', 'PrerequisiteBaseline')) { if ($Parameters.Contains($name)) { $arguments[$name] = [string]$Parameters[$name] } }
    foreach ($name in @('IncludeType', 'IncludeKey')) { if ($Parameters.Contains($name)) { $arguments[$name] = [string[]]@($Parameters[$name]) } }
    if ($ConfirmTenant) { $arguments['ConfirmTenant'] = $ConfirmTenant }
    # The baseline of a verification may be the summary of an earlier step: it exists only when the step runs.
    if ($arguments.Contains('PrerequisiteBaseline') -and $arguments['PrerequisiteBaseline'] -match '\{\{') { $arguments.Remove('PrerequisiteBaseline') }
    if ($arguments.Contains('MappingFile') -and $arguments['MappingFile'] -match '\{\{') { $arguments.Remove('MappingFile') }
    return $arguments
}

function Get-IbrLiveCampaignStepType {
    <#
    .SYNOPSIS
        Offline: catalog types a step reads and writes, to ask for every scope at the one sign-in.
        A run folder made by an earlier step of the campaign uses the types that step writes.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Step,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][psobject]$Config,
        [Parameter(Mandatory = $true)][string]$RunRoot,
        [Parameter(Mandatory = $true)][Collections.IDictionary]$Known
    )
    $p = $Step.Parameters
    $execute = [bool]$p['Execute']
    $reference = [regex]::Match([string]$p['RunFolder'], '^\{\{runFolder:([A-Za-z0-9-]{1,40})\}\}$')
    if ($Step.Tool -ne 'Restore' -and $reference.Success) {
        # The run folder is made by an earlier step of this campaign: it holds the types that step writes.
        $types = @($Known[$reference.Groups[1].Value].Selected)
        if ($types.Count -eq 0) { throw ('{0}: the journal names no catalog type.' -f $Step.Scenario) }
        return [pscustomobject]@{ Read = $types; Write = @(if ($execute -and $Step.Tool -eq 'Rollback') { $types }); Selected = $types; Names = @() }
    }
    $arguments = Get-IbrLiveCampaignPreparationArgument -Step $Step -Parameters $p
    # The types and scopes do not depend on the mapping file; it is read when the step runs.
    [void]$arguments.Remove('MappingFile')
    # A backup made by an earlier step exists only when that step runs: its types are those of the step.
    if ($Step.Tool -eq 'Restore' -and [string]$p['BackupPath'] -match '^\{\{backupPath:([A-Za-z0-9-]{1,40})\}\}$') {
        $types = @($Known[$Matches[1]].Selected | Where-Object { $_.key -in @(@($p['IncludeKey']) | ForEach-Object { ([string]$_).Split('|')[0] }) })
        return [pscustomobject]@{ Read = $types; Write = @(); Selected = $types; Names = @() }
    }
    try { $prepared = Get-IbrLiveStepPreparation @arguments -Catalog $Catalog -Config $Config -RunRoot $RunRoot }
    catch { throw ('{0}: {1}' -f $Step.Scenario, $_.Exception.Message) }
    $names = @()
    if ($null -ne $prepared.Source) {
        $keys = @($p['IncludeKey'] | Where-Object { $_ }); $typeKeys = @($p['IncludeType'] | Where-Object { $_ })
        $names = @($prepared.Source.Items | Where-Object { ($keys.Count -eq 0 -or $_.Key -in $keys) -and ($typeKeys.Count -eq 0 -or $_.TypeKey -in $typeKeys) } | ForEach-Object { [string]$_.DisplayName })
    }
    return [pscustomobject]@{ Read = @($prepared.Read); Write = @($prepared.Write); Selected = @($prepared.Selected); Names = $names }
}

function Invoke-IbrLiveCampaignStep {
    <#
    .SYNOPSIS
        Runs one step in the signed-in session: its own evidence folder and log, then the scenario
        function of its tool. Returns the scenario result with the evidence folder.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][psobject]$Step,
        [Parameter(Mandatory = $true)][Collections.IDictionary]$Parameters,
        [Parameter(Mandatory = $true)][string]$AppRoot,
        [Parameter(Mandatory = $true)][psobject]$Campaign,
        [Parameter(Mandatory = $true)][string]$TargetTenantId,
        [string]$ConfigPath = '',
        [string]$OutputRoot = '',
        # Registry of the objects this campaign created (created-objects.json): the backup steps check them by id.
        [AllowNull()][psobject]$CampaignRegistry = $null
    )
    if (-not $PSCmdlet.ShouldProcess($Step.Scenario, 'Run the live validation step')) { return $null }
    $tool = Initialize-IbrLiveTool -AppRoot $AppRoot -Tenant $Campaign.Tenant -ConfirmTenant $Campaign.ConfirmTenant -Scenario $Step.Scenario -ConfigPath $ConfigPath -OutputRoot $OutputRoot -ReadOnly:($Step.Tool -in @('Verify', 'Backup')) -ApplicationWrite:(Test-IbrLiveCampaignApplicationWrite -Campaign $Campaign)
    Write-IbrLog ('Campaign {0}, step {1} ({2}): same Graph session, no new sign-in.' -f $Campaign.Name, $Step.Index, $Step.Tool)
    Add-IbrLiveStep -Run $tool.Run -Step 'OfflineChecks' -Status Started
    # Same offline preparation as the three live tools (Get-IbrLiveStepPreparation), on the resolved parameters.
    $preparation = Get-IbrLiveCampaignPreparationArgument -Step $Step -Parameters $Parameters -ConfirmTenant $Campaign.ConfirmTenant
    $prepared = Get-IbrLiveStepPreparation @preparation -Catalog $tool.Catalog -Config $tool.Config -RunRoot $tool.RunRoot
    $arguments = @{ Run = $tool.Run; Catalog = $tool.Catalog; TargetTenantId = $TargetTenantId }
    foreach ($name in @($Parameters.Keys)) { if ($name -notin @('BackupPath', 'MappingFile')) { $arguments[$name] = $Parameters[$name] } }
    if ($Step.Tool -ne 'Restore') { $arguments['RunFolder'] = $prepared.RunFolder }
    switch ($Step.Tool) {
        'Restore' {
            $source = $prepared.Source
            if ($Parameters.Contains('MappingFile')) { $arguments['MappingDocument'] = $prepared.Mapping }
            $arguments['Source'] = $source; $arguments['RunRoot'] = $tool.RunRoot; $arguments['CopySuffix'] = [string]$tool.Config.Restore.CopySuffix
            Add-IbrLiveStep -Run $tool.Run -Step 'OfflineChecks' -Status Succeeded -Data @{ objects = @($source.Items).Count; campaign = $Campaign.Name; scopes = @($prepared.Scopes) }
            $result = @(Invoke-IbrLiveRestoreScenario @arguments -Confirm:$false)[-1]
        }
        'Rollback' {
            Add-IbrLiveStep -Run $tool.Run -Step 'OfflineChecks' -Status Succeeded -Data @{ campaign = $Campaign.Name }
            $result = @(Invoke-IbrLiveRollbackScenario @arguments -Confirm:$false)[-1]
        }
        'Verify' {
            Add-IbrLiveStep -Run $tool.Run -Step 'OfflineChecks' -Status Succeeded -Data @{ campaign = $Campaign.Name }
            $result = @(Invoke-IbrLiveVerifyScenario @arguments -Confirm:$false)[-1]
        }
        'Backup' {
            Add-IbrLiveStep -Run $tool.Run -Step 'OfflineChecks' -Status Succeeded -Data @{ campaign = $Campaign.Name; scopes = @($prepared.Scopes) }
            $backup = @{ Run = $tool.Run; Catalog = $tool.Catalog; TargetTenantId = $TargetTenantId; IncludeType = [string[]]@($Parameters['IncludeType']) }
            foreach ($name in @('ExpectPresent', 'ExpectAbsentPrefix', 'CompareWith', 'PrerequisiteInventory', 'PackageSource', 'ExpectPackage')) { if ($Parameters.Contains($name)) { $backup[$name] = $Parameters[$name] } }
            # Objects created by restores (journals) and by this campaign (state Present): checked by their id if the list lags.
            $registry = Get-IbrRegistryExpectedObject -RunRoot ([string]$tool.RunRoot) -TenantId $TargetTenantId
            $registry.Source = 'Journal, campaign registry'
            if ($null -ne $CampaignRegistry) {
                foreach ($entry in @($CampaignRegistry.Entries | Where-Object { [string]$_['state'] -eq 'Present' -and [string]$_['typeKey'] -and [string]$_['id'] })) {
                    $registry.Objects.Add([pscustomobject][ordered]@{ typeKey = [string]$entry['typeKey']; id = [string]$entry['id']; displayName = [string]$entry['displayName']; origin = 'CampaignRegistry'; reference = [string]$entry['createdBy']; endpoint = ([string]$entry['collection'] -replace '^/(beta|v1\.0)', '') })
                }
            }
            $backup['Registry'] = $registry
            $result = @(Invoke-IbrLiveBackupScenario @backup)[-1]
        }
    }
    return [pscustomobject]@{ Result = $result; Run = $tool.Run }
}

#endregion

#region Campaign

function Get-IbrLiveCampaignValue {
    <#
    .SYNOPSIS
        Value of a property of a scenario result (object or dictionary), or $null.
    #>
    [CmdletBinding()]
    param([AllowNull()][object]$Object, [Parameter(Mandatory = $true)][string]$Name)
    if ($null -eq $Object) { return $null }
    if ($Object -is [Collections.IDictionary]) { if ($Object.Contains($Name)) { return $Object[$Name] }; return $null }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property) { return $null }
    return $property.Value
}

function Get-IbrLiveCampaignNonGetRequest {
    <#
    .SYNOPSIS
        Every request other than GET in the summary of a step, sent or refused ("METHOD path -> outcome").
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([string]$SummaryFile)
    if (-not $SummaryFile -or -not (Test-Path -LiteralPath $SummaryFile -PathType Leaf)) { return @() }
    $requests = (Get-Content -LiteralPath $SummaryFile -Raw | ConvertFrom-Json).PSObject.Properties['requests']
    if ($null -eq $requests -or $null -eq $requests.Value) { return @() }
    return @(@($requests.Value.list) | Where-Object { [string]$_ -notmatch '^GET ' } | ForEach-Object { [string]$_ })
}

function Get-IbrLiveCampaignUncertainWrite {
    <#
    .SYNOPSIS
        Requests other than GET of a step whose result is unknown, read from its summary (request
        journal): no outcome, a transport error, HTTP 408 or 5xx. Graph may have applied them, so
        the object may exist: an isolated campaign never goes on after one (no new creation until
        it is reconciled). A refusal (HTTP 4xx, write policy) or a success is a known result.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([AllowEmptyString()][string]$SummaryFile)
    return @(Get-IbrLiveCampaignNonGetRequest -SummaryFile $SummaryFile | ForEach-Object { [regex]::Match([string]$_, '^(?<m>[A-Z]+) (?<p>[^ ?]+)(\?\S*)?( -> (?<o>.*?)( \(.*\))?)?$') } | Where-Object { $_.Success -and ($_.Groups['o'].Value -in @('', 'Error') -or $_.Groups['o'].Value -match '^HTTP (408|5\d\d)$') } | ForEach-Object { '{0} {1} -> {2}' -f $_.Groups['m'].Value, $_.Groups['p'].Value, $(if ($_.Groups['o'].Value) { $_.Groups['o'].Value } else { 'no result' }) })
}

function Get-IbrLiveCampaignPlanSha256 {
    <#
    .SYNOPSIS
        Fingerprint of a campaign plan: tenant, name prefix, allow list and every step (tool,
        scenario, dry run, parameters in a fixed order). A resume refuses a plan that changed.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$Campaign)
    $steps = foreach ($step in @($Campaign.Steps)) {
        $parameters = [ordered]@{}
        foreach ($name in @($step.Parameters.Keys | Sort-Object)) { $parameters[$name] = $step.Parameters[$name] }
        $entry = [ordered]@{ index = $step.Index; tool = $step.Tool; scenario = $step.Scenario; afterDryRun = $step.AfterDryRun; parameters = $parameters }
        # Probe settings are part of the plan only where they are used: the fingerprints of other campaigns do not change.
        $accept = [int](Get-IbrLiveCampaignValue -Object $step -Name 'AcceptRefusal')
        if ($accept -gt 0) { $entry['acceptRefusal'] = $accept }
        $entry
    }
    $document = [ordered]@{
        name = $Campaign.Name; tenant = $Campaign.Tenant; confirmTenant = $Campaign.ConfirmTenant; namePrefix = [string](Get-IbrLiveCampaignValue -Object $Campaign -Name 'NamePrefix')
        allowList = @(@(Get-IbrLiveCampaignValue -Object $Campaign -Name 'AllowList') | ForEach-Object { '{0} {1}' -f $_.method, $_.path }); steps = @($steps)
    }
    if ([bool](Get-IbrLiveCampaignValue -Object $Campaign -Name 'Probe')) { $document['probe'] = $true }
    if ([bool](Get-IbrLiveCampaignValue -Object $Campaign -Name 'IsolateTypeFailures')) { $document['isolateTypeFailures'] = $true; $document['sharedTypes'] = @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'SharedTypes') }
    $reads = @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'DiagnosticRead' | Where-Object { $_ })
    if ($reads.Count -gt 0) { $document['diagnosticRead'] = $reads }
    $bytes = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json $document -Depth 12 -Compress))
    return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
}

function New-IbrLiveCampaignRegistry {
    <#
    .SYNOPSIS
        Registry of the objects a campaign created (persisted in created-objects.json after each
        change): id, type, collection, name, scenario, state Present or Deleted. Optionally loaded
        from the registry of an interrupted campaign.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$File, [AllowEmptyCollection()][object[]]$Entries = @())
    $registry = [pscustomobject]@{
        File = $File; Ids = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase); Entries = [Collections.Generic.List[object]]::new()
        Step = $null; Refused = [Collections.Generic.List[string]]::new(); Errors = [Collections.Generic.List[string]]::new()
    }
    foreach ($entry in @($Entries | Where-Object { $null -ne $_ })) {
        $copy = [ordered]@{}
        foreach ($property in $entry.PSObject.Properties) { $copy[$property.Name] = $property.Value }
        if ($entry -is [Collections.IDictionary]) { foreach ($key in $entry.Keys) { $copy[$key] = $entry[$key] } }
        $registry.Entries.Add($copy)
        [void]$registry.Ids.Add([string]$copy.id)
    }
    return $registry
}

function Save-IbrLiveCampaignRegistry {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Registry)
    Save-IbrJsonFile -Path $Registry.File -InputObject ([pscustomobject]@{ objects = @($Registry.Entries) }) -Confirm:$false -WhatIf:$false
}

function New-IbrLiveCampaignWriteFilter {
    <#
    .SYNOPSIS
        Write filter of a campaign, applied by the guard of every step before each write:
        method and path in the allow list, ids only of objects this campaign created, a name that
        starts with the campaign prefix in every body that names an object, an @odata.id that
        points to an object of the campaign. Each accepted creation and deletion updates the
        registry.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$AllowList,
        [Parameter(Mandatory = $true)][psobject]$Registry,
        [AllowEmptyString()][string]$NamePrefix = ''
    )
    $allow = @($AllowList)
    $exactName = $script:IbrLiveExactName.ContainsKey($NamePrefix)
    $creates = @($allow | Where-Object { $_.method -eq 'POST' -and ([string]$_.path) -notmatch '\{id\}|<new id>|<child id>' } | ForEach-Object { [string]$_.path })
    # The closures below run in their own scope (GetNewClosure): the functions they call are captured here.
    $testAllowed = (Get-Command -Name Test-IbrLiveCampaignWriteAllowed -CommandType Function).ScriptBlock
    $saveRegistry = (Get-Command -Name Save-IbrLiveCampaignRegistry -CommandType Function).ScriptBlock
    $readBody = { param($Body) if ([string]::IsNullOrEmpty([string]$Body)) { return $null }; try { return ([string]$Body | ConvertFrom-Json -AsHashtable -Depth 64) } catch { return $null } }
    $check = {
        param($Method, $Path, $Body)
        if (-not (& $testAllowed -Write ('{0} {1}' -f $Method, $Path) -AllowList $allow -CreatedId $Registry.Ids)) {
            $Registry.Refused.Add(('{0} {1}' -f $Method, $Path))
            return 'it is not in the allow list of the campaign or it names an object this campaign did not create'
        }
        $data = & $readBody $Body
        if ($data -is [Collections.IDictionary]) {
            $last = ([string]$Path).TrimEnd('/').Split('/')[-1]
            $objectWrite = ($Method -eq 'POST' -and $Path -in $creates) -or ($Method -in @('PATCH', 'PUT') -and $Registry.Ids.Contains($last))
            if ($NamePrefix -and $objectWrite) {
                foreach ($name in @('displayName', 'name', 'profileName')) {
                    if ($data.Contains($name) -and $data[$name] -is [string] -and (-not ([string]$data[$name]).StartsWith($NamePrefix, [StringComparison]::Ordinal) -or ($exactName -and [string]$data[$name] -cne $NamePrefix))) {
                        $Registry.Refused.Add(('{0} {1}' -f $Method, $Path))
                        return ('its body names "{0}", not an object of the campaign ({1}...)' -f $data[$name], $NamePrefix)
                    }
                }
            }
            if ($data.Contains('@odata.id')) {
                $target = ([string]$data['@odata.id']).TrimEnd('/').Split('/')[-1]
                if (-not $Registry.Ids.Contains($target)) { $Registry.Refused.Add(('{0} {1}' -f $Method, $Path)); return 'its @odata.id points to an object this campaign did not create' }
            }
        }
        return ''
    }.GetNewClosure()
    # The closures run in their own scope (GetNewClosure): only exported functions and captured
    # variables are used. A failure here never hides a write: it is recorded and stops the step.
    $done = {
        param($Method, $Path, $Response)
        try {
        $step = $Registry.Step
        if ($Method -eq 'POST' -and $Path -in $creates) {
            $data = if ($Response -is [string]) { & $readBody $Response } else { $Response }
            $value = { param($Name) if ($data -is [Collections.IDictionary]) { if ($data.Contains($Name)) { return [string]$data[$Name] }; return '' }; if ($null -ne $data -and $data.PSObject.Properties[$Name]) { return [string]$data.$Name }; return '' }
            $id = & $value 'id'
            if (-not $id) { $Registry.Errors.Add(('{0} {1}: the creation returned no id; the object may exist without being registered' -f $Method, $Path)) }
            if ($id) {
                $name = & $value 'profileName'; if (-not $name) { $name = & $value 'displayName' }; if (-not $name) { $name = & $value 'name' }
                $Registry.Entries.Add([ordered]@{ id = $id; typeKey = $(if ($step) { [string]$step.TypeKey } else { '' }); collection = ($Path -replace '/templates/[^/]+/createInstance$', '/intents'); displayName = $name; createdBy = $(if ($step) { [string]$step.Scenario } else { '' }); createdAt = [datetime]::UtcNow.ToString('o'); state = 'Present'; deletedBy = '' })
                [void]$Registry.Ids.Add($id)
                & $saveRegistry -Registry $Registry
            }
        }
        elseif ($Method -eq 'DELETE') {
            $last = ([string]$Path).TrimEnd('/').Split('/')[-1]
            foreach ($entry in @($Registry.Entries | Where-Object { [string]$_.id -eq $last -and ('{0}/{1}' -f $_.collection, $_.id) -eq ([string]$Path).TrimEnd('/') })) { $entry.state = 'Deleted'; $entry.deletedBy = $(if ($step) { [string]$step.Scenario } else { '' }) }
            & $saveRegistry -Registry $Registry
        }
        }
        catch { $Registry.Errors.Add(('{0} {1}: the registry of the created objects could not be updated: {2}' -f $Method, $Path, $_.Exception.Message)) }
    }.GetNewClosure()
    return [pscustomobject]@{ Check = $check; Done = $done }
}

function Test-IbrLiveCampaignRegistryState {
    <#
    .SYNOPSIS
        Read-only check of the real state of the registered objects before a resume: an object
        Present must exist, an object Deleted must be absent (HTTP 404, or HTTP 400 ResourceNotFound on
        the GET of its id, as Intune answers for a deleted configuration policy). Returns the problems.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Registry)
    $problems = [Collections.Generic.List[string]]::new()
    foreach ($entry in @($Registry.Entries)) {
        $uri = ('{0}/{1}' -f ([string]$entry.collection -replace '^/beta', ''), $entry.id)
        $exists = $true
        $current = $null
        try { $current = Invoke-IbrGraphRequest -Method GET -Uri $uri -Api beta }
        catch {
            if (Test-IbrGraphObjectNotFound -ErrorRecord $_ -Id ([string]$entry.id)) { $exists = $false } else { $problems.Add(('{0} {1}: state could not be read ({2})' -f $entry.typeKey, $entry.id, $_.Exception.Message)); continue }
        }
        if ($entry.state -eq 'Present' -and -not $exists) { $problems.Add(('{0} "{1}" ({2}) was created by the campaign but is no longer in the tenant' -f $entry.typeKey, $entry.displayName, $entry.id)) }
        if ($entry.state -eq 'Present' -and $exists -and $null -ne $current -and $entry.displayName) {
            $nameProperty = $current.PSObject.Properties[$(if ($current.PSObject.Properties['profileName']) { 'profileName' } else { 'displayName' })]
            if ($null -ne $nameProperty -and [string]$nameProperty.Value -cne [string]$entry.displayName) { $problems.Add(('{0} {1} is now named "{2}", the campaign created "{3}"' -f $entry.typeKey, $entry.id, $nameProperty.Value, $entry.displayName)) }
        }
        if ($entry.state -eq 'Deleted' -and $exists) { $problems.Add(('{0} "{1}" ({2}) was deleted by the campaign but is in the tenant again' -f $entry.typeKey, $entry.displayName, $entry.id)) }
    }
    return @($problems)
}

function ConvertTo-IbrLiveCampaignComparable {
    # Compact JSON of a value; an array of scalars is sorted, so the order Graph returns does not matter.
    param($Value)
    if ($null -eq $Value) { return 'null' }
    $items = @($Value)
    if ($Value -is [Array] -or $Value -is [Collections.IList]) {
        if (@($items | Where-Object { $_ -is [string] -or $_ -is [ValueType] }).Count -eq $items.Count) { return (ConvertTo-Json -InputObject @($items | ForEach-Object { [string]$_ } | Sort-Object) -Compress) }
    }
    return (ConvertTo-Json -InputObject $Value -Compress -Depth 10)
}

function Test-IbrLiveCampaignRegistryExpectation {
    <#
    .SYNOPSIS
        Read-only check, before a cleanup writes, that each listed object of the registry has the
        expected property values and, when given, the expected assignment groups (GET of the object
        and of its assignments). The observed state is saved as evidence. Returns the problems.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter(Mandatory = $true)][psobject]$Registry,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Expect,
        [Parameter(Mandatory = $true)][string]$EvidenceFile
    )
    $problems = [Collections.Generic.List[string]]::new()
    $observed = [Collections.Generic.List[object]]::new()
    foreach ($expectItem in @($Expect)) {
        $id = [string](Get-IbrLiveCampaignValue -Object $expectItem -Name 'id')
        $entry = @($Registry.Entries | Where-Object { [string]$_.id -eq $id -and $_.state -eq 'Present' }) | Select-Object -First 1
        if ($null -eq $entry) { $problems.Add(('{0}: not an object Present in the registry' -f $id)); continue }
        $uri = ('{0}/{1}' -f ([string]$entry.collection -replace '^/beta', ''), $id)
        $label = '{0} "{1}" ({2})' -f $entry.typeKey, $entry.displayName, $id
        try { $current = Invoke-IbrGraphRequest -Method GET -Uri $uri -Api beta }
        catch { $problems.Add(('{0}: could not be read ({1})' -f $label, $_.Exception.Message)); continue }
        $properties = Get-IbrLiveCampaignValue -Object $expectItem -Name 'properties'
        $names = if ($properties -is [Collections.IDictionary]) { @($properties.Keys) } elseif ($null -ne $properties) { @($properties.PSObject.Properties.Name) } else { @() }
        foreach ($name in $names) {
            $expected = if ($properties -is [Collections.IDictionary]) { $properties[$name] } else { $properties.$name }
            $actualProperty = $current.PSObject.Properties[$name]
            $actual = if ($null -ne $actualProperty) { $actualProperty.Value } else { $null }
            $expectedText = ConvertTo-IbrLiveCampaignComparable -Value $expected
            $actualText = ConvertTo-IbrLiveCampaignComparable -Value $actual
            if ($expectedText -cne $actualText) { $problems.Add(('{0}: {1} is {2}, expected {3}' -f $label, $name, $actualText, $expectedText)) }
        }
        $assignmentGroups = $null
        $expectedGroups = Get-IbrLiveCampaignValue -Object $expectItem -Name 'assignmentGroupIds'
        $checkAssignments = $null -ne $expectItem.PSObject.Properties['assignmentGroupIds'] -or ($expectItem -is [Collections.IDictionary] -and $expectItem.Contains('assignmentGroupIds'))
        if ($checkAssignments) {
            try {
                $page = Invoke-IbrGraphRequest -Method GET -Uri ($uri + '/assignments') -Api beta
                $assignmentGroups = @(@($page.value) | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_.target.groupId })
                $expectedText = ConvertTo-IbrLiveCampaignComparable -Value @(@($expectedGroups) | Where-Object { $_ })
                $actualText = ConvertTo-IbrLiveCampaignComparable -Value @($assignmentGroups)
                if ($expectedText -cne $actualText) { $problems.Add(('{0}: assignment groups are {1}, expected {2}' -f $label, $actualText, $expectedText)) }
            }
            catch { $problems.Add(('{0}: assignments could not be read ({1})' -f $label, $_.Exception.Message)) }
        }
        $observed.Add([ordered]@{ id = $id; typeKey = [string]$entry.typeKey; displayName = [string]$entry.displayName; object = $current; assignmentGroupIds = $assignmentGroups })
    }
    $json = ConvertTo-Json -InputObject ([ordered]@{ checkedAtUtc = (Get-Date).ToUniversalTime().ToString('o'); problems = @($problems); objects = @($observed) }) -Depth 12
    [IO.File]::WriteAllText($EvidenceFile, ($json -replace "(?<!`r)`n", "`r`n"), [Text.UTF8Encoding]::new($false))
    return @($problems)
}

function Invoke-IbrLiveCampaignProbe {
    <#
    .SYNOPSIS
        Diagnostic reads (GET only) saved as they are: each page of each URI with its item count,
        @odata.count and @odata.nextLink. A read that fails is recorded, never retried here.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string[]]$Uri, [Parameter(Mandatory = $true)][string]$EvidenceFile)
    $results = [Collections.Generic.List[object]]::new()
    foreach ($probe in $Uri) {
        $api = if ($probe -match '^/v1\.0/') { 'v1.0' } else { 'beta' }
        $relative = $probe -replace '^/(beta|v1\.0)', ''
        $pages = [Collections.Generic.List[object]]::new()
        $errorText = ''
        $next = $relative
        try {
            for ($page = 1; $next -and $page -le 20; $page++) {
                $response = Invoke-IbrGraphRequest -Method GET -Uri $next -Api $api -Step 'Diagnostic read'
                $values = $response.PSObject.Properties['value']
                $pages.Add([ordered]@{
                        page = $page; uri = $next
                        items = $(if ($null -ne $values) { @($values.Value).Count } else { $null })
                        odataCount = $(if ($response.PSObject.Properties['@odata.count']) { $response.'@odata.count' } else { $null })
                        nextLink = $(if ($response.PSObject.Properties['@odata.nextLink']) { [string]$response.'@odata.nextLink' } else { '' })
                        response = $response
                    })
                $next = if ($response.PSObject.Properties['@odata.nextLink']) { [string]$response.'@odata.nextLink' } else { '' }
            }
        }
        catch { $errorText = $_.Exception.Message }
        $results.Add([ordered]@{ uri = $probe; pages = @($pages); error = $errorText })
    }
    $json = ConvertTo-Json -InputObject ([ordered]@{ readAtUtc = (Get-Date).ToUniversalTime().ToString('o'); reads = @($results) }) -Depth 20
    [IO.File]::WriteAllText($EvidenceFile, ($json -replace "(?<!`r)`n", "`r`n"), [Text.UTF8Encoding]::new($false))
}

function Get-IbrLiveCampaignIsolation {
    <#
    .SYNOPSIS
        Isolation plan after a step of a type failed in a campaign with isolateTypeFailures: the
        later steps of Blocked types are not run (the failed type and, transitively, every type
        whose types[].dependsOn names a blocked type; every type when a shared type failed), and
        when objects of a blocked type may be left in the tenant the Rollback and Verify steps of
        Held types are not run either (the types the blocked types depend on, transitively, and
        the shared types such as scope tags and filters, which the left objects may still
        reference). Offline: reads the campaign document only.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Campaign,
        [Parameter(Mandatory = $true)][string]$TypeKey,
        [switch]$ObjectsLeft
    )
    $dependsOn = @{}
    $all = [Collections.Generic.List[string]]::new()
    foreach ($type in @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'Types' | Where-Object { $null -ne $_ })) {
        $key = [string](Get-IbrLiveCampaignValue -Object $type -Name 'typeKey')
        if (-not $key) { continue }
        $all.Add($key)
        $dependsOn[$key] = @(@(Get-IbrLiveCampaignValue -Object $type -Name 'dependsOn') | Where-Object { $_ } | ForEach-Object { [string]$_ })
    }
    foreach ($step in @($Campaign.Steps)) { if ($step.TypeKey -and -not $all.Contains([string]$step.TypeKey)) { $all.Add([string]$step.TypeKey) } }
    $shared = @(@(Get-IbrLiveCampaignValue -Object $Campaign -Name 'SharedTypes') | Where-Object { $_ } | ForEach-Object { [string]$_ })
    $blocked = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if ($TypeKey -in $shared) { foreach ($key in $all) { [void]$blocked.Add($key) } }
    else {
        [void]$blocked.Add($TypeKey)
        do {
            $added = $false
            foreach ($key in $all) { if (-not $blocked.Contains($key) -and $dependsOn.ContainsKey($key) -and @($dependsOn[$key] | Where-Object { $blocked.Contains($_) }).Count -gt 0) { [void]$blocked.Add($key); $added = $true } }
        } while ($added)
    }
    $held = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if ($ObjectsLeft) {
        $todo = [Collections.Generic.Queue[string]]::new()
        foreach ($key in $blocked) { if ($dependsOn.ContainsKey($key)) { foreach ($dependency in $dependsOn[$key]) { $todo.Enqueue($dependency) } } }
        foreach ($key in $shared) { $todo.Enqueue($key) }
        while ($todo.Count -gt 0) {
            $key = $todo.Dequeue()
            if ($blocked.Contains($key) -or -not $held.Add($key)) { continue }
            if ($dependsOn.ContainsKey($key)) { foreach ($dependency in $dependsOn[$key]) { $todo.Enqueue($dependency) } }
        }
    }
    return [pscustomobject]@{ Blocked = [string[]]@($blocked | Sort-Object); Held = [string[]]@($held | Sort-Object) }
}

function Test-IbrLiveCampaignIsolable {
    <#
    .SYNOPSIS
        Whether a step that did not pass may be isolated to its type (the campaign goes on with
        the other types) instead of stopping the campaign: only a Restore or Rollback step of a
        type that ended Failed or Stopped on its own result. Never when the session expired, the
        step raised before running, writes outside the allow list were sent, the campaign filter
        refused a write or the registry recorded an error, more writes than allowed were sent, the
        write policy or the guard refused, a step without writes sent writes, or the prerequisites
        changed: those stop the whole campaign.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory = $true)][psobject]$Step,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Status,
        [AllowEmptyCollection()][string[]]$Problem = @(),
        [switch]$HasOutcome,
        [switch]$SafetyProblem
    )
    if (-not $Step.TypeKey -or $Step.Tool -notin @('Restore', 'Rollback') -or $Status -notin @('Failed', 'Stopped')) { return $false }
    if (-not $HasOutcome -or $SafetyProblem) { return $false }
    if (Test-IbrLiveSessionExpired -Message $Problem) { return $false }
    if (@($Problem | Where-Object { $_ -match 'outside the allow list|the campaign filter refused|a step without writes sent writes|prerequisite|request other than GET|write policy refused|guard refused|write\(s\) sent, the scenario allows|write was attempted during the dry run' }).Count -gt 0) { return $false }
    return $true
}
function Get-IbrLiveCampaignResumePoint {
    <#
    .SYNOPSIS
        Offline analysis of an interrupted campaign: same campaign, tenant and plan, journals of the
        passed steps unchanged, and the step to start again from: the first step that did not pass,
        or the dry run of that step when it writes. Refuses when that step may have sent writes
        (its outcome is uncertain: no write is ever repeated).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Campaign, [Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][string]$PlanSha256)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Campaign summary to resume not found: $Path" }
    $previous = Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json
    if ([string]$previous.campaign -ne $Campaign.Name) { throw ('The summary is of campaign {0}, not {1}.' -f $previous.campaign, $Campaign.Name) }
    if ([string]$previous.targetTenantId -ne $Campaign.ConfirmTenant) { throw 'The interrupted campaign ran against another tenant: no resume.' }
    if ([string]$previous.planSha256 -ne $PlanSha256) { throw 'The campaign plan changed since the interrupted run: no resume (start a new campaign).' }
    if ([string]$previous.status -eq 'Passed') { throw 'The campaign passed: nothing to resume.' }
    $rows = @($previous.steps)
    $open = @($rows | Where-Object { [string]$_.status -in @('AssignmentsPending', 'Deferred', 'Isolated') })
    if ($open.Count -gt 0) { throw ('The interrupted campaign has isolated, pending or deferred steps ({0}): no resume. Clean up its objects with a cleanup campaign (registryFrom, registryExpect), then start a new campaign.' -f (@($open | ForEach-Object { $_.scenario }) -join ', ')) }
    if ($rows.Count -ne @($Campaign.Steps).Count) { throw 'The summary does not have the steps of the campaign.' }
    $first = $null
    foreach ($row in $rows) { if ([string]$row.status -notin @('Passed', 'DryRunPassed')) { $first = $row; break } }
    if ($null -eq $first) { throw 'Every step passed: nothing to resume.' }
    foreach ($row in @($rows | Where-Object { [int]$_.index -lt [int]$first.index -and $_.runFolder })) {
        $journal = Join-Path ([string]$row.runFolder) 'journal.jsonl'
        $sha = if (Test-Path -LiteralPath $journal -PathType Leaf) { (Get-FileHash -LiteralPath $journal -Algorithm SHA256).Hash } else { '' }
        if ($sha -ne [string]$row.journalSha256) { throw ('The journal of step {0} ({1}) changed or is missing: no resume.' -f $row.index, $row.scenario) }
    }
    if ([bool]$first.execute) {
        $sent = @($first.sentWrites)
        if ($sent.Count -gt 0) { throw ('Step {0} ({1}) sent {2} write(s) before it stopped: its outcome is uncertain and no write is repeated. Check the evidence and the manual rollback plan; no resume.' -f $first.index, $first.scenario, $sent.Count) }
        if ([string]$first.status -eq 'Started' -and -not $first.summaryFile) { throw ('Step {0} ({1}) was interrupted while it could write and left no summary: no resume.' -f $first.index, $first.scenario) }
    }
    $step = @($Campaign.Steps)[[int]$first.index - 1]
    $restart = if ($step.AfterDryRun) { @($Campaign.Steps | Where-Object { $_.Scenario -eq $step.AfterDryRun })[0] } else { $step }
    return [pscustomobject]@{ Previous = $previous; Rows = $rows; RestartIndex = [int]$restart.Index; RestartScenario = [string]$restart.Scenario; StoppedAt = [string]$first.scenario; RegistryFile = [string](Get-IbrLiveCampaignValue -Object $previous -Name 'registryFile') }
}

function Write-IbrLiveCampaignManualRollback {
    <#
    .SYNOPSIS
        Manual rollback plan of the objects the campaign created and did not delete (most recent
        first): never executed by the tool. Writes manual-rollback.md and returns the objects.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Registry, [Parameter(Mandatory = $true)][string]$Folder, [string]$Campaign = '')
    $left = @($Registry.Entries | Where-Object { $_.state -ne 'Deleted' })
    [array]::Reverse($left)
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add("# Manual rollback plan: campaign $Campaign")
    $lines.Add('')
    $lines.Add('Never executed by the tool. Objects created by the campaign and still present when it ended, most recent first. Check each object in the Intune admin center first (name, assignments), remove its assignments, then delete it, or run the rollback dry run of its restore run folder.')
    $lines.Add('')
    if ($left.Count -eq 0) { $lines.Add('No object left: nothing to do.') }
    else {
        $lines.Add('| # | Type | Name | Created by | Delete request |')
        $lines.Add('| --- | --- | --- | --- | --- |')
        $n = 0
        foreach ($entry in $left) { $n++; $lines.Add(('| {0} | {1} | {2} | {3} | `DELETE {4}/{5}` |' -f $n, $entry.typeKey, $entry.displayName, $entry.createdBy, $entry.collection, $entry.id)) }
    }
    Set-Content -LiteralPath (Join-Path $Folder 'manual-rollback.md') -Value (($lines -join "`r`n") + "`r`n") -Encoding utf8NoBOM -NoNewline
    return $left
}

function Invoke-IbrLiveCampaign {
    <#
    .SYNOPSIS
        Runs a campaign: offline checks of every step, one sign-in with the scopes of all steps,
        then the steps in order in the same session (tenant checked before each), stop at the first
        step that does not pass, no automatic rollback, disconnect at the end. Returns the campaign
        summary.
    .DESCRIPTION
        With an allow list in the campaign, every write of every step goes through the campaign
        write filter (method and path allowed, ids of objects created by this campaign only, names
        with the campaign prefix), the resolved writes of a step are checked before it runs and its
        sent writes after. The created objects are kept in created-objects.json; the objects left
        when the campaign ends are in manual-rollback.md (never executed).
    .PARAMETER Resume
        campaign.json of an interrupted run of the same campaign: same tenant and plan, journals
        unchanged, real state of the created objects checked after the sign-in. The passed steps
        are not run again; the campaign starts again from ResumeFrom.
    .PARAMETER ResumeFrom
        Explicit confirmation: the scenario the resume starts from, as the analysis of the
        interrupted run gives it (a different value is refused).
    .PARAMETER Connect
        Test seam: scriptblock (Config, TenantProfile, ConfirmTenant, Scopes) that signs in once and
        returns the connection. Default: Connect-IbrLiveTenant (no retry of a failed sign-in).
    .PARAMETER Disconnect
        Test seam: scriptblock that ends the session. Default: Disconnect-IbrGraph.
    .PARAMETER Context
        Test seam: scriptblock that returns the current Graph context. Default: Get-IbrGraphContext.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][psobject]$Campaign,
        [Parameter(Mandatory = $true)][string]$AppRoot,
        [string]$ConfigPath = '',
        [string]$OutputRoot = '',
        [switch]$AllowWrite,
        [switch]$UseDeviceCode,
        [string]$Resume = '',
        [string]$ResumeFrom = '',
        [scriptblock]$Connect,
        [scriptblock]$Disconnect,
        [scriptblock]$Context
    )
    $applicationWrite = Test-IbrLiveCampaignApplicationWrite -Campaign $Campaign
    if (-not $Connect) { $Connect = { param($Config, $TenantProfile, $ConfirmTenant, $Scopes) Connect-IbrLiveTenant -Config $Config -TenantProfile $TenantProfile -ConfirmTenant $ConfirmTenant -Scopes $Scopes -UseDeviceCode:$UseDeviceCode -ApplicationWrite:$applicationWrite } }
    if (-not $Disconnect) { $Disconnect = { Disconnect-IbrGraph } }
    if (-not $Context) { $Context = { Get-IbrGraphContext } }

    $problems = @(Test-IbrLiveCampaign -Campaign $Campaign -AllowWrite:$AllowWrite)
    if ($problems.Count -gt 0) { throw ('The campaign is refused before any sign-in: ' + ($problems -join ' ')) }
    $planSha = Get-IbrLiveCampaignPlanSha256 -Campaign $Campaign
    $resumePoint = $null
    if ($Resume) {
        $resumePoint = Get-IbrLiveCampaignResumePoint -Campaign $Campaign -Path $Resume -PlanSha256 $planSha
        if ($ResumeFrom -cne $resumePoint.RestartScenario) { throw ('The resume starts from step {0} ({1}); confirm it with -ResumeFrom {1}. Nothing was run.' -f $resumePoint.RestartIndex, $resumePoint.RestartScenario) }
    }
    elseif ($ResumeFrom) { throw '-ResumeFrom needs -Resume.' }
    if (-not $PSCmdlet.ShouldProcess($Campaign.Name, $(if ($resumePoint) { 'Resume the live validation campaign' } else { 'Run the live validation campaign' }))) { return $null }

    $allowList = @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'AllowList')
    $namePrefix = [string](Get-IbrLiveCampaignValue -Object $Campaign -Name 'NamePrefix')
    # Read-only diagnosis (no write step, checked offline): a restore dry run that does not match its
    # expectations is recorded and the next steps still run. Any request other than GET, an expired
    # session, another tenant or a failed backup stops the campaign as usual.
    $continueDryRun = [bool](Get-IbrLiveCampaignValue -Object $Campaign -Name 'ContinueAfterDryRunProblem') -and @($Campaign.Steps | Where-Object { [bool]$_.Parameters['Execute'] }).Count -eq 0
    $startIndex = if ($resumePoint) { $resumePoint.RestartIndex } else { 1 }
    $writes = @($Campaign.Steps | Where-Object { [bool]$_.Parameters['Execute'] -and $_.Index -ge $startIndex })
    $init = Initialize-IbrLiveTool -AppRoot $AppRoot -Tenant $Campaign.Tenant -ConfirmTenant $Campaign.ConfirmTenant -Scenario ('campaign-' + $Campaign.Name) -ConfigPath $ConfigPath -OutputRoot $OutputRoot -ReadOnly:($writes.Count -eq 0) -ApplicationWrite:$applicationWrite
    $campaignLog = $init.LogPath
    $summaryFile = Join-Path $init.Run.Folder 'campaign.json'
    $previousEntries = @()
    $registryFrom = [string](Get-IbrLiveCampaignValue -Object $Campaign -Name 'RegistryFrom')
    if ($resumePoint -and $registryFrom) { throw 'registryFrom and -Resume cannot be combined.' }
    if ($resumePoint -and [bool](Get-IbrLiveCampaignValue -Object $Campaign -Name 'Probe')) { throw 'A probe campaign is never resumed: start it again after checking its evidence.' }
    if ($resumePoint -and $resumePoint.RegistryFile) {
        if (-not (Test-Path -LiteralPath $resumePoint.RegistryFile -PathType Leaf)) { throw 'The registry of the created objects of the interrupted run is missing: no resume.' }
        $previousEntries = @((Get-Content -LiteralPath $resumePoint.RegistryFile -Raw | ConvertFrom-Json).objects)
    }
    elseif ($registryFrom) {
        # Cleanup of the objects an earlier campaign left: only the objects of its registry may be written.
        $previousEntries = @((Get-Content -LiteralPath $registryFrom -Raw | ConvertFrom-Json).objects)
    }
    $registry = New-IbrLiveCampaignRegistry -File (Join-Path $init.Run.Folder 'created-objects.json') -Entries $previousEntries
    Save-IbrLiveCampaignRegistry -Registry $registry
    $summary = [ordered]@{
        tool = 'LiveCampaign'; campaign = $Campaign.Name; targetTenantId = $Campaign.ConfirmTenant; allowWrite = [bool]$AllowWrite; folder = $init.Run.Folder
        planSha256 = $planSha; namePrefix = $namePrefix; allowList = @($allowList | ForEach-Object { '{0} {1}' -f $_.method, $_.path }); registryFile = $registry.File; registryFrom = $registryFrom
        resume = $(if ($resumePoint) { [ordered]@{ from = $Resume; stoppedAt = $resumePoint.StoppedAt; restartScenario = $resumePoint.RestartScenario; objectsChecked = 0 } } else { $null })
        # Evidence of an application sign-in is kept apart from the functional validations (no level depends on it).
        tenantProfile = [string]$init.TenantProfile.Name; authMode = [string]$init.TenantProfile.AuthMode; authType = ''
        status = 'Started'; signIns = 0; scopes = @(); steps = [Collections.Generic.List[object]]::new(); problems = [Collections.Generic.List[string]]::new(); disconnected = $false
        createdObjects = @(); objectsLeft = @(); probe = $null
        isolateTypeFailures = [bool](Get-IbrLiveCampaignValue -Object $Campaign -Name 'IsolateTypeFailures'); isolatedTypes = [Collections.Generic.List[object]]::new()
    }
    $save = { $summary.createdObjects = @($registry.Entries); Save-IbrJsonFile -Path $summaryFile -InputObject ([pscustomobject]$summary) -Confirm:$false -WhatIf:$false }
    $results = [ordered]@{}
    foreach ($step in @($Campaign.Steps)) {
        $row = [ordered]@{ index = $step.Index; tool = $step.Tool; scenario = $step.Scenario; typeKey = $step.TypeKey; phase = $step.Phase; execute = [bool]$step.Parameters['Execute']; status = 'NotRun'; folder = ''; summaryFile = ''; runFolder = ''; journalSha256 = ''; backupPath = ''; targets = @(); sentWrites = @(); problems = @(); resumed = $false }
        if ($resumePoint -and $step.Index -lt $startIndex) {
            $old = $resumePoint.Rows[$step.Index - 1]
            foreach ($name in @('status', 'folder', 'summaryFile', 'runFolder', 'journalSha256', 'backupPath', 'targets', 'sentWrites')) { $value = Get-IbrLiveCampaignValue -Object $old -Name $name; if ($null -ne $value) { $row[$name] = $value } }
            $row.resumed = $true
            $results[$step.Scenario] = [pscustomobject]@{ Status = [string]$row.status; SummaryFile = [string]$row.summaryFile; RunFolder = [string]$row.runFolder; JournalSha256 = [string]$row.journalSha256; BackupPath = [string]$row.backupPath; Targets = @($row.targets | ForEach-Object { [pscustomobject]@{ typeKey = [string]$_.typeKey; targetId = [string]$_.targetId } }) }
        }
        $summary.steps.Add($row)
    }

    $connection = $null
    try {
        # Offline: every step is prepared and every scope is known before the one sign-in.
        $known = [ordered]@{}
        $readTypes = [Collections.Generic.List[object]]::new(); $writeTypes = [Collections.Generic.List[object]]::new()
        $prerequisites = $false
        foreach ($step in @($Campaign.Steps)) {
            if (-not $step.Parameters.Contains('PrerequisiteInventory') -and $Campaign.PrerequisiteInventory) { $step.Parameters['PrerequisiteInventory'] = $Campaign.PrerequisiteInventory }
            if ($step.Parameters.Contains('PrerequisiteInventory') -and $step.Parameters['PrerequisiteInventory']) {
                if (-not (Test-Path -LiteralPath ([string]$step.Parameters['PrerequisiteInventory']) -PathType Leaf)) { throw ('{0}: prerequisites inventory not found: {1}' -f $step.Scenario, $step.Parameters['PrerequisiteInventory']) }
                $prerequisites = $true
            }
            $types = Get-IbrLiveCampaignStepType -Step $step -Catalog $init.Catalog -Config $init.Config -RunRoot $init.RunRoot -Known $known
            $known[$step.Scenario] = $types
            if ($namePrefix) {
                $foreign = @(@($types.Names) | Where-Object { -not ([string]$_).StartsWith($namePrefix, [StringComparison]::Ordinal) })
                if ($foreign.Count -gt 0) { throw ('{0}: the step selects objects outside the campaign prefix "{1}": {2}' -f $step.Scenario, $namePrefix, ($foreign -join ', ')) }
            }
            if ($step.Index -lt $startIndex) { continue }
            foreach ($type in @($types.Read)) { $readTypes.Add($type) }
            foreach ($type in @($types.Write)) { $writeTypes.Add($type) }
        }
        $scopes = @(Get-IbrLiveScope -ReadType @($readTypes) -WriteType @($writeTypes) -Prerequisites:$prerequisites)
        $summary.scopes = $scopes
        Write-IbrLog ('Campaign {0}: {1} step(s), {2} with writes{3}; one sign-in for the scopes {4}.' -f $Campaign.Name, @($Campaign.Steps).Count, $writes.Count, $(if ($resumePoint) { ', resumed from ' + $resumePoint.RestartScenario } else { '' }), ($scopes -join ', '))
        & $save

        $summary.signIns = 1
        $connection = & $Connect $init.Config $init.TenantProfile $Campaign.ConfirmTenant $scopes
        if ($null -eq $connection) { throw 'The sign-in returned no connection.' }
        $summary.authType = [string](Get-IbrLiveCampaignValue -Object $connection -Name 'AuthType')
        $missing = @($scopes | Where-Object { $_ -notin @($connection.Scopes) })
        if ($missing.Count -gt 0) { throw ('The sign-in did not grant {0}: stopped before any request.' -f ($missing -join ', ')) }
        if ($allowList.Count -gt 0) { Set-IbrLiveCampaignWriteFilter -Filter (New-IbrLiveCampaignWriteFilter -AllowList $allowList -Registry $registry -NamePrefix $namePrefix) -Confirm:$false }

        $diagnosticRead = @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'DiagnosticRead' | Where-Object { $_ })
        if ($diagnosticRead.Count -gt 0) {
            Assert-IbrLiveCampaignSession -Connection $connection -ConfirmTenant $Campaign.ConfirmTenant -Context (& $Context) -TenantProfile $init.TenantProfile
            $diagnosticFile = Join-Path $init.Run.Folder 'diagnostic-reads.json'
            Invoke-IbrLiveCampaignProbe -Uri $diagnosticRead -EvidenceFile $diagnosticFile
            $summary['diagnosticReads'] = $diagnosticFile
            Write-IbrLog ('Campaign {0}: {1} diagnostic read(s) (GET only) saved in {2}.' -f $Campaign.Name, $diagnosticRead.Count, $diagnosticFile)
        }
        if ($registryFrom) {
            Assert-IbrLiveCampaignSession -Connection $connection -ConfirmTenant $Campaign.ConfirmTenant -Context (& $Context) -TenantProfile $init.TenantProfile
            $stateProblems = @(Test-IbrLiveCampaignRegistryState -Registry $registry)
            if ($stateProblems.Count -gt 0) { throw ('The objects of the registry are not in their recorded state: nothing was written. ' + ($stateProblems -join '; ')) }
            Write-IbrLog ('Campaign {0}: {1} object(s) of the registry {2} checked in the tenant (id, name, state).' -f $Campaign.Name, @($registry.Entries).Count, $registryFrom)
            $registryProbe = @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'RegistryProbe' | Where-Object { $_ })
            if ($registryProbe.Count -gt 0) {
                $probeFile = Join-Path (Split-Path -Path $registry.File -Parent) 'registry-probe.json'
                Invoke-IbrLiveCampaignProbe -Uri $registryProbe -EvidenceFile $probeFile
                Write-IbrLog ('Campaign {0}: {1} diagnostic read(s) (GET only) saved in {2}.' -f $Campaign.Name, $registryProbe.Count, $probeFile)
            }            $registryExpect = @(Get-IbrLiveCampaignValue -Object $Campaign -Name 'RegistryExpect' | Where-Object { $null -ne $_ })
            if ($registryExpect.Count -gt 0) {
                $evidence = Join-Path (Split-Path -Path $registry.File -Parent) 'registry-state.json'
                $expectProblems = @(Test-IbrLiveCampaignRegistryExpectation -Registry $registry -Expect $registryExpect -EvidenceFile $evidence)
                if ($expectProblems.Count -gt 0) { throw ('The objects of the registry are not in their expected state: nothing was written. ' + ($expectProblems -join '; ')) }
                Write-IbrLog ('Campaign {0}: {1} object(s) match their expected properties and assignments (GET only); state saved in {2}.' -f $Campaign.Name, $registryExpect.Count, $evidence)
            }

        }
        if ($resumePoint) {
            Assert-IbrLiveCampaignSession -Connection $connection -ConfirmTenant $Campaign.ConfirmTenant -Context (& $Context) -TenantProfile $init.TenantProfile
            $stateProblems = @(Test-IbrLiveCampaignRegistryState -Registry $registry)
            $summary.resume.objectsChecked = @($registry.Entries).Count
            if ($stateProblems.Count -gt 0) { throw ('The objects of the campaign changed since the interruption: no resume. ' + ($stateProblems -join '; ')) }
            Write-IbrLog ('Campaign {0}: resume from {1}, {2} created object(s) checked in the tenant.' -f $Campaign.Name, $resumePoint.RestartScenario, @($registry.Entries).Count)
        }

        $status = 'Passed'
        $refusedAt = $null
        # isolateTypeFailures: a type whose step failed on its own result stops alone (with the types depending on it);
        # the other types go on. Never a write repeated, never a rollback run automatically.
        $isolate = [bool](Get-IbrLiveCampaignValue -Object $Campaign -Name 'IsolateTypeFailures')
        $blockedTypes = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::OrdinalIgnoreCase)
        $heldTypes = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::OrdinalIgnoreCase)
        $queue = [Collections.Generic.List[object]]::new()
        foreach ($step in @($Campaign.Steps)) { if ($step.Index -ge $startIndex) { $queue.Add($step) } }
        $position = 0
        while ($position -lt $queue.Count) {
            $step = $queue[$position]
            $position++
            $row = $summary.steps[$step.Index - 1]
            $stepType = [string]$step.TypeKey
            $isolatedBy = if ($stepType -and $step.Phase -ne 'Final' -and $blockedTypes.ContainsKey($stepType)) { $blockedTypes[$stepType] } elseif ($stepType -and $step.Phase -in @('Rollback', 'Verify') -and $heldTypes.ContainsKey($stepType)) { $heldTypes[$stepType] } else { '' }
            if ($isolatedBy) {
                $row.status = 'Isolated'
                $row.problems = @(('Not run: {0}.' -f $isolatedBy))
                & $save
                continue
            }
            if ($null -ne $refusedAt -and $step.Phase -ne 'Final') {
                # Probe: the cause is isolated by the refusal; only the read-only Final steps still run.
                $row.status = 'Skipped'
                $row.problems = @(('Not run: step {0} ({1}) isolated the cause.' -f $refusedAt.Index, $refusedAt.Scenario))
                continue
            }
            Set-IbrLogPath -Path $campaignLog
            try { Assert-IbrLiveCampaignSession -Connection $connection -ConfirmTenant $Campaign.ConfirmTenant -Context (& $Context) -TenantProfile $init.TenantProfile }
            catch {
                $row.status = 'NotRun'
                $status = if ($_.Exception.Data.Contains('IbrSessionExpired')) { 'SessionExpired' } else { 'Stopped' }
                $summary.problems.Add(('Before step {0} ({1}): {2}' -f $step.Index, $step.Scenario, $_.Exception.Message))
                Write-IbrLog $summary.problems[-1] -Level ERROR
                break
            }
            if ($step.AfterDryRun -and -not ($results.Contains($step.AfterDryRun) -and $results[$step.AfterDryRun].Status -eq 'DryRunPassed' -and $summary.steps[@($Campaign.Steps | Where-Object Scenario -eq $step.AfterDryRun)[0].Index - 1].resumed -eq $false)) {
                $status = 'Stopped'
                $summary.problems.Add(('Step {0} ({1}) not run: its dry run {2} did not pass in this session.' -f $step.Index, $step.Scenario, $step.AfterDryRun))
                break
            }
            Write-IbrLog ('Campaign {0}: step {1} {2} ({3}{4}), tenant {5} checked.' -f $Campaign.Name, $step.Index, $step.Scenario, $step.Tool, $(if ([bool]$step.Parameters['Execute']) { ', writes' } else { '' }), $Campaign.ConfirmTenant)
            $row.status = 'Started'
            $registry.Step = $step
            & $save
            $outcome = $null
            $refusedBefore = $registry.Refused.Count
            $errorsBefore = $registry.Errors.Count
            try {
                $parameters = Resolve-IbrLiveCampaignParameter -Parameters $step.Parameters -Results $results
                if ($allowList.Count -gt 0 -and [bool]$parameters['Execute']) {
                    $outside = @(@($parameters['ExpectedWrite']) | Where-Object { -not (Test-IbrLiveCampaignWriteAllowed -Write ([string]$_) -AllowList $allowList -CreatedId $registry.Ids) })
                    if ($outside.Count -gt 0) { throw ('the planned write(s) {0} are outside the allow list or name objects this campaign did not create: step not run.' -f ($outside -join ', ')) }
                }
                $outcome = Invoke-IbrLiveCampaignStep -Step $step -Parameters $parameters -AppRoot $AppRoot -Campaign $Campaign -TargetTenantId ([string]$connection.TenantId) -ConfigPath $ConfigPath -OutputRoot $OutputRoot -CampaignRegistry $registry -Confirm:$false
                $result = $outcome.Result
                $stepStatus = [string]$result.status
                $stepProblems = @($result.problems | ForEach-Object { [string]$_ })
            }
            catch {
                $stepStatus = 'Stopped'
                $stepProblems = @($_.Exception.Message)
                $result = $null
            }
            Set-IbrLogPath -Path $campaignLog
            if ($null -ne $outcome) { $row.folder = [string]$outcome.Run.Folder; $row.summaryFile = [string]$outcome.Run.SummaryFile }
            $sent = @(Get-IbrLiveCampaignSentWrite -SummaryFile $row.summaryFile)
            $row.sentWrites = $sent
            if ($allowList.Count -gt 0) {
                $unexpected = @($sent | Where-Object { -not (Test-IbrLiveCampaignWriteAllowed -Write $_ -AllowList $allowList -CreatedId $registry.Ids) })
                if ($unexpected.Count -gt 0) { $stepProblems += ('write(s) outside the allow list were sent: ' + ($unexpected -join ', ')); $stepStatus = 'Failed' }
                if ($registry.Errors.Count -gt $errorsBefore) { $stepProblems += @($registry.Errors | Select-Object -Skip $errorsBefore); $stepStatus = 'Failed' }
                if ($registry.Refused.Count -gt $refusedBefore) { $stepProblems += ('the campaign filter refused: ' + (@($registry.Refused | Select-Object -Skip $refusedBefore) -join ', ')); if ($stepStatus -in @('Passed', 'DryRunPassed')) { $stepStatus = 'Stopped' } }
            }
            if (-not [bool]$step.Parameters['Execute'] -and $sent.Count -gt 0) { $stepProblems += 'a step without writes sent writes'; $stepStatus = 'Failed' }
            $acceptRefusal = [int](Get-IbrLiveCampaignValue -Object $step -Name 'AcceptRefusal')
            if ($acceptRefusal -gt 0 -and $stepStatus -eq 'Failed' -and $registry.Errors.Count -eq $errorsBefore -and $registry.Refused.Count -eq $refusedBefore -and $null -ne $result) {
                $writeResult = Get-IbrLiveCampaignValue -Object $result -Name 'write'
                $refusalRunFolder = if ($null -ne $writeResult) { [string](Get-IbrLiveCampaignValue -Object $writeResult -Name 'runFolder') } else { '' }
                $planned = [string]@($step.Parameters['ExpectedWrite'])[0]
                $refusal = Test-IbrLiveCampaignRefusal -SummaryFile ([string]$row.summaryFile) -RunFolder $refusalRunFolder -ExpectedWrite $planned -Status $acceptRefusal
                if ($refusal.Accepted) {
                    $stepStatus = 'Refused'
                    $stepProblems = @(('{0} refused by Graph with HTTP {1} as the probe allows; nothing was created ({2}).' -f $planned, $acceptRefusal, $refusal.Diagnostic))
                    $refusedAt = $step
                    $summary['probe'] = [ordered]@{ refusedAt = $step.Scenario; status = $acceptRefusal; diagnostic = $refusal.Diagnostic }
                }
                else { $stepProblems += ('refusal not accepted: ' + $refusal.Reason) }
            }
            $row.status = $stepStatus
            $row.problems = @($stepProblems)
            $runFolder = ''
            $targets = @()
            $write = Get-IbrLiveCampaignValue -Object $result -Name 'write'
            if ($null -ne $write) {
                $runFolder = [string](Get-IbrLiveCampaignValue -Object $write -Name 'runFolder')
                $targets = @(@(Get-IbrLiveCampaignValue -Object $write -Name 'items') | Where-Object { $null -ne $_ -and (Get-IbrLiveCampaignValue -Object $_ -Name 'targetId') } | ForEach-Object { [pscustomobject]@{ typeKey = [string](Get-IbrLiveCampaignValue -Object $_ -Name 'typeKey'); targetId = [string](Get-IbrLiveCampaignValue -Object $_ -Name 'targetId') } })
            }
            $backup = Get-IbrLiveCampaignValue -Object $result -Name 'backup'
            $backupPath = if ($null -ne $backup) { [string](Get-IbrLiveCampaignValue -Object $backup -Name 'path') } else { '' }
            # The journal fingerprint is taken when the step ends: a rollback step later refuses a journal changed in between.
            $journalFile = if ($runFolder) { Join-Path $runFolder 'journal.jsonl' } else { '' }
            $journalSha = if ($journalFile -and (Test-Path -LiteralPath $journalFile -PathType Leaf)) { (Get-FileHash -LiteralPath $journalFile -Algorithm SHA256).Hash } else { '' }
            $row.journalSha256 = $journalSha; $row.runFolder = $runFolder; $row.targets = @($targets); $row.backupPath = $backupPath
            $results[$step.Scenario] = [pscustomobject]@{ Status = $stepStatus; SummaryFile = [string]$row.summaryFile; RunFolder = $runFolder; JournalSha256 = $journalSha; BackupPath = $backupPath; Targets = $targets }
            Write-IbrLog ('Campaign {0}: step {1} {2} -> {3}' -f $Campaign.Name, $step.Index, $step.Scenario, $stepStatus) -Level $(if ($stepStatus -in @('Passed', 'DryRunPassed', 'Refused')) { 'INFO' } else { 'ERROR' })
            if ($stepStatus -eq 'Refused') { & $save; continue }
            & $save
            if ($stepStatus -notin @('Passed', 'DryRunPassed') -and $isolate) {
                $uncertain = @(Get-IbrLiveCampaignUncertainWrite -SummaryFile ([string]$row.summaryFile))
                if ($uncertain.Count -gt 0) { $stepProblems += ('write(s) with an unknown result, the object may exist: ' + ($uncertain -join ', ') + '; no new creation until it is reconciled'); $row.problems = @($stepProblems) }
                $safety = ($registry.Errors.Count -gt $errorsBefore) -or ($registry.Refused.Count -gt $refusedBefore) -or ($uncertain.Count -gt 0)
                if (Test-IbrLiveCampaignIsolable -Step $step -Status $stepStatus -Problem @($stepProblems) -HasOutcome:($null -ne $outcome) -SafetyProblem:$safety) {
                    $left = @($registry.Entries | Where-Object { [string]$_.state -eq 'Present' })
                    $plan = Get-IbrLiveCampaignIsolation -Campaign $Campaign -TypeKey $stepType -ObjectsLeft:($left.Count -gt 0 -or $sent.Count -gt 0)
                    $reason = 'type {0} isolated after step {1} ({2}) ended {3}' -f $stepType, $step.Index, $step.Scenario, $stepStatus
                    foreach ($key in $plan.Blocked) { if (-not $blockedTypes.ContainsKey($key)) { $blockedTypes[$key] = $reason } }
                    $holdReason = $reason + '; kept: objects left by the isolated type may still reference it'
                    foreach ($key in $plan.Held) { if (-not $heldTypes.ContainsKey($key)) { $heldTypes[$key] = $holdReason } }
                    $status = 'Failed'
                    $summary.isolatedTypes.Add([ordered]@{ index = $step.Index; scenario = $step.Scenario; typeKey = $stepType; status = $stepStatus; problems = @($stepProblems); blocked = @($plan.Blocked); held = @($plan.Held) })
                    $summary.problems.Add(('Step {0} ({1}) ended {2}: {3} stopped (blocked: {4}; rollbacks kept: {5}); the other types go on, no step is repeated and nothing is rolled back automatically.' -f $step.Index, $step.Scenario, $stepStatus, $stepType, (@($plan.Blocked) -join ', '), $(if (@($plan.Held).Count) { @($plan.Held) -join ', ' } else { 'none' })))
                    Write-IbrLog $summary.problems[-1] -Level ERROR
                    & $save
                    continue
                }
            }
            if ($stepStatus -notin @('Passed', 'DryRunPassed') -and $continueDryRun -and $step.Tool -eq 'Restore' -and -not (Test-IbrLiveSessionExpired -Message $stepProblems)) {
                $otherRequests = @(Get-IbrLiveCampaignNonGetRequest -SummaryFile $row.summaryFile)
                if ($otherRequests.Count -eq 0 -and $null -ne $outcome -and $registry.Refused.Count -eq $refusedBefore) {
                    if ($status -ne 'Failed') { $status = 'CompletedWithProblems' }
                    Write-IbrLog ('Campaign {0}: step {1} ({2}) ended {3}; read-only campaign, no request other than GET: recorded, the next steps run.' -f $Campaign.Name, $step.Index, $step.Scenario, $stepStatus) -Level WARN
                    continue
                }
                $stepProblems += @($otherRequests | ForEach-Object { 'request other than GET: ' + $_ })
                $row.problems = @($stepProblems)
                & $save
            }
            if ($stepStatus -notin @('Passed', 'DryRunPassed')) {
                # Never repeated, never retried, never rolled back automatically: the next steps are not run.
                $status = if (Test-IbrLiveSessionExpired -Message $stepProblems) { 'SessionExpired' } elseif ($stepStatus -eq 'Failed') { 'Failed' } else { 'Stopped' }
                $summary.problems.Add(('Step {0} ({1}) ended {2}; the campaign stops here, no step is repeated and nothing is rolled back automatically.' -f $step.Index, $step.Scenario, $stepStatus))
                break
            }
        }
        $summary.status = $status
        if ($status -eq 'SessionExpired') { $summary.problems.Add('The Graph session expired or was signed out: no new sign-in during a campaign, no write repeated. Check the evidence of the last step, then resume the campaign (-Resume) for the steps not run.') }
    }
    catch {
        $summary.status = 'Stopped'
        $summary.problems.Add($_.Exception.Message)
        for ($exception = $_.Exception; $null -ne $exception; $exception = $exception.InnerException) { if ($exception.Data.Contains('IbrExitCode') -and [int]$exception.Data['IbrExitCode'] -eq 3) { $summary.status = 'SignInFailed'; break } }
    }
    finally {
        Set-IbrLiveCampaignWriteFilter -Filter $null -Confirm:$false
        $registry.Step = $null
        if ($null -ne $connection -or $summary.signIns -gt 0) {
            try { & $Disconnect; $summary.disconnected = $true } catch { $summary.problems.Add('Disconnect failed: ' + $_.Exception.Message) }
        }
        Set-IbrLogPath -Path $campaignLog
        try { $summary.objectsLeft = @(Write-IbrLiveCampaignManualRollback -Registry $registry -Folder $init.Run.Folder -Campaign $Campaign.Name) } catch { $summary.problems.Add('Manual rollback plan not written: ' + $_.Exception.Message) }
        if (@($summary.objectsLeft).Count -gt 0) { Write-IbrLog ('Campaign {0}: {1} object(s) created by the campaign are still in the tenant; see manual-rollback.md (never executed automatically).' -f $Campaign.Name, @($summary.objectsLeft).Count) -Level WARN }
        Write-IbrLog ('Campaign {0}: {1}; sign-ins {2}; disconnected {3}.' -f $Campaign.Name, $summary.status, $summary.signIns, $summary.disconnected) -Level $(if ($summary.status -eq 'Passed') { 'INFO' } else { 'ERROR' })
        & $save
    }
    return [pscustomobject]$summary
}

function Get-IbrLiveCampaignExitCode {
    <#
    .SYNOPSIS
        Exit code of a campaign: 0 Passed, 2 Failed, 3 sign-in failed, 4 session expired, 1 Stopped.
    #>
    [CmdletBinding()]
    [OutputType([int])]
    param([Parameter(Mandatory = $true)][string]$Status)
    switch ($Status) { 'Passed' { return 0 } 'Failed' { return 2 } 'SignInFailed' { return 3 } 'SessionExpired' { return 4 } default { return 1 } }
}

#endregion

Export-ModuleMember -Function @(
    'Import-IbrLiveCampaign', 'ConvertTo-IbrLiveCampaign', 'New-IbrLiveTypeCampaign', 'Test-IbrLiveCampaign', 'Get-IbrLiveCampaignReference', 'Compare-IbrLiveCampaignParameter', 'Resolve-IbrLiveCampaignParameter',
    'Test-IbrLiveSessionExpired', 'Assert-IbrLiveCampaignSession', 'Get-IbrLiveCampaignPreparationArgument', 'Get-IbrLiveCampaignStepType', 'Invoke-IbrLiveCampaignStep', 'Invoke-IbrLiveCampaign', 'Get-IbrLiveCampaignExitCode',
    'ConvertTo-IbrLiveCampaignGeneralWrite', 'Test-IbrLiveCampaignWriteAllowed', 'Test-IbrLiveCampaignRefusal', 'Get-IbrLiveCampaignSentWrite', 'Get-IbrLiveCampaignNonGetRequest', 'Get-IbrLiveCampaignPlanSha256', 'New-IbrLiveCampaignRegistry', 'Save-IbrLiveCampaignRegistry',
    'New-IbrLiveCampaignWriteFilter', 'Test-IbrLiveCampaignRegistryState', 'Test-IbrLiveCampaignRegistryExpectation', 'Invoke-IbrLiveCampaignProbe', 'Get-IbrLiveCampaignResumePoint', 'Write-IbrLiveCampaignManualRollback',
    'Get-IbrLiveCampaignIsolation', 'Test-IbrLiveCampaignIsolable', 'Get-IbrLiveCampaignUncertainWrite'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCByqgd5f1cY6Bt2
# m+dBIWa7uhfOLEA9u4DcvN7W8zBer6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIBX9MczFd3jnrfWp4bGTeQNwS3dzsd8EncJx8QD9xf25MA0GCSqG
# SIb3DQEBAQUABIIBgBsWMXId8KObxD4I2Wke8Amt0SN7HBDkDfa8YyvNkRb3tz+O
# gdZ6tBJhIKFmlErjg5bElOOnDORxl1GTboc12jZSLOLGQ2zZ1e9A1Hno0RyDk/ag
# UMWMPsHwJdUF1kBEk7dn95SyenJSRuA0xK/pVqMNziF6iNln2Ek5NPwHMws7DZQt
# FEejzVWh0OYeeoQuRT8lxhP5F7iCA8KRjU4fuKqj3VrNWVFwh/6Xa4S1V7tZxfWT
# 2DdAP0I+jYMQBQCyj71kb5dFsgNS4IsUdQZ2twJJo00N9PXz840MepOKlW94G2HO
# Um4Idzqve5YSK+umuVauAdspGR3LJgBmpFj414oVJ6kjj4iUnVzWIKSFP/JXs4Sr
# hFlQTVgEOR+/TVGLkzknI7DPfaBQteYsWurem5gpXHQPzlsrut1LOCsrDahFif03
# kvST/zoL+6V0bLYjJUiK9q1gVXYHZ0xc0Wh1nkbmh//j18uzVLG6nzUNorvRWzSR
# E174CX59veVN8nYGjaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjUxOTU1
# MDVaMC8GCSqGSIb3DQEJBDEiBCBQ/GYdITJp2mHiklSz3kP3XD1DM7H0c5GWFaVu
# 8EPtizANBgkqhkiG9w0BAQEFAASCAgCdyeBHQ+8krZpzD1T5ipASsGt4BhnLXOh4
# E+FumFCG+WkeTjTRcNa8YJPVOcgG9j1750aeY/z+rrj/Hm+SGopXZ5St9ZGtD0iN
# ouluHXiRJz0PF+hx3B8Sheo6bZEp2P8pokTI1+x6ikWU66PpAXyytSUYCS2CmoWn
# ZA/t6hmdw5tjzMYAVIXhVL3T/bOtzXIWMmlZ47QMNWV4gco256bUiXCzvqsO+FX5
# AhmP2tt16olqq1XDAI1ox0Wx9Rpn7P3edNR0vKq0UAR6oN1R7bSL4LimkQa4jE6y
# PQrUakERibOBxYpfMf1zyIH0IhbykwXvXUy9zgiwBEa9n+GJqtvHJK4EZWtEoE00
# i4NNIfTG+enIH5lspA8cCcjodY4jQmn/NjiRn5gbwQWr1Hs0H/o+1OTSKa4lyUBK
# VIkN2BLGAsxXKM2PgJsLiICVCAhuMSm3P7Z28D+utAhJdv4qK7aV60YxthphDkYY
# NN25f5NnPM2TpGSoI1wkpvm2RhcAHRqdF3MprQ9s/r2Oqb7xV8hLI5cwkHE2doyQ
# nJguLsgJ17Fup3ZErR3w63Txtm9r3GgP5+3P1QGfyRhOwUjekD7xKp5IeGhkV5bS
# C0msOI5jBu3W+SJ7RcGQ4KC5c5p1tP9bSSmBS1yVFBwY4jKMBomMLAwmYPiW4gPQ
# YvmgWMrFBQ==
# SIG # End signature block
