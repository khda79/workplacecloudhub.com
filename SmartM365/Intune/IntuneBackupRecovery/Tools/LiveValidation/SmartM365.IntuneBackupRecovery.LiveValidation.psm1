#Requires -Version 7.5
<#
.SYNOPSIS
    Live validation tools of Smart Intune Backup & Recovery: guarded restore, rollback and
    read-only verification scenarios on a Test tenant, reusable for every object type.

.DESCRIPTION
    Every scenario follows the same rules, enforced here and not by the caller:
    - the target tenant profile is Environment=Test, writable (Delegated, not BackupOnly), and the
      connected tenant id must equal -ConfirmTenant (a GUID) before any request; a certificate
      profile writes only in a campaign with an allow list and the IBR-TEST name prefix, when it
      has AllowCertificateWrite=true (Test-IbrApplicationWriteAllowed);
    - a dry run (GET only) runs first in the same session; the plan, the change preview and the
      Graph writes it lists must equal the expectations given by the operator, or nothing is written;
    - a guard transport refuses every write while no write is open, then allows at most MaxWrites
      writes; the engine write policy allows only the writes of the preview;
    - after the writes, each object is verified by the engine (post-restore validation, rollback
      verification), then independently by reading the tenant again (state of the tenant first:
      a journal status or AlreadyRolledBack is never taken as proof);
    - optional IBR-TEST prerequisites are fingerprinted (GET) before and after and must not change;
    - every step is appended to steps.jsonl (Started, Succeeded, Failed) and a summary.json is
      written in a folder outside the tool folder. No object value, secret or token is recorded.

    The module expects the engine modules (Core, Catalog, Graph, Adapters, Backup, Validate,
    Mapping, Restore) to be imported first. It contains no tenant id or object id.

.VERSION
    0.1.0
#>

Set-StrictMode -Version Latest

$script:IbrLiveWriteActions = @('Create', 'Update', 'Assign')
# Package library of the campaign (Set-IbrLivePackageLibrary): folder and protection, in memory only.
$script:IbrLivePackageLibrary = $null

#region Profile, tenant and folders

function Test-IbrLiveTargetProfile {
    <#
    .SYNOPSIS
        Returns why a tenant profile cannot be used by the live validation tools, or an empty
        string. -ConfirmTenant must be a GUID; the profile must be Environment=Test and, unless
        -ReadOnly, writable; a profile that holds another tenant GUID is refused.
        -ApplicationWrite (campaigns only, with -Config) accepts a certificate profile that
        Test-IbrApplicationWriteAllowed accepts.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)][psobject]$TenantProfile,
        [AllowEmptyString()][string]$ConfirmTenant = '',
        [switch]$ReadOnly,
        [switch]$ApplicationWrite,
        [AllowNull()][psobject]$Config = $null
    )
    $confirmed = [guid]::Empty
    if (-not [guid]::TryParse($ConfirmTenant, [ref]$confirmed) -or $confirmed -eq [guid]::Empty) { return '-ConfirmTenant must be the tenant id (GUID) of the test tenant; a domain name or an empty value is refused.' }
    if ([string]$TenantProfile.Environment -ne 'Test') { return ("Tenant profile '{0}' is not Environment=Test: the live validation tools only run against test tenants." -f $TenantProfile.Name) }
    if ((Get-IbrTenantProfileUsage -TenantProfile $TenantProfile) -eq 'BackupOnly') { return ("Tenant profile '{0}' is BackupOnly: it is a backup source and is never a live validation target." -f $TenantProfile.Name) }
    if (-not $ReadOnly) {
        $notWritable = if ($ApplicationWrite -and $null -ne $Config -and [string]$TenantProfile.AuthMode -eq 'Certificate') { Test-IbrApplicationWriteAllowed -TenantProfile $TenantProfile -Config $Config -ConfirmTenant $ConfirmTenant }
        else { Test-IbrTenantProfileWritable -TenantProfile $TenantProfile }
        if ($notWritable) { return $notWritable }
    }
    $profileGuid = [guid]::Empty
    if ([guid]::TryParse([string]$TenantProfile.TenantId, [ref]$profileGuid) -and $profileGuid -ne $confirmed) { return ("Tenant profile '{0}' targets tenant {1}, not -ConfirmTenant {2}." -f $TenantProfile.Name, $profileGuid, $confirmed) }
    return ''
}

function Test-IbrLiveSourceAllowed {
    <#
    .SYNOPSIS
        Returns why a backup cannot be used as the source of a live restore scenario, or an empty
        string. Refused: an encrypted archive, and a backup whose tenant is the tenant of a
        Production or BackupOnly profile of the configuration (no production configuration is
        copied to a test tenant by these tools).
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$BackupPath, [Parameter(Mandatory = $true)][psobject]$Source, [Parameter(Mandatory = $true)][psobject]$Config)
    if ($BackupPath -match '\.ibrenc$') { return 'Encrypted archives are not accepted by the live validation tools: use a synthetic or test tenant backup.' }
    $sourceTenant = [string]$Source.Manifest.tenantId
    $tenants = $Config.PSObject.Properties['Tenants']
    if ($null -eq $tenants -or $null -eq $tenants.Value) { return '' }
    foreach ($name in @($tenants.Value.PSObject.Properties.Name)) {
        $profileEntry = Get-IbrTenantProfile -Config $Config -Tenant $name
        $protected = [string]$profileEntry.Environment -eq 'Production' -or (Get-IbrTenantProfileUsage -TenantProfile $profileEntry) -eq 'BackupOnly'
        if ($protected -and $sourceTenant -and [string]$profileEntry.TenantId -eq $sourceTenant) { return ("The backup comes from the tenant of profile '{0}' (Production or BackupOnly): it is not used as a live validation source." -f $name) }
    }
    return ''
}

function Assert-IbrLiveConnectedTenant {
    <#
    .SYNOPSIS
        Throws unless both the sign-in result and the Graph context name -ConfirmTenant.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Connection,
        [Parameter(Mandatory = $true)][string]$ConfirmTenant,
        [AllowEmptyString()][string]$ContextTenantId = ''
    )
    if ([string]$Connection.TenantId -ne $ConfirmTenant) { throw ('The connected tenant {0} is not -ConfirmTenant {1}: stopped before any request.' -f $Connection.TenantId, $ConfirmTenant) }
    if ([string]$ContextTenantId -ne $ConfirmTenant) { throw ('The Graph context tenant {0} is not -ConfirmTenant {1}: stopped before any request.' -f $(if ($ContextTenantId) { $ContextTenantId } else { '(none)' }), $ConfirmTenant) }
}

function Connect-IbrLiveTenant {
    <#
    .SYNOPSIS
        One sign-in to the test tenant, then the tenant id and the scopes are checked before any
        request. A failed or canceled sign-in is not retried (exit code 3 in the scripts).
        -ApplicationWrite (campaigns only): a certificate sign-in may write; without it, or when no
        write permission is asked, a certificate session is locked read only.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Config,
        [Parameter(Mandatory = $true)][psobject]$TenantProfile,
        [Parameter(Mandatory = $true)][string]$ConfirmTenant,
        [Parameter(Mandatory = $true)][string[]]$Scopes,
        [switch]$UseDeviceCode,
        [switch]$ApplicationWrite
    )
    $signIn = @{ TenantProfile = $TenantProfile; Scopes = $Scopes; UseDeviceCode = $UseDeviceCode }
    if ($ApplicationWrite -and [string]$TenantProfile.AuthMode -eq 'Certificate' -and @($Scopes | Where-Object { $_ -like '*.ReadWrite.*' }).Count -gt 0) {
        $signIn.ApplicationWriteTenant = $ConfirmTenant
        $signIn.ApplicationWriteConfig = $Config
    }
    Set-IbrGraphSettings -BaseUri ([string]$Config.Graph.BaseUri) -V1BaseUri ([string]$Config.Graph.V1BaseUri) -MaxRetries ([int]$Config.Graph.MaxRetries)
    try { $connection = Connect-IbrGraph @signIn }
    catch {
        $exception = [InvalidOperationException]::new(('Sign-in failed or was canceled (not retried); nothing was read or written: {0}' -f $_.Exception.Message), $_.Exception)
        $exception.Data['IbrExitCode'] = 3
        throw $exception
    }
    try {
        $context = Get-IbrGraphContext
        Assert-IbrLiveConnectedTenant -Connection $connection -ConfirmTenant $ConfirmTenant -ContextTenantId $(if ($null -ne $context) { [string]$context.TenantId } else { '' })
        $missing = @($Scopes | Where-Object { $_ -notin @($connection.Scopes) })
        if ($missing.Count -gt 0) { throw ('The sign-in did not grant {0}: stopped before any request.' -f ($missing -join ', ')) }
    }
    catch { Disconnect-IbrGraph; throw }
    Write-IbrLog ('Connected to the test tenant {0} (checked before any request); scopes: {1}' -f $connection.TenantId, ($Scopes -join ', '))
    return $connection
}

function New-IbrLiveRun {
    <#
    .SYNOPSIS
        Creates the evidence folder of a scenario: <OutputRoot>\<tenant id>\<yyyyMMdd-HHmmss>-<scenario>.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][string]$OutputRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $true)][ValidatePattern('^[A-Za-z0-9-]{1,40}$')][string]$Scenario,
        [datetime]$Timestamp = [datetime]::UtcNow
    )
    $folder = Join-Path (Join-Path $OutputRoot (Get-IbrSafeFileName -Name $TenantId -MaxLength 120)) ('{0}-{1}' -f $Timestamp.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture), $Scenario)
    if (Test-Path -LiteralPath $folder) { throw "The live validation folder already exists: $folder" }
    if (-not $PSCmdlet.ShouldProcess($folder, 'Create the live validation folder')) { return $null }
    [IO.Directory]::CreateDirectory($folder) | Out-Null
    return [pscustomobject]@{ Folder = $folder; StepFile = (Join-Path $folder 'steps.jsonl'); SummaryFile = (Join-Path $folder 'summary.json'); Seq = 0; Scenario = $Scenario; TenantId = $TenantId }
}

function Add-IbrLiveStep {
    <#
    .SYNOPSIS
        Appends one step record to steps.jsonl (append only) and logs it. Data holds counts,
        labels, paths and ids, never an object value.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Run,
        [Parameter(Mandatory = $true)][string]$Step,
        [Parameter(Mandatory = $true)][ValidateSet('Started', 'Succeeded', 'Failed', 'Skipped')][string]$Status,
        [string]$Message = '',
        [hashtable]$Data = @{}
    )
    $Run.Seq++
    $entry = [ordered]@{ seq = $Run.Seq; timeUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [Globalization.CultureInfo]::InvariantCulture); scenario = $Run.Scenario; step = $Step; status = $Status }
    if ($Message) { $entry.message = $Message }
    foreach ($key in @($Data.Keys | Sort-Object)) { $entry[$key] = $Data[$key] }
    [IO.File]::AppendAllText($Run.StepFile, (ConvertTo-Json -InputObject $entry -Depth 8 -Compress) + "`r`n", [Text.UTF8Encoding]::new($false))
    Write-IbrLog ('Step {0} {1}{2}' -f $Step, $Status, $(if ($Message) { ': ' + $Message } else { '' })) -Level $(if ($Status -eq 'Failed') { 'ERROR' } else { 'INFO' })
}

function Initialize-IbrLiveTool {
    <#
    .SYNOPSIS
        Common start of the live validation scripts: configuration, catalog, profile checks, evidence
        folder (outside the tool folder) and log in that folder. Sends no Graph request.
        The evidence of a certificate profile goes to LiveValidation-AppOnly, apart from the
        functional validations (LiveValidation), unless -OutputRoot is given.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$AppRoot,
        [Parameter(Mandatory = $true)][string]$Tenant,
        [Parameter(Mandatory = $true)][string]$ConfirmTenant,
        [Parameter(Mandatory = $true)][string]$Scenario,
        [string]$ConfigPath = '',
        [string]$OutputRoot = '',
        [switch]$ReadOnly,
        [switch]$ApplicationWrite
    )
    if (-not $ConfigPath) { $ConfigPath = Join-Path $AppRoot 'SmartM365-IntuneBackupRecovery.config.json' }
    $config = Import-IbrConfiguration -ConfigPath $ConfigPath -TemplatePath (Join-Path $AppRoot 'SmartM365-IntuneBackupRecovery.config.json.template')
    $tenantProfile = Get-IbrTenantProfile -Config $config -Tenant $Tenant
    $refused = Test-IbrLiveTargetProfile -TenantProfile $tenantProfile -ConfirmTenant $ConfirmTenant -ReadOnly:$ReadOnly -ApplicationWrite:$ApplicationWrite -Config $config
    if ($refused) { throw $refused }
    $runRoot = Resolve-IbrPath -Path ([string]$config.Paths.RunRoot) -BaseDirectory $AppRoot
    if (-not $OutputRoot) { $OutputRoot = Join-Path (Split-Path -Path $runRoot -Parent) $(if ([string]$tenantProfile.AuthMode -eq 'Certificate') { 'LiveValidation-AppOnly' } else { 'LiveValidation' }) }
    $OutputRoot = Resolve-IbrPath -Path $OutputRoot -BaseDirectory $AppRoot
    if (Test-IbrPathInside -Path $OutputRoot -Parent $AppRoot) { throw "The live validation output folder must be outside the tool folder (it holds tenant ids): $OutputRoot" }
    $catalog = Import-IbrCatalog -Path (Join-Path $AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
    $run = New-IbrLiveRun -OutputRoot $OutputRoot -TenantId $ConfirmTenant -Scenario $Scenario -Confirm:$false -WhatIf:$false
    $logPath = Initialize-IbrLog -Directory $run.Folder -MaxFiles 5
    Write-IbrLog ('Live validation {0} on tenant profile {1} (Test), -ConfirmTenant {2}. Evidence folder: {3}' -f $Scenario, $tenantProfile.Name, $ConfirmTenant, $run.Folder)
    return [pscustomobject]@{ Config = $config; TenantProfile = $tenantProfile; Catalog = $catalog; RunRoot = $runRoot; Run = $run; LogPath = $logPath }
}

#endregion

#region Guard

# Campaign write filter (set by the live campaign for the time of a campaign): Check (method,
# path, body) returns why a write is refused, or ''; Done (method, path, response) is called after
# each write that Graph accepted.
$script:IbrLiveCampaignWriteFilter = $null

function Set-IbrLiveCampaignWriteFilter {
    <#
    .SYNOPSIS
        Sets (or with $null removes) the campaign write filter that every guard installed from now
        on applies before each write, on top of its own checks.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([AllowNull()][psobject]$Filter)
    if ($null -ne $Filter -and (-not ($Filter.Check -is [scriptblock]) -or -not ($Filter.Done -is [scriptblock]))) { throw 'A campaign write filter has a Check and a Done scriptblock.' }
    if ($PSCmdlet.ShouldProcess('live validation guard', 'Set the campaign write filter')) { $script:IbrLiveCampaignWriteFilter = $Filter }
}

function Start-IbrLiveGuard {
    <#
    .SYNOPSIS
        Installs the guard: read-only session, write policy that allows nothing, request journal,
        and a transport that refuses every write until Open-IbrLiveWrite, then allows at most
        MaxWrites writes (a DELETE without body and without query). Wraps the current transport.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [ValidateRange(0, 50)][int]$MaxWrites = 0,
        [string]$Reason = 'live validation: GET only until a planned write is opened'
    )
    if (-not $PSCmdlet.ShouldProcess('Graph session', 'Install the live validation guard')) { return $null }
    $state = [pscustomobject]@{
        MaxWrites = $MaxWrites; WriteOpen = $false; Writes = [Collections.Generic.List[string]]::new(); Refused = [Collections.Generic.List[string]]::new()
        # Source ids no write may carry: a GUID anywhere in the body (also inside a composite assignment id), a short id as a JSON string.
        Forbidden = [Collections.Generic.List[string]]::new(); BodiesChecked = 0; Throttled = [Collections.Generic.List[string]]::new()
        Inner = (Get-IbrGraphTransport); PreviousMode = (Get-IbrGraphSessionMode); CampaignFilter = $script:IbrLiveCampaignWriteFilter
    }
    # The guard runs in its own scope (GetNewClosure): the functions it calls are captured here.
    $errorInfo = (Get-Command -Name Get-IbrHttpErrorInfo).ScriptBlock
    $writeLog = (Get-Command -Name Write-IbrLog).ScriptBlock
    $guard = {
        param($Method, $Uri, $Body)
        if ($Method -ne 'GET') {
            $parsed = [Uri]$Uri
            $label = '{0} {1}' -f $Method, $parsed.AbsolutePath
            $why = if (-not $state.WriteOpen) { 'no write is open (dry run or verification)' }
            elseif ($state.Writes.Count -ge $state.MaxWrites) { 'the scenario allows {0} write(s)' -f $state.MaxWrites }
            elseif ($Method -eq 'DELETE' -and ($parsed.Query -or -not [string]::IsNullOrEmpty([string]$Body))) { 'a DELETE carries neither body nor query' }
            elseif (@($state.Forbidden | Where-Object { $text = [string]$Body; if ($_ -match '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') { $text.IndexOf($_, [StringComparison]::OrdinalIgnoreCase) -ge 0 } else { $text.Contains('"' + $_ + '"') } }).Count -gt 0) { 'its body carries a source id of the backup that the target does not have' }
            elseif ($null -ne $state.CampaignFilter) { [string](& $state.CampaignFilter.Check $Method $parsed.AbsolutePath $Body) }
            else { '' }
            if ($why) { $state.Refused.Add($label); throw ('Live validation guard: {0} refused, {1}. Nothing was sent.' -f $label, $why) }
            $state.BodiesChecked++
            $state.Writes.Add($label)
        }
        try {
            $response = if ($null -ne $state.Inner) { & $state.Inner $Method $Uri $Body }
            elseif (-not [string]::IsNullOrEmpty([string]$Body)) { Invoke-MgGraphRequest -Method $Method -Uri $Uri -Body $Body -ContentType 'application/json' -OutputType Json -ErrorAction Stop }
            else { Invoke-MgGraphRequest -Method $Method -Uri $Uri -OutputType Json -ErrorAction Stop }
        }
        catch {
            # HTTP 429: Graph throttled the request and did not apply it, so the engine may send it
            # again within the write limit. Any other failure keeps counting (its effect is unknown).
            if ($Method -ne 'GET' -and [int](& $errorInfo -ErrorRecord $_).StatusCode -eq 429) { $state.Writes.RemoveAt($state.Writes.Count - 1); $state.Throttled.Add(('{0} {1}' -f $Method, ([Uri]$Uri).AbsolutePath)) }
            throw
        }
        # The write was accepted by Graph: a failure of the campaign bookkeeping never turns it into an error.
        if ($Method -ne 'GET' -and $null -ne $state.CampaignFilter) { try { & $state.CampaignFilter.Done $Method ([Uri]$Uri).AbsolutePath $response } catch { & $writeLog ('Campaign registry not updated after {0} {1}: {2}' -f $Method, ([Uri]$Uri).AbsolutePath, $_.Exception.Message) -Level ERROR } }
        return $response
    }.GetNewClosure()
    Set-IbrGraphTransport -Transport $guard
    Set-IbrGraphSessionMode -Mode ReadOnly -Reason $Reason -Confirm:$false
    Set-IbrGraphWritePolicy -AllowedPattern @('^$') -Confirm:$false
    Start-IbrGraphRequestJournal -Confirm:$false
    return $state
}

function Open-IbrLiveWrite {
    <#
    .SYNOPSIS
        Opens the planned writes: engine write policy limited to the patterns of the preview,
        read-write session, guard open (still limited to MaxWrites).
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][psobject]$Guard,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$AllowedPattern,
        [Collections.IDictionary]$CreatePattern = @{}
    )
    if (@($AllowedPattern).Count -eq 0) { throw 'No planned write: nothing to open.' }
    if ($Guard.MaxWrites -lt 1) { throw 'The guard allows no write.' }
    if (-not $PSCmdlet.ShouldProcess('Graph session', 'Open the planned writes')) { return }
    Set-IbrGraphWritePolicy -AllowedPattern $AllowedPattern -CreatePattern $CreatePattern -Confirm:$false
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    $Guard.WriteOpen = $true
    Write-IbrLog ('Writes opened: at most {0}, only {1}' -f $Guard.MaxWrites, (@($AllowedPattern) -join ' ; '))
}

function Close-IbrLiveWrite {
    <#
    .SYNOPSIS
        Closes the writes: guard closed, read-only session, write policy that allows nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Guard, [string]$Reason = 'live validation: verification after the writes')
    $Guard.WriteOpen = $false
    Set-IbrGraphSessionMode -Mode ReadOnly -Reason $Reason -Confirm:$false -WhatIf:$false
    Set-IbrGraphWritePolicy -AllowedPattern @('^$') -Confirm:$false -WhatIf:$false
}

function Stop-IbrLiveGuard {
    <#
    .SYNOPSIS
        Removes the guard (previous transport and session mode back, no write policy, journal
        stopped) and returns the Graph requests of the session (method, path, outcome).
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([AllowNull()][psobject]$Guard)
    $requests = @(Get-IbrGraphRequestJournal)
    if (-not $PSCmdlet.ShouldProcess('Graph session', 'Remove the live validation guard')) { return $requests }
    Stop-IbrGraphRequestJournal -Confirm:$false
    Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
    if ($null -ne $Guard) {
        $Guard.WriteOpen = $false
        Set-IbrGraphTransport -Transport $Guard.Inner
        Set-IbrGraphSessionMode -Mode $Guard.PreviousMode -Reason 'live validation guard removed' -Confirm:$false
    }
    return $requests
}

#endregion

#region Expectations

function Test-IbrLiveWriteListMatch {
    <#
    .SYNOPSIS
        True when the previewed writes are exactly the expected writes (same number, each one
        matched once). In an expected write, "<child id>" stands for one path segment: the id of
        an item of a child collection (such as a localized message of a notification template)
        that exists only in the target. Everything else is compared exactly.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowEmptyCollection()][string[]]$Actual = @(), [AllowEmptyCollection()][string[]]$Expected = @())
    $remaining = [Collections.Generic.List[string]]::new()
    foreach ($write in @($Actual)) { $remaining.Add([string]$write) }
    if ($remaining.Count -ne @($Expected).Count) { return $false }
    # Exact expectations first, then those with a child id, so a pattern never takes an exact write.
    foreach ($write in @(@($Expected) | Sort-Object { ([string]$_).Contains('<child id>') })) {
        $text = [string]$write
        $index = if ($text.Contains('<child id>')) {
            $pattern = '^' + [regex]::Escape($text).Replace('<child\ id>', '[^/]+') + '$'
            $found = -1
            for ($i = 0; $i -lt $remaining.Count; $i++) { if ($remaining[$i] -cmatch $pattern) { $found = $i; break } }
            $found
        }
        else { $remaining.IndexOf($text) }
        if ($index -lt 0) { return $false }
        $remaining.RemoveAt($index)
    }
    return ($remaining.Count -eq 0)
}

function Test-IbrLivePlanExpectation {
    <#
    .SYNOPSIS
        Compares a restore plan and its change preview with the expectations of the operator.
        Returns the mismatches (empty when everything matches): plan write actions
        ("Action:TypeKey"), Blocked items, preview errors, previewed writes ("METHOD path", exact
        list) and their number.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter(Mandatory = $true)][psobject]$Plan,
        [AllowEmptyCollection()][object[]]$Preview = @(),
        [AllowEmptyCollection()][string[]]$ExpectedAction = @(),
        [AllowEmptyCollection()][string[]]$ExpectedWrite = @(),
        [int]$MaxWrites = -1,
        # "Blocked:TypeKey": an item the tool must refuse to restore (export-only type), never written.
        [AllowEmptyCollection()][string[]]$ExpectedBlocked = @()
    )
    $problems = [Collections.Generic.List[string]]::new()
    $actions = @(@($Plan.items) | Where-Object { [string]$_.action -in $script:IbrLiveWriteActions } | ForEach-Object { '{0}:{1}' -f $_.action, $_.typeKey } | Sort-Object)
    $wanted = @(@($ExpectedAction) | Sort-Object)
    if (($actions -join '|') -ne ($wanted -join '|')) { $problems.Add(('plan actions are [{0}], expected [{1}]' -f ($actions -join ', '), ($wanted -join ', '))) }
    $blocked = @(@($Plan.items) | Where-Object { [string]$_.action -eq 'Blocked' })
    foreach ($item in $blocked) { if (('Blocked:' + $item.typeKey) -notin @($ExpectedBlocked)) { $problems.Add(('plan item {0} "{1}" is Blocked: {2}' -f $item.typeKey, $item.displayName, (@($item.reasons) -join ' | '))) } }
    $blockedKeys = @($blocked | ForEach-Object { 'Blocked:' + $_.typeKey } | Sort-Object)
    if (@($ExpectedBlocked).Count -gt 0 -and (($blockedKeys -join '|') -ne (@(@($ExpectedBlocked) | Sort-Object) -join '|'))) { $problems.Add(('blocked plan items are [{0}], expected [{1}]' -f ($blockedKeys -join ', '), (@($ExpectedBlocked) -join ', '))) }
    foreach ($item in @(@($Preview) | Where-Object { $null -ne $_ -and [string]$_.status -in @('Error', 'TargetMissing') })) { $problems.Add(('change preview of {0} "{1}" is {2}: {3}' -f $item.typeKey, $item.displayName, $item.status, $item.message)) }
    $writes = @(@($Preview) | Where-Object { $null -ne $_ } | ForEach-Object { @($_.writes) } | ForEach-Object { [string]$_ } | Sort-Object)
    $expected = @(@($ExpectedWrite) | Sort-Object)
    if (-not (Test-IbrLiveWriteListMatch -Actual $writes -Expected $expected)) { $problems.Add(('previewed writes are [{0}], expected [{1}]' -f ($writes -join ', '), ($expected -join ', '))) }
    if ($MaxWrites -ge 0 -and $writes.Count -gt $MaxWrites) { $problems.Add(('{0} previewed write(s), the scenario allows {1}' -f $writes.Count, $MaxWrites)) }
    return $problems.ToArray()
}

function Test-IbrLiveRollbackExpectation {
    <#
    .SYNOPSIS
        Compares a rollback preview with the expectations: operations to undo ("OPERATION:TypeKey"
        of the WillWrite items), preview errors, previewed writes (exact list) and their number.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [AllowEmptyCollection()][object[]]$Preview = @(),
        [AllowEmptyCollection()][string[]]$ExpectedOperation = @(),
        [AllowEmptyCollection()][string[]]$ExpectedWrite = @(),
        [int]$MaxWrites = -1
    )
    $problems = [Collections.Generic.List[string]]::new()
    $items = @(@($Preview) | Where-Object { $null -ne $_ })
    $operations = @($items | Where-Object { [string]$_.status -eq 'WillWrite' } | ForEach-Object { '{0}:{1}' -f $_.operation, $_.typeKey } | Sort-Object)
    $wanted = @(@($ExpectedOperation) | Sort-Object)
    if (($operations -join '|') -ne ($wanted -join '|')) { $problems.Add(('operations to undo are [{0}], expected [{1}]' -f ($operations -join ', '), ($wanted -join ', '))) }
    foreach ($item in @($items | Where-Object { [string]$_.status -eq 'Error' })) { $problems.Add(('rollback preview of seq {0} {1} failed: {2}' -f $item.seq, $item.operation, $item.message)) }
    $writes = @($items | ForEach-Object { @($_.writes) } | ForEach-Object { [string]$_ } | Sort-Object)
    $expected = @(@($ExpectedWrite) | Sort-Object)
    if (-not (Test-IbrLiveWriteListMatch -Actual $writes -Expected $expected)) { $problems.Add(('previewed writes are [{0}], expected [{1}]' -f ($writes -join ', '), ($expected -join ', '))) }
    if ($MaxWrites -ge 0 -and $writes.Count -gt $MaxWrites) { $problems.Add(('{0} previewed write(s), the scenario allows {1}' -f $writes.Count, $MaxWrites)) }
    return $problems.ToArray()
}

function Test-IbrLiveSentWrite {
    <#
    .SYNOPSIS
        Checks the writes really sent (request journal) against the previewed writes (a write
        throttled with HTTP 429 was not applied and is not counted): at most MaxWrites, each answered OK, each previewed write sent ("<new id>" matches the id of the
        created object, "<child id>" the id of a child item of the target). Returns Problems and Extra (writes not in the preview, allowed by the
        engine under an object the run created, within MaxWrites).
    #>
    [CmdletBinding()]
    param(
        [AllowEmptyCollection()][object[]]$Request = @(),
        [AllowEmptyCollection()][string[]]$ExpectedWrite = @(),
        [int]$MaxWrites = 0
    )
    $problems = [Collections.Generic.List[string]]::new()
    # A write throttled by Graph (HTTP 429) was not applied: the engine sends it again, it is not counted.
    $sent = @(@($Request) | Where-Object { $null -ne $_ -and [string]$_.method -ne 'GET' -and [string]$_.outcome -ne 'HTTP 429' })
    if ($sent.Count -gt $MaxWrites) { $problems.Add(('{0} write(s) sent, the scenario allows {1}' -f $sent.Count, $MaxWrites)) }
    $remaining = [Collections.Generic.List[string]]::new()
    foreach ($request in $sent) {
        $label = '{0} {1}' -f $request.method, $request.path
        if ([string]$request.outcome -ne 'OK') {
            $diagnostic = if ($request.PSObject.Properties['diagnostic'] -and [string]$request.diagnostic) { ' ({0})' -f $request.diagnostic } else { '' }
            $problems.Add(('{0} answered {1}{2}' -f $label, $request.outcome, $diagnostic))
        }
        $remaining.Add($label)
    }
    foreach ($write in @($ExpectedWrite)) {
        $text = [string]$write
        # Announced, sent only when the upload address expires.
        if ($text -match '^POST .+/contentVersions/[^/]+/files/[^/]+/renewUpload$') { continue }
        if ($text -like 'PATCH/PUT (adapter) *') { $methodPattern = '(PATCH|PUT|POST)'; $path = $text.Substring('PATCH/PUT (adapter) '.Length) }
        else { $methodPattern, $path = $text.Split(' ', 2); $methodPattern = [regex]::Escape($methodPattern) }
        $pattern = '^' + $methodPattern + ' ' + [regex]::Escape([string]$path).Replace('<new\ id>', '[^/]+').Replace('<child\ id>', '[^/]+') + '$'
        $index = -1
        for ($i = 0; $i -lt $remaining.Count; $i++) { if ($remaining[$i] -match $pattern) { $index = $i; break } }
        if ($index -lt 0) { $problems.Add(('previewed write not sent: {0}' -f $text)) } else { $remaining.RemoveAt($index) }
    }
    return [pscustomobject]@{ Problems = $problems.ToArray(); Extra = $remaining.ToArray(); Sent = @($sent | ForEach-Object { '{0} {1} -> {2}' -f $_.method, $_.path, $_.outcome }) }
}

#endregion

#region Tenant state

function Get-IbrLivePrerequisiteFingerprint {
    <#
    .SYNOPSIS
        Reads (GET) every object of a test prerequisites inventory that was not removed and returns
        its status (Present, Renamed, Missing) and the SHA-256 of what Graph returned. The objects
        are never written.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$InventoryPath, [Parameter(Mandatory = $true)][string]$TenantId)
    $inventory = Read-IbrJsonFile -Path $InventoryPath
    if ([string]$inventory.tenantId -ne $TenantId) { throw ('The prerequisites inventory is for tenant {0}, not {1}.' -f $inventory.tenantId, $TenantId) }
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($object in @($inventory.objects | Where-Object { $null -ne $_ -and -not ($_.PSObject.Properties['removedUtc'] -and $_.removedUtc) })) {
        $uri, $api = switch ([string]$object.kind) {
            'Group' { ('/groups/{0}?$select=id,displayName,description,mailNickname,securityEnabled,mailEnabled,groupTypes,membershipRule' -f $object.id), 'v1.0' }
            'ScopeTag' { ('/deviceManagement/roleScopeTags/{0}' -f $object.id), 'beta' }
            'AssignmentFilter' { ('/deviceManagement/assignmentFilters/{0}' -f $object.id), 'beta' }
            default { throw ('Unknown prerequisite kind {0}.' -f $object.kind) }
        }
        $row = [pscustomobject][ordered]@{ key = [string]$object.key; kind = [string]$object.kind; id = [string]$object.id; expectedName = [string]$object.displayName; displayName = ''; status = ''; fingerprint = '' }
        try {
            $read = Invoke-IbrGraphRequest -Method GET -Uri $uri -Api $api -Step ('Check prerequisite ' + $object.key) -MaxRetries 1
            $row.displayName = [string]$read.displayName
            $row.status = if ($row.displayName -ceq $row.expectedName) { 'Present' } else { 'Renamed' }
            $row.fingerprint = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $read -Depth 20 -Compress))))
        }
        catch {
            if (-not (Test-IbrGraphObjectNotFound -ErrorRecord $_ -Id ([string]$object.id))) { throw }
            $row.status = 'Missing'
        }
        $rows.Add($row)
    }
    return $rows.ToArray()
}

function Compare-IbrLivePrerequisiteFingerprint {
    <#
    .SYNOPSIS
        Returns the differences between two prerequisite readings (missing, renamed or changed objects).
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([AllowEmptyCollection()][object[]]$Before = @(), [AllowEmptyCollection()][object[]]$After = @())
    $problems = [Collections.Generic.List[string]]::new()
    $afterByKey = @{}
    foreach ($row in @($After | Where-Object { $null -ne $_ })) { $afterByKey[[string]$row.key] = $row }
    foreach ($row in @($Before | Where-Object { $null -ne $_ })) {
        $now = $afterByKey[[string]$row.key]
        if ($null -eq $now) { $problems.Add(('prerequisite {0} was not read again' -f $row.key)); continue }
        if ([string]$now.status -ne 'Present') { $problems.Add(('prerequisite {0} ({1}) is {2}' -f $row.key, $row.id, $now.status)); continue }
        if ([string]$now.fingerprint -ne [string]$row.fingerprint) { $problems.Add(('prerequisite {0} ({1}) changed' -f $row.key, $row.id)) }
    }
    if (@($After).Count -ne @($Before).Count) { $problems.Add(('{0} prerequisite(s) before, {1} after' -f @($Before).Count, @($After).Count)) }
    return $problems.ToArray()
}

function Test-IbrLiveObjectAbsent {
    <#
    .SYNOPSIS
        Reads an object by id (GET) to confirm it is gone: HTTP 404, or HTTP 400 with the exact code
        ResourceNotFound on that id (Intune right after a delete); the engine read must agree. Any
        other error is thrown.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Type, [Parameter(Mandatory = $true)][string]$EndpointPath, [Parameter(Mandatory = $true)][string]$TargetId)
    $raw = 'exists'
    $absentByGet = $false
    try { [void](Invoke-IbrGraphRequest -Method GET -Uri ('{0}/{1}' -f $EndpointPath, $TargetId) -Api ([string]$Type.api) -Step 'Check deletion' -MaxRetries 0) }
    catch {
        if (-not (Test-IbrGraphObjectNotFound -ErrorRecord $_ -Id $TargetId)) { throw }
        $code = [string]$_.Exception.Data['GraphErrorCode']
        $raw = 'HTTP {0}{1}' -f (Get-IbrGraphErrorStatus -ErrorRecord $_), $(if ($code) { ' ' + $code } else { '' })
        $absentByGet = $true
    }
    $state = Get-IbrTargetObjectState -Type $Type -EndpointPath $EndpointPath -TargetId $TargetId
    return [pscustomobject]@{ TargetId = $TargetId; Absent = ($absentByGet -and $null -eq $state); Get = $raw; EngineRead = $(if ($null -eq $state) { 'absent' } else { 'exists' }) }
}

function Test-IbrLiveRollbackResult {
    <#
    .SYNOPSIS
        Verifies against the tenant (GET only), independently of the journal statuses, every
        rollback of a run whose operation succeeded: a deleted object is absent, a put back object
        equals its snapshot, put back assignments equal the snapshot assignments.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RunFolder, [Parameter(Mandatory = $true)][psobject]$Catalog, [int[]]$RefSeq = @())
    $folder = (Resolve-Path -LiteralPath $RunFolder -ErrorAction Stop).ProviderPath
    $selected = @($RefSeq)
    $journal = @(Read-IbrRestoreJournal -RunFolder $folder)
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($state in @(Get-IbrRollbackVerificationState -RunFolder $folder | Where-Object { $_.rollback -eq 'Succeeded' -and ($selected.Count -eq 0 -or $_.refSeq -in $selected) })) {
        $original = @($journal | Where-Object { [int]$_.seq -eq [int]$state.refSeq }) | Select-Object -First 1
        $row = [pscustomobject][ordered]@{ refSeq = $state.refSeq; operation = $state.operation; typeKey = ''; displayName = ''; targetId = $state.targetId; journalVerification = $state.verification; reconciled = $state.reconciled; live = ''; details = [Collections.Generic.List[string]]::new() }
        $rows.Add($row)
        try {
            if ($null -eq $original) { throw ('Journal entry seq {0} not found.' -f $state.refSeq) }
            $row.typeKey = [string]$original.typeKey
            $row.displayName = [string]$original.displayName
            $type = @($Catalog.types | Where-Object { $_.key -eq [string]$original.typeKey }) | Select-Object -First 1
            if ($null -eq $type) { throw ('Type {0} not in the catalog.' -f $original.typeKey) }
            $endpoint = [string]$original.endpoint
            $targetId = [string]$original.targetId
            if ([string]$state.operation -eq 'ROLLBACK_CREATE') {
                $absent = Test-IbrLiveObjectAbsent -Type $type -EndpointPath $endpoint -TargetId $targetId
                $row.details.Add(('GET {0}; engine read {1}' -f $absent.Get, $absent.EngineRead))
                $row.live = if ($absent.Absent) { 'Verified' } else { 'Failed' }
                continue
            }
            $snapshotEntry = $original
            $snapshotFile = if ($original.PSObject.Properties['snapshotFile']) { [string]$original.snapshotFile } else { '' }
            if (-not $snapshotFile -and $original.PSObject.Properties['refSeq']) {
                $started = @($journal | Where-Object { [int]$_.seq -eq [int]$original.refSeq }) | Select-Object -First 1
                if ($null -ne $started -and $started.PSObject.Properties['snapshotFile']) { $snapshotFile = [string]$started.snapshotFile; $snapshotEntry = $started }
            }
            if (-not $snapshotFile) { throw 'No snapshot recorded for this operation.' }
            $snapshot = Read-IbrRollbackSnapshot -RunFolder $folder -Entry $snapshotEntry
            $current = Get-IbrTargetObjectState -Type $type -EndpointPath $endpoint -TargetId $targetId
            if ($null -eq $current) { $row.details.Add('the object no longer exists'); $row.live = 'Failed'; continue }
            if ([string]$state.operation -eq 'ROLLBACK_UPDATE') {
                foreach ($difference in @(Get-IbrRestoreDifference -Type $type -ExpectedObject $snapshot.object -ActualObject $current.Body)) { $row.details.Add(('difference with the snapshot: {0} ({1})' -f $difference.path, $difference.kind)) }
            }
            else {
                $compare = Compare-IbrAssignmentSet -Expected @($snapshot.assignments | Where-Object { $null -ne $_ }) -Actual @($current.Assignments | Where-Object { $null -ne $_ })
                foreach ($key in @($compare.missing)) { $row.details.Add('assignment missing: ' + $key) }
                foreach ($change in @($compare.changed)) { $row.details.Add('assignment changed: ' + $change) }
                foreach ($key in @($compare.extra)) { $row.details.Add('assignment not in the snapshot: ' + $key) }
            }
            $row.live = if ($row.details.Count -eq 0) { 'Verified' } else { 'Failed' }
        }
        catch { $row.live = 'Error'; $row.details.Add($_.Exception.Message) }
    }
    return $rows.ToArray()
}

#endregion

#region Scenarios

function Get-IbrLiveSourceOnlyId {
    <#
    .SYNOPSIS
        Source ids of a backup that no write to the target may carry: ids of the backup objects and
        of their references whose map entry has another target id (or none). Ids without a map entry
        (built-in objects such as the default scope tag) and ids equal in both tenants are left out.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Source, [Parameter(Mandatory = $true)][psobject]$Map)
    $ids = [Collections.Generic.List[string]]::new()
    foreach ($item in @($Source.Items)) {
        $pairs = @([pscustomobject]@{ kind = [string]$item.TypeKey; id = [string]$item.Envelope.ibr.sourceId })
        $pairs += @(@($item.Envelope.ibr.references) | Where-Object { $null -ne $_ } | ForEach-Object { [pscustomobject]@{ kind = [string]$_.kind; id = [string]$_.id } })
        foreach ($pair in $pairs) {
            if (-not $pair.id -or $ids.Contains($pair.id)) { continue }
            $entry = Get-IbrMapEntry -Map $Map -Kind $pair.kind -Id $pair.id
            if ($null -ne $entry -and [string]$entry.targetId -ne $pair.id) { $ids.Add($pair.id) }
        }
    }
    return $ids.ToArray()
}
function Get-IbrLiveRunSourceOnlyId {
    <#
    .SYNOPSIS
        Source ids that a rollback of a run may not send: the source ids of the run mapping file
        (mapping.json) whose target id differs. A rollback writes snapshots of the target, so a
        source id in its body would be an error.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][string]$RunFolder)
    $path = Join-Path $RunFolder 'mapping.json'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return @() }
    $document = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
    return @(@($document.entries) | Where-Object { $null -ne $_ -and [string]$_.sourceId -and [string]$_.sourceId -ne [string]$_.targetId } | ForEach-Object { [string]$_.sourceId } | Select-Object -Unique)
}
function Set-IbrLivePackageLibrary {
    <#
    .SYNOPSIS
        Library of the app packages for the steps of this process: folder and protection of the packages
        and of the backups made with them. Without -Protection the library is removed. Never written to a file.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([string]$StoreRoot = '', [AllowNull()][psobject]$Protection)
    if (-not $PSCmdlet.ShouldProcess('Live validation', 'Set the package library')) { return }
    $script:IbrLivePackageLibrary = if ($null -ne $Protection -and $StoreRoot) { [pscustomobject]@{ StoreRoot = $StoreRoot; Protection = $Protection } } else { $null }
}

function Get-IbrLiveInventoryType {
    <#
    .SYNOPSIS
        Catalog types for the target inventory of a scenario: the types of the source objects that
        -IncludeType and -IncludeKey select (every object when both are empty) and the types they
        refer to. Types of objects left out are not read, so their read permissions are not needed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Catalog, [Parameter(Mandatory = $true)][psobject]$Source, [string[]]$IncludeType = @(), [string[]]$IncludeKey = @())
    $IncludeType = @($IncludeType | Where-Object { $_ }); $IncludeKey = @($IncludeKey | Where-Object { $_ })
    $selected = @($Source.Items | Where-Object { ($IncludeKey.Count -eq 0 -or $_.Key -in $IncludeKey) -and ($IncludeType.Count -eq 0 -or $_.TypeKey -in $IncludeType) })
    $kinds = @($selected | ForEach-Object { @($_.Envelope.ibr.references) } | Where-Object { $null -ne $_ } | ForEach-Object kind)
    $keys = @($selected | ForEach-Object { [string]$_.TypeKey })
    return @($Catalog.types | Where-Object { $_.key -in $keys -or $_.referenceKind -in $kinds })
}

function Get-IbrLiveWriteType {
    <#
    .SYNOPSIS
        Catalog types a live restore may write: only the types of the source objects that
        -IncludeType and -IncludeKey select (the same rule as the restore plan). Referenced types
        (scope tags, filters, groups) are read, never written, unless they are selected.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][psobject]$Source,
        [string[]]$IncludeType = @(),
        [string[]]$IncludeKey = @()
    )
    $IncludeType = @($IncludeType | Where-Object { $_ }); $IncludeKey = @($IncludeKey | Where-Object { $_ })
    $selected = @($Source.Items | Where-Object { ($IncludeKey.Count -eq 0 -or $_.Key -in $IncludeKey) -and ($IncludeType.Count -eq 0 -or $_.TypeKey -in $IncludeType) })
    $keys = @($selected | ForEach-Object { [string]$_.TypeKey })
    return @($Catalog.types | Where-Object { $_.key -in $keys })
}
function Get-IbrLiveScope {
    <#
    .SYNOPSIS
        Scopes of a live scenario: read permissions of the types involved, Group.Read.All,
        DeviceManagementRBAC.Read.All when prerequisites are checked, write permissions with -Write.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][object[]]$ReadType, [object[]]$WriteType = @(), [switch]$Prerequisites)
    # A dry run passes no write type: $null or an empty array must not ask for write permissions.
    $WriteType = @($WriteType | Where-Object { $null -ne $_ })
    $scopes = @(@(Get-IbrRequiredReadPermission -Types $ReadType) + @('Group.Read.All') + $(if ($Prerequisites) { @('DeviceManagementRBAC.Read.All', 'DeviceManagementConfiguration.Read.All') } else { @() }))
    if (@($WriteType).Count -gt 0) { $scopes += @(Get-IbrRequiredWritePermission -Types $WriteType) }
    return @($scopes | Where-Object { $_ } | Select-Object -Unique)
}

function Save-IbrLiveSummary {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory = $true)][psobject]$Run, [Parameter(Mandatory = $true)][Collections.IDictionary]$Summary, [object[]]$Request = @())
    $list = @($Request | Where-Object { $null -ne $_ })
    $Summary['requests'] = [ordered]@{ total = $list.Count; get = @($list | Where-Object { $_.method -eq 'GET' }).Count; other = @($list | Where-Object { $_.method -ne 'GET' }).Count; list = @($list | ForEach-Object { '{0} {1}{2} -> {3}{4}' -f $_.method, $_.path, $_.query, $_.outcome, $(if ($_.PSObject.Properties['diagnostic'] -and [string]$_.diagnostic) { ' (' + $_.diagnostic + ')' } else { '' }) }) }
    foreach ($request in $list) { Write-IbrLog ('Graph request: {0} {1}{2} -> {3}{4}' -f $request.method, $request.path, $request.query, $request.outcome, $(if ($request.PSObject.Properties['diagnostic'] -and [string]$request.diagnostic) { ' (' + $request.diagnostic + ')' } else { '' })) }
    Write-IbrLog ('Graph requests: {0} in all, {1} GET, {2} other. Status: {3}' -f $Summary.requests.total, $Summary.requests.get, $Summary.requests.other, $Summary.status) -Level $(if ($Summary.status -in @('Passed', 'DryRunPassed')) { 'INFO' } else { 'ERROR' })
    if ($PSCmdlet.ShouldProcess($Run.SummaryFile, 'Write the scenario summary')) { Save-IbrJsonFile -Path $Run.SummaryFile -InputObject ([pscustomobject]$Summary) -Confirm:$false }
}

function Add-IbrLiveProblem {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][Collections.IDictionary]$Summary, [AllowEmptyCollection()][string[]]$Problem = @())
    foreach ($text in @($Problem | Where-Object { $_ })) { $Summary.problems.Add($text); Write-IbrLog ('Check failed: ' + $text) -Level ERROR }
}

function Invoke-IbrLiveRestoreScenario {
    <#
    .SYNOPSIS
        Guarded restore scenario on the connected Test tenant: dry run and expectations, then with
        -Execute the planned writes only, engine validation, sent-write check, idempotence and
        prerequisites. Status: DryRunPassed, Passed, Failed (a check after the writes) or Stopped.
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory = $true)][psobject]$Run,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][psobject]$Source,
        [Parameter(Mandatory = $true)][string]$TargetTenantId,
        [Parameter(Mandatory = $true)][string]$RunRoot,
        [ValidateSet('MissingOnly', 'MissingAndUpdate', 'Copy', 'AssignmentsOnly')][string]$Mode = 'MissingOnly',
        [ValidateSet('Merge', 'Replace')][string]$AssignmentMode = 'Merge',
        [string[]]$IncludeType = @(),
        [string[]]$IncludeKey = @(),
        [AllowNull()][psobject]$MappingDocument,
        [string]$CopySuffix = ' (restored)',
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$ExpectedAction,
        [AllowEmptyCollection()][string[]]$ExpectedBlocked = @(),
        [AllowEmptyCollection()][string[]]$ExpectedWrite = @(),
        [int]$MaxWrites = -1,
        [string]$PrerequisiteInventory = '',
        [switch]$Execute,
        [switch]$AcceptPartial,
        [switch]$SkipIdempotence,
        [ValidateRange(1, 10)][int]$IdempotenceAttempts = 4,
        [ValidateRange(0, 60)][int]$IdempotenceDelaySeconds = 5,
        # Interrupted run (criterion F5): writes of the plan that must not be sent. The first one is
        # the creation POST where the engine write policy stops the run (refused before it is sent,
        # every later write refused too); ExpectedWrite lists the writes sent before it.
        [AllowEmptyCollection()][string[]]$ExpectedNotSent = @(),
        # Resume (criterion F5): run folder of an interrupted restore of the same backup, continued
        # with its saved plan; ExpectedWrite lists only the writes that run did not send.
        [string]$ResumeRunFolder = '',
        # Win32 apps created with their package, from the library of Set-IbrLivePackageLibrary. With a
        # content commit as first ExpectedNotSent, the run is stopped after the first block of the upload.
        [switch]$Packages
    )
    if ($Packages -and $null -eq $script:IbrLivePackageLibrary) { throw 'A restore with the packages needs the package library (Set-IbrLivePackageLibrary).' }
    if ($MaxWrites -lt 0) { $MaxWrites = @($ExpectedWrite).Count }
    $interrupt = @($ExpectedNotSent | Where-Object { $_ }).Count -gt 0
    if ($interrupt -and $ResumeRunFolder) { throw 'A restore is either interrupted (ExpectedNotSent) or a resume (ResumeRunFolder), not both.' }
    if ($interrupt -and $Mode -ne 'MissingOnly') { throw 'An interrupted restore runs in MissingOnly mode.' }
    if ($interrupt -and -not ([string]@($ExpectedNotSent)[0]).StartsWith('POST ', [StringComparison]::Ordinal)) { throw 'The first write of ExpectedNotSent must be the creation POST where the run is interrupted.' }
    $contentStop = $interrupt -and [string]@($ExpectedNotSent)[0] -match '/contentVersions/[^/]+/files/[^/]+/commit$'
    if ($contentStop -and -not $Packages) { throw 'An interruption during the upload of a package needs -Packages.' }
    if ($Packages) { Write-IbrLog ('Packages: {0} Windows app(s) of the backup with a saved package' -f (Enable-IbrPackageRestore -Source $Source -StoreRoot $script:IbrLivePackageLibrary.StoreRoot -Protection $script:IbrLivePackageLibrary.Protection)) }
    if ($ResumeRunFolder) {
        $folderProblem = Test-IbrLiveRunFolder -RunFolder $ResumeRunFolder -TargetTenantId $TargetTenantId
        if ($folderProblem) { throw ('Resume refused: ' + $folderProblem) }
    }
    if ($Execute -and @($ExpectedWrite).Count -eq 0) { throw '-Execute needs at least one expected write: a scenario without write is a dry run.' }
    $summary = [ordered]@{
        tool = 'LiveRestore'; scenario = $Run.Scenario; targetTenantId = $TargetTenantId; execute = [bool]$Execute; backupPath = [string]$Source.Path; mode = $Mode; assignmentMode = $AssignmentMode
        expectedAction = @($ExpectedAction); expectedWrite = @($ExpectedWrite); expectedNotSent = @($ExpectedNotSent); resumeRunFolder = $ResumeRunFolder; maxWrites = $MaxWrites; folder = $Run.Folder; status = ''
        prerequisites = [ordered]@{ before = @(); after = @() }; dryRun = $null; write = $null; idempotence = $null; problems = [Collections.Generic.List[string]]::new()
    }
    $guard = Start-IbrLiveGuard -MaxWrites $MaxWrites -Confirm:$false -WhatIf:$false
    try {
        if ($PrerequisiteInventory) {
            $summary.prerequisites.before = @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $PrerequisiteInventory -TenantId $TargetTenantId)
            Add-IbrLiveStep -Run $Run -Step 'PrerequisitesBefore' -Status Succeeded -Data @{ count = $summary.prerequisites.before.Count; notPresent = @($summary.prerequisites.before | Where-Object status -ne 'Present').Count }
            Add-IbrLiveProblem -Summary $summary -Problem @($summary.prerequisites.before | Where-Object status -ne 'Present' | ForEach-Object { 'prerequisite {0} is {1} before the scenario' -f $_.key, $_.status })
        }

        # ---- Dry run (GET only, same session as the writes).
        Add-IbrLiveStep -Run $Run -Step 'DryRun' -Status Started
        $inventoryTypes = Get-IbrLiveInventoryType -Catalog $Catalog -Source $Source -IncludeType $IncludeType -IncludeKey $IncludeKey
        $inventory = Get-IbrTargetInventory -Catalog $Catalog -Types $inventoryTypes
        if (@($inventory.Errors.Keys).Count -gt 0) { throw ('The target inventory failed: ' + (@($inventory.Errors.Keys | ForEach-Object { '{0}: {1}' -f $_, $inventory.Errors[$_] }) -join '; ')) }
        $map = New-IbrReferenceMap -Source $Source -Catalog $Catalog -Inventory $inventory -TargetTenantId $TargetTenantId -MappingFile $MappingDocument -RunRoot $RunRoot
        Export-IbrReferenceMap -Map $map -Path (Join-Path $Run.Folder 'mapping-dryrun.json') -Confirm:$false -WhatIf:$false
        $guard.Forbidden.Clear()
        foreach ($id in @(Get-IbrLiveSourceOnlyId -Source $Source -Map $map)) { $guard.Forbidden.Add($id) }
        $planArguments = @{ Source = $Source; Catalog = $Catalog; Map = $map; Mode = $Mode; AssignmentMode = $AssignmentMode; IncludeType = @($IncludeType); IncludeKey = @($IncludeKey); CopySuffix = $CopySuffix; TargetEnvironment = 'Test'; AllowUnvalidatedTypes = $true }
        $plan = New-IbrRestorePlan @planArguments
        $patterns = $null
        if ($Packages -and $ResumeRunFolder) {
            # The app exists since the interruption, without its content: the dry run of a resume is the one of the engine.
            $resume = Get-IbrResumePreview -Plan (Read-IbrJsonFile -Path (Join-Path $ResumeRunFolder 'plan.json')) -Source $Source -Catalog $Catalog -Map $map -RunFolder $ResumeRunFolder -TargetEnvironment Test
            $preview = @($resume.Items); $patterns = $resume.Writes
            $plan = [pscustomobject]@{ items = @($preview | ForEach-Object { [pscustomobject]@{ key = $_.key; action = $_.action; typeKey = $_.typeKey; displayName = $_.displayName; targetId = $_.targetId; assign = (@($_.assignmentsAdded).Count -gt 0); reasons = @($_.message) } }) }
        }
        else { $preview = @(Get-IbrPlanChangePreview -Plan $plan -Source $Source -Map $map) }
        $definitions = @(Test-IbrSettingDefinitionAvailability -Plan $plan -Source $Source)
        $summary.dryRun = [ordered]@{
            plan = @(@($plan.items) | ForEach-Object { [ordered]@{ action = $_.action; typeKey = $_.typeKey; displayName = $_.displayName; targetId = $_.targetId; assign = [bool]$_.assign } })
            preview = @($preview | ForEach-Object { [ordered]@{ action = $_.action; typeKey = $_.typeKey; displayName = $_.displayName; status = $_.status; objectChanges = @($_.objectChanges); assignmentsAdded = @($_.assignmentsAdded); assignmentsChanged = @($_.assignmentsChanged); assignmentsRemoved = @($_.assignmentsRemoved); assignmentsKept = @($_.assignmentsKept); writes = @($_.writes); limitations = @($_.limitations) } })
            settingDefinitions = @($definitions | ForEach-Object { [ordered]@{ definitionId = $_.definitionId; status = $_.status; instanceType = $_.instanceType; definitionType = $_.definitionType; message = $_.message } })
        }
        foreach ($item in $summary.dryRun.preview) { Write-IbrLog ('Change preview {0} {1} "{2}": {3}; writes: {4}' -f $item.action, $item.typeKey, $item.displayName, $item.status, $(if (@($item.writes).Count) { @($item.writes) -join ' ; ' } else { 'none' })) }
        $problems = @(Test-IbrLivePlanExpectation -Plan $plan -Preview $preview -ExpectedAction $ExpectedAction -ExpectedWrite (@($ExpectedWrite) + @($ExpectedNotSent | Where-Object { $_ })) -MaxWrites ($MaxWrites + @($ExpectedNotSent | Where-Object { $_ }).Count) -ExpectedBlocked $ExpectedBlocked)
        $problems += @($definitions | Where-Object status -ne 'Recognized' | ForEach-Object { 'setting definition {0} is {1}{2}' -f $_.definitionId, $_.status, $(if ($_.message) { ': ' + $_.message } else { '' }) })
        if (@(Get-IbrGraphRequestJournal | Where-Object method -ne 'GET').Count -gt 0) { $problems += 'a write was attempted during the dry run' }
        Add-IbrLiveProblem -Summary $summary -Problem $problems
        if ($summary.problems.Count -gt 0) { Add-IbrLiveStep -Run $Run -Step 'DryRun' -Status Failed -Message 'the dry run does not match the expectations: nothing was written'; $summary.status = 'Stopped'; return }
        Add-IbrLiveStep -Run $Run -Step 'DryRun' -Status Succeeded -Data @{ planItems = @($plan.items).Count; previewedWrites = @($ExpectedWrite).Count }
        if (-not $Execute) { $summary.status = 'DryRunPassed'; Write-IbrLog 'Dry run only (no -Execute): nothing was written.'; return }
        if (-not $PSCmdlet.ShouldProcess($TargetTenantId, ('Send the {0} planned write(s)' -f @($ExpectedWrite).Count))) { $summary.status = 'DryRunPassed'; return }

        # ---- Planned writes only.
        Add-IbrLiveStep -Run $Run -Step 'Write' -Status Started -Data @{ maxWrites = $MaxWrites }
        if ($null -eq $patterns) { $patterns = Get-IbrPlanWritePattern -Plan $plan -Source $Source -Preview $preview }
        $allowed = @($patterns.Allowed); $createPattern = [ordered]@{}
        foreach ($key in @($patterns.Create.Keys)) { $createPattern[$key] = $patterns.Create[$key] }
        if ($interrupt -and -not $contentStop) {
            # The engine write policy refuses this creation before it is sent (NotSent): a known result, never an unknown one.
            $stopPattern = '^POST ' + [regex]::Escape(([string]@($ExpectedNotSent)[0]).Substring(5)) + '$'
            if ($stopPattern -cnotin $allowed) { throw ('The interruption write {0} is not a creation POST of the plan: nothing was written.' -f @($ExpectedNotSent)[0]) }
            $allowed = @($allowed | Where-Object { $_ -cne $stopPattern })
            $createPattern.Remove($stopPattern)
            if ($allowed.Count -eq 0) { throw 'The interruption leaves no write to send: nothing was written.' }
        }
        # A resume runs the plan saved in the interrupted run folder (same items, same order); the
        # writes allowed are those of the new dry run, so a write already done is refused, never sent again.
        $runPlan = if ($ResumeRunFolder) { Read-IbrJsonFile -Path (Join-Path $ResumeRunFolder 'plan.json') } else { $plan }
        Open-IbrLiveWrite -Guard $guard -AllowedPattern $allowed -CreatePattern $createPattern -Confirm:$false
        $restore = $null; $policy = $null
        try {
            $runArguments = @{}
            if ($contentStop) { $runArguments.PackageProgress = { throw 'live validation: planned stop during the upload of the package' } }
            $restore = Invoke-IbrRestorePlan -Plan $runPlan -Source $Source -Catalog $Catalog -Map $map -RunRoot $RunRoot -ResumeRunFolder $ResumeRunFolder @runArguments -Confirm:$false
            $policy = Get-IbrGraphWritePolicyState
        }
        finally { Close-IbrLiveWrite -Guard $guard }
        # Interrupted run: the creation refused by the engine write policy was never sent (request journal outcome Refused).
        $sent = Test-IbrLiveSentWrite -Request @(Get-IbrGraphRequestJournal | Where-Object { -not ($interrupt -and [string]$_.method -ne 'GET' -and [string]$_.outcome -eq 'Refused') }) -ExpectedWrite $ExpectedWrite -MaxWrites $MaxWrites
        $items = @($restore.Items)
        $summary.write = [ordered]@{
            runFolder = $restore.RunFolder; status = $restore.Status; sent = @($sent.Sent); underCreatedObjects = @($sent.Extra); guardRefused = @($guard.Refused)
            bodyCheck = [ordered]@{ sourceIdsForbidden = $guard.Forbidden.Count; writesChecked = $guard.BodiesChecked; refused = @($guard.Refused | Where-Object { $_ }).Count }
            policyTripped = [bool]($null -ne $policy -and $policy.Tripped); policyRefused = @($(if ($null -ne $policy) { $policy.Refused }))
            items = @($items | ForEach-Object { [ordered]@{ typeKey = $_.typeKey; displayName = $_.displayName; action = $_.action; status = $_.status; targetId = $_.targetId; operations = @($_.operations); validation = $(if ($_.validation) { [string]$_.validation.status } else { '' }); differences = @($(if ($_.validation) { @($_.validation.undocumented) + @($_.validation.documented) })) } })
        }
        $problems = @($sent.Problems)
        $journal = @(Read-IbrRestoreJournal -RunFolder $restore.RunFolder)
        $unknown = @($journal | Where-Object { $_.PSObject.Properties['createResult'] -and [string]$_.createResult -eq 'Unknown' })
        if ($unknown.Count -gt 0) { $problems += ('the journal records {0} creation(s) with an unknown result' -f $unknown.Count) }
        $created = @($journal | Where-Object { [string]$_.operation -eq 'CREATE' -and [string]$_.status -eq 'Succeeded' } | Group-Object { [string]$_.itemKey } | Where-Object Count -gt 1)
        if ($created.Count -gt 0) { $problems += ('the journal records a second creation of: ' + (@($created | ForEach-Object { $_.Name }) -join ', ')) }
        if ($interrupt) {
            $refused = @($(if ($null -ne $policy) { $policy.Refused }))
            $summary.write.interrupted = [ordered]@{ refused = $refused; failed = @($items | Where-Object status -ne 'Succeeded' | ForEach-Object { '{0} "{1}": {2}' -f $_.typeKey, $_.displayName, $_.status }) }
            if ($contentStop) { if ($summary.write.policyTripped -or $sent.Extra.Count -gt 0 -or @($items | Where-Object { [string]$_.error -like '*planned stop during the upload*' }).Count -ne 1) { $problems += 'the run was not stopped during the upload of one package' } }
            elseif (-not $summary.write.policyTripped -or $refused.Count -eq 0 -or -not ([string]$refused[0]).StartsWith([string]@($ExpectedNotSent)[0], [StringComparison]::Ordinal)) { $problems += ('the run was not interrupted at {0} (write policy refused: {1})' -f @($ExpectedNotSent)[0], $(if ($refused.Count) { $refused -join ' ; ' } else { 'nothing' })) }
            if ([string]$restore.Status -ne 'CompletedWithErrors') { $problems += ('the interrupted run ended {0}, CompletedWithErrors expected' -f $restore.Status) }
        }
        elseif ($summary.write.policyTripped) { $problems += ('the write policy refused: ' + (@($policy.Refused) -join ' ; ')) }
        if ($guard.Refused.Count -gt 0) { $problems += ('the guard refused: ' + ($guard.Refused -join ' ; ')) }
        if ([string]$restore.Status -eq 'CompletedWithErrors' -and -not $interrupt) { $problems += 'the restore run completed with errors' }
        foreach ($item in $summary.write.items) {
            if ($interrupt -and $item.status -ne 'Succeeded') {
                # Interrupted part: a creation refused by the write policy (nothing sent) or not run after it.
                $source = @($items | Where-Object { $_.typeKey -eq $item.typeKey -and $_.displayName -eq $item.displayName }) | Select-Object -First 1
                if ($item.status -notin @('Failed', 'Skipped', 'NotRun') -or $item.action -ne 'Create' -or ($item.status -eq 'Failed' -and [string]$source.error -notmatch $(if ($contentStop) { 'planned stop during the upload' } else { 'write policy' }))) { $problems += ('{0} "{1}": {2} in the interrupted part, a creation refused by the write policy expected ({3})' -f $item.typeKey, $item.displayName, $item.status, [string]$source.error) }
                continue
            }
            if ($item.status -eq 'Failed') { $problems += ('{0} "{1}" failed' -f $item.typeKey, $item.displayName) }
            elseif ($item.action -in $script:IbrLiveWriteActions -and $item.validation -ne 'Verified' -and -not ($AcceptPartial -and $item.validation -eq 'Partial')) { $problems += ('{0} "{1}": post-restore validation {2}' -f $item.typeKey, $item.displayName, $(if ($item.validation) { $item.validation } else { 'missing' })) }
        }
        Add-IbrLiveProblem -Summary $summary -Problem $problems
        Add-IbrLiveStep -Run $Run -Step 'Write' -Status $(if ($problems.Count) { 'Failed' } else { 'Succeeded' }) -Data @{ runFolder = $restore.RunFolder; sent = @($sent.Sent).Count }

        # ---- Idempotence: the same restore again must find nothing to write.
        if ($interrupt) { Add-IbrLiveStep -Run $Run -Step 'Idempotence' -Status Skipped -Message 'interrupted run: the resume step checks it' }
        elseif ($SkipIdempotence -or $Mode -eq 'Copy') { Add-IbrLiveStep -Run $Run -Step 'Idempotence' -Status Skipped -Message $(if ($Mode -eq 'Copy') { 'Copy creates new objects each time' } else { '-SkipIdempotence' }) }
        elseif ($problems.Count -eq 0) {
            Add-IbrLiveStep -Run $Run -Step 'Idempotence' -Status Started
            # Intune lists can lag a few seconds behind a creation that the item read already
            # verified: the check reads the target again (GET only) while the only change left is
            # the creation of an object this run created; anything else fails at once.
            $createdNames = @($summary.write.items | Where-Object { $_.action -eq 'Create' -and $_.status -eq 'Succeeded' } | ForEach-Object { '{0}|{1}' -f $_.typeKey, $_.displayName })
            for ($attempt = 1; ; $attempt++) {
                $inventory = Get-IbrTargetInventory -Catalog $Catalog -Types $inventoryTypes
                if (@($inventory.Errors.Keys).Count -gt 0) { throw ('The target inventory failed during the idempotence check (a Graph error, not a list lag: no new read, no write): ' + (@($inventory.Errors.Keys | ForEach-Object { '{0}: {1}' -f $_, $inventory.Errors[$_] }) -join '; ')) }
                $map = New-IbrReferenceMap -Source $Source -Catalog $Catalog -Inventory $inventory -TargetTenantId $TargetTenantId -MappingFile $MappingDocument -RunRoot $RunRoot
                $planArguments.Map = $map
                $again = New-IbrRestorePlan @planArguments
                $againPreview = @(Get-IbrPlanChangePreview -Plan $again -Source $Source -Map $map)
                $writesNeeded = @($againPreview | ForEach-Object { @($_.writes) }).Count
                # A plan item blocked again (for example two target objects with the same name) is not idempotent either.
                $blockedAgain = @(@($again.items) | Where-Object { $_.action -eq 'Blocked' })
                $idempotent = $writesNeeded -eq 0 -and $blockedAgain.Count -eq 0 -and @($againPreview | Where-Object status -ne 'NoChange').Count -eq 0
                $pending = @($againPreview | Where-Object status -ne 'NoChange')
                $listLag = $blockedAgain.Count -eq 0 -and $pending.Count -gt 0 -and @($pending | Where-Object { $_.action -ne 'Create' -or ('{0}|{1}' -f $_.typeKey, $_.displayName) -notin $createdNames }).Count -eq 0
                if ($idempotent -or -not $listLag -or $attempt -ge $IdempotenceAttempts) { break }
                Write-IbrLog ('Idempotence check {0}/{1}: the object(s) created by this run are not in the target list yet ({2}); read again in {3} s (GET only).' -f $attempt, $IdempotenceAttempts, (@($pending | ForEach-Object { $_.displayName }) -join ', '), $IdempotenceDelaySeconds) -Level WARN
                if ($IdempotenceDelaySeconds -gt 0) { Start-Sleep -Seconds $IdempotenceDelaySeconds }
            }
            $summary.idempotence = [ordered]@{ result = $(if ($idempotent) { 'NoChange' } else { 'NotIdempotent' }); attempts = $attempt; writesNeeded = $writesNeeded; preview = @($againPreview | ForEach-Object { '{0} {1} "{2}": {3}' -f $_.action, $_.typeKey, $_.displayName, $_.status }) }
            if (-not $idempotent) { Add-IbrLiveProblem -Summary $summary -Problem @($(if ($blockedAgain.Count -gt 0) { 'the same restore again is blocked: ' + (@($blockedAgain | ForEach-Object { '{0} "{1}": {2}' -f $_.typeKey, $_.displayName, (@($_.reasons) -join ', ') }) -join '; ') } else { 'the same restore again still needs {0} write(s)' -f $writesNeeded })) }
            Add-IbrLiveStep -Run $Run -Step 'Idempotence' -Status $(if ($idempotent) { 'Succeeded' } else { 'Failed' }) -Data @{ writesNeeded = $writesNeeded }
        }
        $summary.status = if ($summary.problems.Count -gt 0) { 'Failed' } else { 'Passed' }
    }
    catch {
        Add-IbrLiveProblem -Summary $summary -Problem @($_.Exception.Message)
        $summary.status = 'Stopped'
    }
    finally {
        if ($PrerequisiteInventory -and @($summary.prerequisites.before).Count -gt 0) {
            try {
                $summary.prerequisites.after = @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $PrerequisiteInventory -TenantId $TargetTenantId)
                $changes = @(Compare-IbrLivePrerequisiteFingerprint -Before $summary.prerequisites.before -After $summary.prerequisites.after)
                Add-IbrLiveProblem -Summary $summary -Problem $changes
                Add-IbrLiveStep -Run $Run -Step 'PrerequisitesAfter' -Status $(if ($changes.Count) { 'Failed' } else { 'Succeeded' }) -Data @{ changed = $changes.Count }
                if ($changes.Count -gt 0 -and $summary.status -in @('Passed', 'DryRunPassed')) { $summary.status = 'Failed' }
            }
            catch { Add-IbrLiveProblem -Summary $summary -Problem @('prerequisites could not be read again: ' + $_.Exception.Message); if ($summary.status -in @('Passed', 'DryRunPassed')) { $summary.status = 'Failed' } }
        }
        $requests = @(Stop-IbrLiveGuard -Guard $guard -Confirm:$false -WhatIf:$false)
        Save-IbrLiveSummary -Run $Run -Summary $summary -Request $requests -Confirm:$false -WhatIf:$false
        # Emitted here, after the prerequisites and the requests are in the summary (a return in try would come first).
        [pscustomobject]$summary
    }
}

function Test-IbrLiveRunFolder {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$RunFolder, [Parameter(Mandatory = $true)][string]$TargetTenantId)
    foreach ($file in @('journal.jsonl', 'plan.json')) { if (-not (Test-Path -LiteralPath (Join-Path $RunFolder $file) -PathType Leaf)) { return ('{0} is missing in the run folder.' -f $file) } }
    $plan = Read-IbrJsonFile -Path (Join-Path $RunFolder 'plan.json')
    if ([string]$plan.targetTenantId -ne $TargetTenantId) { return ('The run folder belongs to tenant {0}, not to {1}.' -f $plan.targetTenantId, $TargetTenantId) }
    return ''
}

function Get-IbrLiveFileContent {
    [CmdletBinding()]
    [OutputType([byte[]])]
    param([Parameter(Mandatory = $true)][string]$Path)
    return , [IO.File]::ReadAllBytes($Path)
}

function Test-IbrLiveBytePrefix {
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][byte[]]$Before, [Parameter(Mandatory = $true)][byte[]]$After)
    if ($After.Length -lt $Before.Length) { return $false }
    for ($i = 0; $i -lt $Before.Length; $i++) { if ($After[$i] -ne $Before[$i]) { return $false } }
    return $true
}

function Invoke-IbrLiveRollbackScenario {
    <#
    .SYNOPSIS
        Guarded rollback scenario of a restore run on the connected Test tenant: rollback preview and
        expectations, then with -Execute the previewed writes only, journal check (operation and
        verification recorded apart, existing entries unchanged), independent check of the tenant
        and prerequisites. Status: DryRunPassed, Passed, Failed or Stopped.
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory = $true)][psobject]$Run,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][string]$RunFolder,
        [Parameter(Mandatory = $true)][string]$TargetTenantId,
        [int[]]$Seq = @(),
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$ExpectedOperation,
        [AllowEmptyCollection()][string[]]$ExpectedWrite = @(),
        [int]$MaxWrites = -1,
        [string]$ExpectedJournalSha256 = '',
        [string]$PrerequisiteInventory = '',
        [switch]$Execute,
        [ValidateRange(1, 20)][int]$VerifyAttempts = 5,
        [ValidateRange(0, 60)][int]$VerifyDelaySeconds = 3
    )
    if ($MaxWrites -lt 0) { $MaxWrites = @($ExpectedWrite).Count }
    if ($Execute -and @($ExpectedWrite).Count -eq 0) { throw '-Execute needs at least one expected write: a rollback without write is a dry run.' }
    $summary = [ordered]@{
        tool = 'LiveRollback'; scenario = $Run.Scenario; targetTenantId = $TargetTenantId; execute = [bool]$Execute; runFolder = $RunFolder; seq = @($Seq)
        expectedOperation = @($ExpectedOperation); expectedWrite = @($ExpectedWrite); maxWrites = $MaxWrites; folder = $Run.Folder; status = ''
        journal = [ordered]@{ sha256Before = ''; sha256After = ''; entriesBefore = 0; entriesAfter = 0; prefixUnchanged = $null }
        prerequisites = [ordered]@{ before = @(); after = @() }; dryRun = $null; rollback = $null; journalStates = @(); liveCheck = @(); problems = [Collections.Generic.List[string]]::new()
    }
    $guard = $null
    try {
        $refused = Test-IbrLiveRunFolder -RunFolder $RunFolder -TargetTenantId $TargetTenantId
        if ($refused) { throw $refused }
        $journalPath = Join-Path $RunFolder 'journal.jsonl'
        $bytesBefore = Get-IbrLiveFileContent -Path $journalPath
        $summary.journal.sha256Before = (Get-FileHash -LiteralPath $journalPath -Algorithm SHA256).Hash
        $summary.journal.entriesBefore = @(Read-IbrRestoreJournal -RunFolder $RunFolder).Count
        if ($ExpectedJournalSha256 -and $summary.journal.sha256Before -ne $ExpectedJournalSha256) { throw ('The journal changed: SHA-256 {0}, expected {1}.' -f $summary.journal.sha256Before, $ExpectedJournalSha256) }
        $guard = Start-IbrLiveGuard -MaxWrites $MaxWrites -Confirm:$false -WhatIf:$false
        foreach ($id in @(Get-IbrLiveRunSourceOnlyId -RunFolder $RunFolder)) { $guard.Forbidden.Add($id) }
        if ($PrerequisiteInventory) {
            $summary.prerequisites.before = @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $PrerequisiteInventory -TenantId $TargetTenantId)
            Add-IbrLiveStep -Run $Run -Step 'PrerequisitesBefore' -Status Succeeded -Data @{ count = $summary.prerequisites.before.Count }
            Add-IbrLiveProblem -Summary $summary -Problem @($summary.prerequisites.before | Where-Object status -ne 'Present' | ForEach-Object { 'prerequisite {0} is {1} before the scenario' -f $_.key, $_.status })
        }

        Add-IbrLiveStep -Run $Run -Step 'DryRun' -Status Started
        $preview = @(Get-IbrRollbackPreview -RunFolder $RunFolder -Catalog $Catalog -Seq $Seq)
        $summary.dryRun = @($preview | ForEach-Object { [ordered]@{ seq = $_.seq; operation = $_.operation; typeKey = $_.typeKey; displayName = $_.displayName; targetId = $_.targetId; status = $_.status; changes = @($_.changes); writes = @($_.writes); message = $_.message } })
        foreach ($item in $summary.dryRun) { Write-IbrLog ('Rollback preview seq {0} {1} {2} "{3}": {4}; writes: {5}' -f $item.seq, $item.operation, $item.typeKey, $item.displayName, $item.status, $(if (@($item.writes).Count) { @($item.writes) -join ' ; ' } else { 'none' })) }
        $problems = @(Test-IbrLiveRollbackExpectation -Preview $preview -ExpectedOperation $ExpectedOperation -ExpectedWrite $ExpectedWrite -MaxWrites $MaxWrites)
        if (@(Get-IbrGraphRequestJournal | Where-Object method -ne 'GET').Count -gt 0) { $problems += 'a write was attempted during the dry run' }
        Add-IbrLiveProblem -Summary $summary -Problem $problems
        if ($summary.problems.Count -gt 0) { Add-IbrLiveStep -Run $Run -Step 'DryRun' -Status Failed -Message 'the rollback preview does not match the expectations: nothing was written'; $summary.status = 'Stopped'; return }
        Add-IbrLiveStep -Run $Run -Step 'DryRun' -Status Succeeded -Data @{ toUndo = @($preview | Where-Object status -eq 'WillWrite').Count }
        if (-not $Execute) { $summary.status = 'DryRunPassed'; Write-IbrLog 'Dry run only (no -Execute): nothing was written. AlreadyRolledBack in a preview is read from the journal, not from the tenant.'; return }
        if (-not $PSCmdlet.ShouldProcess($TargetTenantId, ('Send the {0} rollback write(s)' -f @($ExpectedWrite).Count))) { $summary.status = 'DryRunPassed'; return }

        Add-IbrLiveStep -Run $Run -Step 'Rollback' -Status Started -Data @{ maxWrites = $MaxWrites }
        $undone = @($preview | Where-Object status -eq 'WillWrite' | ForEach-Object { [int]$_.seq })
        Open-IbrLiveWrite -Guard $guard -AllowedPattern @(Get-IbrRollbackWritePattern -Preview $preview) -Confirm:$false
        $rollback = $null; $policy = $null
        try {
            $rollback = Invoke-IbrRestoreRollback -RunFolder $RunFolder -Catalog $Catalog -Seq $undone -VerifyAttempts $VerifyAttempts -VerifyDelaySeconds $VerifyDelaySeconds -Confirm:$false
            $policy = Get-IbrGraphWritePolicyState
        }
        finally { Close-IbrLiveWrite -Guard $guard }
        $sent = Test-IbrLiveSentWrite -Request @(Get-IbrGraphRequestJournal) -ExpectedWrite $ExpectedWrite -MaxWrites $MaxWrites
        $summary.rollback = [ordered]@{
            status = $rollback.Status; sent = @($sent.Sent); guardRefused = @($guard.Refused); policyTripped = [bool]($null -ne $policy -and $policy.Tripped)
            bodyCheck = [ordered]@{ sourceIdsForbidden = $guard.Forbidden.Count; writesChecked = $guard.BodiesChecked; refused = @($guard.Refused | Where-Object { $_ }).Count }
            items = @($rollback.Items | ForEach-Object { [ordered]@{ seq = $_.seq; operation = $_.operation; typeKey = $_.typeKey; displayName = $_.displayName; status = $_.status; verification = $_.verification; details = @($_.verificationDetails); message = $_.message } })
        }
        $problems = @($sent.Problems) + @($sent.Extra | ForEach-Object { 'write not in the rollback preview: ' + $_ })
        if ($summary.rollback.policyTripped) { $problems += ('the write policy refused: ' + (@($policy.Refused) -join ' ; ')) }
        if ($guard.Refused.Count -gt 0) { $problems += ('the guard refused: ' + ($guard.Refused -join ' ; ')) }
        foreach ($item in $summary.rollback.items | Where-Object { [int]$_.seq -in $undone }) {
            if ($item.status -ne 'RolledBack') { $problems += ('seq {0} {1}: rollback {2} {3}' -f $item.seq, $item.operation, $item.status, $item.message) }
            elseif ($item.verification -ne 'Verified') { $problems += ('seq {0} {1}: verification after rollback {2} {3}' -f $item.seq, $item.operation, $item.verification, (@($item.details) -join '; ')) }
        }
        Add-IbrLiveProblem -Summary $summary -Problem $problems
        Add-IbrLiveStep -Run $Run -Step 'Rollback' -Status $(if ($problems.Count) { 'Failed' } else { 'Succeeded' }) -Data @{ undone = $undone.Count; sent = @($sent.Sent).Count }

        # ---- Journal: operation and verification recorded apart, existing entries unchanged.
        $bytesAfter = Get-IbrLiveFileContent -Path $journalPath
        $summary.journal.sha256After = (Get-FileHash -LiteralPath $journalPath -Algorithm SHA256).Hash
        $summary.journal.entriesAfter = @(Read-IbrRestoreJournal -RunFolder $RunFolder).Count
        $summary.journal.prefixUnchanged = Test-IbrLiveBytePrefix -Before $bytesBefore -After $bytesAfter
        $states = @(Get-IbrRollbackVerificationState -RunFolder $RunFolder | Where-Object { [int]$_.refSeq -in $undone })
        $summary.journalStates = @($states | ForEach-Object { [ordered]@{ refSeq = $_.refSeq; operation = $_.operation; rollback = $_.rollback; verification = $_.verification; failedVerifications = @($_.failedVerifications) } })
        $problems = @()
        if (-not $summary.journal.prefixUnchanged) { $problems += 'the existing journal entries changed' }
        foreach ($state in $states) { if ($state.rollback -ne 'Succeeded' -or $state.verification -ne 'Verified') { $problems += ('journal of seq {0}: rollback {1}, verification {2}' -f $state.refSeq, $state.rollback, $state.verification) } }
        if ($states.Count -ne $undone.Count) { $problems += ('{0} operation(s) undone, {1} recorded in the journal' -f $undone.Count, $states.Count) }

        # ---- State of the tenant, read again (the proof; a journal status is not).
        $live = @(Test-IbrLiveRollbackResult -RunFolder $RunFolder -Catalog $Catalog -RefSeq $undone)
        $summary.liveCheck = @($live | ForEach-Object { [ordered]@{ refSeq = $_.refSeq; operation = $_.operation; typeKey = $_.typeKey; targetId = $_.targetId; live = $_.live; details = @($_.details) } })
        foreach ($row in $live) { Write-IbrLog ('Tenant check of seq {0} {1} {2}: {3} {4}' -f $row.refSeq, $row.operation, $row.targetId, $row.live, (@($row.details) -join '; ')) -Level $(if ($row.live -eq 'Verified') { 'INFO' } else { 'ERROR' }) }
        $problems += @($live | Where-Object live -ne 'Verified' | ForEach-Object { 'tenant check of seq {0} {1}: {2} {3}' -f $_.refSeq, $_.operation, $_.live, (@($_.details) -join '; ') })
        if ($live.Count -ne $undone.Count) { $problems += ('{0} operation(s) undone, {1} checked in the tenant' -f $undone.Count, $live.Count) }
        Add-IbrLiveProblem -Summary $summary -Problem $problems
        Add-IbrLiveStep -Run $Run -Step 'Verification' -Status $(if ($problems.Count) { 'Failed' } else { 'Succeeded' }) -Data @{ checked = $live.Count }
        $summary.status = if ($summary.problems.Count -gt 0) { 'Failed' } else { 'Passed' }
    }
    catch {
        Add-IbrLiveProblem -Summary $summary -Problem @($_.Exception.Message)
        $summary.status = 'Stopped'
    }
    finally {
        if ($null -ne $guard -and $PrerequisiteInventory -and @($summary.prerequisites.before).Count -gt 0) {
            try {
                $summary.prerequisites.after = @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $PrerequisiteInventory -TenantId $TargetTenantId)
                $changes = @(Compare-IbrLivePrerequisiteFingerprint -Before $summary.prerequisites.before -After $summary.prerequisites.after)
                Add-IbrLiveProblem -Summary $summary -Problem $changes
                Add-IbrLiveStep -Run $Run -Step 'PrerequisitesAfter' -Status $(if ($changes.Count) { 'Failed' } else { 'Succeeded' }) -Data @{ changed = $changes.Count }
                if ($changes.Count -gt 0 -and $summary.status -in @('Passed', 'DryRunPassed')) { $summary.status = 'Failed' }
            }
            catch { Add-IbrLiveProblem -Summary $summary -Problem @('prerequisites could not be read again: ' + $_.Exception.Message); if ($summary.status -in @('Passed', 'DryRunPassed')) { $summary.status = 'Failed' } }
        }
        $requests = @(if ($null -ne $guard) { Stop-IbrLiveGuard -Guard $guard -Confirm:$false -WhatIf:$false })
        Save-IbrLiveSummary -Run $Run -Summary $summary -Request $requests -Confirm:$false -WhatIf:$false
        # Emitted here, after the prerequisites and the requests are in the summary (a return in try would come first).
        [pscustomobject]$summary
    }
}

function Invoke-IbrLiveVerifyScenario {
    <#
    .SYNOPSIS
        Read-only check of the rollbacks of a run (GET only, no write possible): state of the tenant
        for each rolled back operation, journal states, prerequisites against a baseline. With
        -AppendReconciliation and only when every check passes, appends one reconciliation entry per
        failed verification the tenant now confirms (local journal file, no Graph request).
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory = $true)][psobject]$Run,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][string]$RunFolder,
        [Parameter(Mandatory = $true)][string]$TargetTenantId,
        [int[]]$RefSeq = @(),
        [string]$PrerequisiteInventory = '',
        # summary.json of an earlier live scenario: its prerequisite fingerprints are the baseline.
        [string]$PrerequisiteBaseline = '',
        [switch]$AppendReconciliation
    )
    $summary = [ordered]@{
        tool = 'LiveVerify'; scenario = $Run.Scenario; targetTenantId = $TargetTenantId; runFolder = $RunFolder; folder = $Run.Folder; status = ''
        journal = [ordered]@{ sha256Before = ''; sha256AfterChecks = ''; unchangedByChecks = $null; reconciliationSeq = @(); prefixUnchanged = $null }
        journalStates = @(); liveCheck = @(); prerequisites = [ordered]@{ baseline = @(); now = @() }; problems = [Collections.Generic.List[string]]::new()
    }
    $guard = $null
    try {
        $refused = Test-IbrLiveRunFolder -RunFolder $RunFolder -TargetTenantId $TargetTenantId
        if ($refused) { throw $refused }
        if ($PrerequisiteBaseline -and -not $PrerequisiteInventory) { throw '-PrerequisiteBaseline needs -PrerequisiteInventory.' }
        $journalPath = Join-Path $RunFolder 'journal.jsonl'
        $bytesBefore = Get-IbrLiveFileContent -Path $journalPath
        $summary.journal.sha256Before = (Get-FileHash -LiteralPath $journalPath -Algorithm SHA256).Hash
        $guard = Start-IbrLiveGuard -MaxWrites 0 -Reason 'live verification: read only' -Confirm:$false -WhatIf:$false

        Add-IbrLiveStep -Run $Run -Step 'TenantCheck' -Status Started
        $states = @(Get-IbrRollbackVerificationState -RunFolder $RunFolder | Where-Object { @($RefSeq).Count -eq 0 -or [int]$_.refSeq -in @($RefSeq) })
        $summary.journalStates = @($states | ForEach-Object { [ordered]@{ refSeq = $_.refSeq; operation = $_.operation; rollback = $_.rollback; verification = $_.verification; failedVerifications = @($_.failedVerifications); reconciled = $_.reconciled } })
        if ($states.Count -eq 0) { throw 'No rollback recorded in the journal for the selected operations.' }
        $live = @(Test-IbrLiveRollbackResult -RunFolder $RunFolder -Catalog $Catalog -RefSeq @($states | ForEach-Object { $_.refSeq }))
        $summary.liveCheck = @($live | ForEach-Object { [ordered]@{ refSeq = $_.refSeq; operation = $_.operation; typeKey = $_.typeKey; targetId = $_.targetId; journalVerification = $_.journalVerification; live = $_.live; details = @($_.details) } })
        foreach ($row in $live) { Write-IbrLog ('Tenant check of seq {0} {1} {2}: {3} (journal: {4}) {5}' -f $row.refSeq, $row.operation, $row.targetId, $row.live, $row.journalVerification, (@($row.details) -join '; ')) -Level $(if ($row.live -eq 'Verified') { 'INFO' } else { 'ERROR' }) }
        $problems = @($states | Where-Object rollback -ne 'Succeeded' | ForEach-Object { 'seq {0}: the rollback operation is {1}' -f $_.refSeq, $_.rollback })
        $problems += @($live | Where-Object live -ne 'Verified' | ForEach-Object { 'tenant check of seq {0} {1}: {2} {3}' -f $_.refSeq, $_.operation, $_.live, (@($_.details) -join '; ') })
        Add-IbrLiveProblem -Summary $summary -Problem $problems
        Add-IbrLiveStep -Run $Run -Step 'TenantCheck' -Status $(if ($problems.Count) { 'Failed' } else { 'Succeeded' }) -Data @{ checked = $live.Count }

        if ($PrerequisiteInventory) {
            $summary.prerequisites.now = @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $PrerequisiteInventory -TenantId $TargetTenantId)
            $changes = @($summary.prerequisites.now | Where-Object status -ne 'Present' | ForEach-Object { 'prerequisite {0} is {1}' -f $_.key, $_.status })
            if ($PrerequisiteBaseline) {
                $baselineSummary = Read-IbrJsonFile -Path $PrerequisiteBaseline
                $baseline = @($baselineSummary.prerequisites.after)
                if ($baseline.Count -eq 0) { $baseline = @($baselineSummary.prerequisites.before) }
                if ($baseline.Count -eq 0) { throw 'The baseline summary holds no prerequisite fingerprint.' }
                $summary.prerequisites.baseline = $baseline
                $changes = @(Compare-IbrLivePrerequisiteFingerprint -Before $baseline -After $summary.prerequisites.now)
            }
            Add-IbrLiveProblem -Summary $summary -Problem $changes
            Add-IbrLiveStep -Run $Run -Step 'Prerequisites' -Status $(if ($changes.Count) { 'Failed' } else { 'Succeeded' }) -Data @{ count = $summary.prerequisites.now.Count; changed = $changes.Count }
        }
        $summary.journal.sha256AfterChecks = (Get-FileHash -LiteralPath $journalPath -Algorithm SHA256).Hash
        $summary.journal.unchangedByChecks = $summary.journal.sha256AfterChecks -eq $summary.journal.sha256Before
        if (-not $summary.journal.unchangedByChecks) { Add-IbrLiveProblem -Summary $summary -Problem @('the journal changed during the read-only checks') }
        if (@(Get-IbrGraphRequestJournal | Where-Object method -ne 'GET').Count -gt 0) { Add-IbrLiveProblem -Summary $summary -Problem @('a write was attempted during the read-only checks') }

        if ($AppendReconciliation) {
            $toReconcile = @($live | Where-Object { $_.live -eq 'Verified' -and $_.journalVerification -eq 'Failed' })
            if ($summary.problems.Count -gt 0) { Add-IbrLiveStep -Run $Run -Step 'Reconciliation' -Status Skipped -Message 'a check failed: nothing is appended to the journal' }
            elseif ($toReconcile.Count -eq 0) { Add-IbrLiveStep -Run $Run -Step 'Reconciliation' -Status Skipped -Message 'no failed verification to reconcile' }
            else {
                $prerequisiteText = if ($PrerequisiteInventory) { '; {0} prerequisite(s) {1}' -f $summary.prerequisites.now.Count, $(if ($PrerequisiteBaseline) { 'unchanged against the baseline' } else { 'present' }) } else { '' }
                foreach ($row in $toReconcile) {
                    $evidence = 'read-only check {0}: {1}{2}' -f [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture), (@($row.details) -join '; '), $prerequisiteText
                    if ($PSCmdlet.ShouldProcess(('{0} seq {1}' -f $RunFolder, $row.refSeq), 'Append a reconciliation entry to the journal')) {
                        $written = Add-IbrRollbackReconciliation -RunFolder $RunFolder -RefSeq ([int]$row.refSeq) -Evidence $evidence -Confirm:$false
                        if ($null -ne $written) { $summary.journal.reconciliationSeq += [int]$written }
                    }
                }
                $summary.journal.prefixUnchanged = Test-IbrLiveBytePrefix -Before $bytesBefore -After (Get-IbrLiveFileContent -Path $journalPath)
                if (-not $summary.journal.prefixUnchanged) { Add-IbrLiveProblem -Summary $summary -Problem @('the existing journal entries changed during the reconciliation') }
                $after = @(Get-IbrRollbackVerificationState -RunFolder $RunFolder | Where-Object { [int]$_.refSeq -in @($toReconcile | ForEach-Object { $_.refSeq }) })
                Add-IbrLiveProblem -Summary $summary -Problem @($after | Where-Object { $_.verification -ne 'Verified' -or -not $_.reconciled } | ForEach-Object { 'seq {0} is not reconciled after the append' -f $_.refSeq })
                Add-IbrLiveStep -Run $Run -Step 'Reconciliation' -Status $(if ($summary.problems.Count) { 'Failed' } else { 'Succeeded' }) -Data @{ appended = @($summary.journal.reconciliationSeq) }
            }
        }
        $summary.status = if ($summary.problems.Count -gt 0) { 'Failed' } else { 'Passed' }
    }
    catch {
        Add-IbrLiveProblem -Summary $summary -Problem @($_.Exception.Message)
        $summary.status = 'Stopped'
    }
    finally {
        $requests = @(if ($null -ne $guard) { Stop-IbrLiveGuard -Guard $guard -Confirm:$false -WhatIf:$false })
        Save-IbrLiveSummary -Run $Run -Summary $summary -Request $requests -Confirm:$false -WhatIf:$false
        # Emitted here, after the prerequisites and the requests are in the summary (a return in try would come first).
        [pscustomobject]$summary
    }
}

function Invoke-IbrLiveBackupScenario {
    <#
    .SYNOPSIS
        Read-only backup scenario on the connected Test tenant: backup of the selected types into
        the evidence folder (no secret read), integrity check, objects expected present or absent
        (by name), and with -CompareWith a comparison with an earlier backup of the same tenant:
        every object whose name does not start with -ProtectedExceptPrefix must be unchanged
        (same objects, same content, same assignments). Status Passed, Failed or Stopped.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Run,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][string]$TargetTenantId,
        [Parameter(Mandatory = $true)][string[]]$IncludeType,
        [string[]]$ExpectPresent = @(),
        [string]$ExpectAbsentPrefix = '',
        [string]$CompareWith = '',
        [string]$ProtectedExceptPrefix = '',
        [string]$PrerequisiteInventory = '',
        # Objects known to exist (restore journals, campaign registry): checked by their id when the list lags.
        [AllowNull()][psobject]$Registry = $null,
        # Folder of the .intunewin files: the backup is made encrypted, with its packages in the library of
        # Set-IbrLivePackageLibrary, then opened into the evidence folder for the next steps.
        [string]$PackageSource = '',
        # "App name|status" of the packages the backup must report.
        [string[]]$ExpectPackage = @()
    )
    $summary = [ordered]@{
        tool = 'LiveBackup'; scenario = $Run.Scenario; targetTenantId = $TargetTenantId; folder = $Run.Folder; status = ''; includeType = @($IncludeType)
        backup = $null; presence = @(); compare = $null; prerequisites = [ordered]@{ before = @(); after = @() }; problems = [Collections.Generic.List[string]]::new()
    }
    $guard = Start-IbrLiveGuard -MaxWrites 0 -Reason 'live validation: read-only backup' -Confirm:$false -WhatIf:$false
    try {
        if ($PrerequisiteInventory) { $summary.prerequisites.before = @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $PrerequisiteInventory -TenantId $TargetTenantId) }
        $types = @($Catalog.types | Where-Object { $_.key -in $IncludeType })
        $unknown = @($IncludeType | Where-Object { $_ -notin @($Catalog.types.key) })
        if ($unknown.Count -gt 0) { throw ('Unknown catalog type(s): ' + ($unknown -join ', ')) }
        Add-IbrLiveStep -Run $Run -Step 'Backup' -Status Started -Data @{ types = @($IncludeType) }
        $packageArguments = @{}
        if ($PackageSource) {
            if ($null -eq $script:IbrLivePackageLibrary) { throw 'A backup with the packages needs the package library (Set-IbrLivePackageLibrary).' }
            $packageArguments = @{ Protection = $script:IbrLivePackageLibrary.Protection; PackageStore = $script:IbrLivePackageLibrary.StoreRoot; PackageSource = $PackageSource }
        }
        $backup = Invoke-IbrBackup -Catalog $Catalog -Types $types -BackupRoot (Join-Path $Run.Folder 'backup') -TenantId $TargetTenantId -TenantDisplayName 'Test tenant (live campaign)' -Identity 'live-campaign' -Registry $Registry @packageArguments
        $backupFolder = if ($PackageSource) { Expand-IbrEncryptedBackup -Path $backup.Path -Protection $script:IbrLivePackageLibrary.Protection -Destination (Join-Path $Run.Folder 'opened') -Confirm:$false } else { [string]$backup.Path }
        $integrity = Test-IbrBackupIntegrity -Path $backupFolder
        $source = Open-IbrBackupSource -Path $backupFolder -Catalog $Catalog -Protection $null
        $objects = @($source.Items | Where-Object { $null -ne $_.Envelope })
        $summary.backup = [ordered]@{
            path = $backupFolder; status = [string]$backup.Status; valid = [bool]$integrity.Valid; errors = @($integrity.Errors); objects = $objects.Count
            perType = @($objects | Group-Object TypeKey | Sort-Object Name | ForEach-Object { '{0}={1}' -f $_.Name, $_.Count })
            failedTypes = @(@($backup.Manifest.types) | Where-Object { [string]$_.status -eq 'Failed' } | ForEach-Object { [string]$_.key })
            reconciliation = $backup.Manifest.reconciliation
        }
        Add-IbrLiveStep -Run $Run -Step 'Backup' -Status $(if ($integrity.Valid) { 'Succeeded' } else { 'Failed' }) -Data @{ status = [string]$backup.Status; objects = $objects.Count; valid = [bool]$integrity.Valid }
        $problems = @()
        if (-not $integrity.Valid) { $problems += ('the backup is not valid: ' + (@($integrity.Errors) -join '; ')) }
        if ($PackageSource) {
            $summary.backup.archive = [string]$backup.Path
            $summary.backup.packages = @($backup.Packages | ForEach-Object { [ordered]@{ displayName = $_.displayName; status = $_.status; message = $_.message } })
            foreach ($expected in @($ExpectPackage | Where-Object { $_ })) { if (@($backup.Packages | Where-Object { ('{0}|{1}' -f $_.displayName, $_.status) -ceq $expected }).Count -ne 1) { $problems += ('package expected and not reported: {0} (reported: {1})' -f $expected, (@($backup.Packages | ForEach-Object { '{0}|{1} {2}' -f $_.displayName, $_.status, $_.message }) -join '; ')) } }
            foreach ($line in @(Test-IbrPackageLibrary -Entry @($integrity.Packages) -StoreRoot $script:IbrLivePackageLibrary.StoreRoot -TenantId $TargetTenantId -Protection $script:IbrLivePackageLibrary.Protection)) { if (-not $line.Valid) { $problems += ('package of the library not valid: ' + $line.Error) } }
        }
        foreach ($typeKey in @($summary.backup.failedTypes)) { $problems += ('type {0} could not be read' -f $typeKey) }
        if ($null -ne $backup.Manifest.reconciliation) { foreach ($problem in @($backup.Manifest.reconciliation.problems)) { $problems += ('registry object not backed up: ' + [string]$problem) } }
        $presence = foreach ($name in @($ExpectPresent | Where-Object { $_ })) {
            $found = @($objects | Where-Object { [string]$_.DisplayName -ceq $name }).Count
            if ($found -ne 1) { $problems += ('"{0}" is in the backup {1} time(s), expected once' -f $name, $found) }
            [ordered]@{ name = $name; expected = 'Present'; found = $found }
        }
        if ($ExpectAbsentPrefix) {
            $left = @($objects | Where-Object { ([string]$_.DisplayName).StartsWith($ExpectAbsentPrefix, [StringComparison]::Ordinal) })
            foreach ($item in $left) { $problems += ('{0} "{1}" is still in the tenant' -f $item.TypeKey, $item.DisplayName) }
            $presence = @($presence) + @([ordered]@{ name = "$ExpectAbsentPrefix*"; expected = 'Absent'; found = $left.Count })
        }
        $summary.presence = @($presence)
        if ($CompareWith) {
            $reference = Open-IbrBackupSource -Path $CompareWith -Catalog $Catalog -Protection $null
            if ([string]$reference.Manifest.tenantId -ne $TargetTenantId) { throw 'The reference backup is not a backup of the target tenant.' }
            $comparison = Compare-IbrBackupSource -Reference $reference -Difference $source -Catalog $Catalog -IncludeType $IncludeType -ReferenceLabel 'baseline' -DifferenceLabel 'now'
            $prefix = if ($ProtectedExceptPrefix) { $ProtectedExceptPrefix } else { $ExpectAbsentPrefix }
            $protected = @($comparison.items | Where-Object { -not ($prefix -and ([string]$_.displayName).StartsWith($prefix, [StringComparison]::Ordinal)) })
            $changed = @($protected | Where-Object { $_.status -ne 'Same' })
            $summary.compare = [ordered]@{
                reference = $CompareWith; protectedObjects = $protected.Count; same = @($protected | Where-Object status -eq 'Same').Count; changed = $changed.Count
                items = @($changed | ForEach-Object { [ordered]@{ typeKey = $_.typeKey; displayName = $_.displayName; status = $_.status; differences = @($_.differences) } })
            }
            foreach ($item in $changed) { $problems += ('{0} "{1}" outside the campaign objects is {2} since the baseline{3}' -f $item.typeKey, $item.displayName, $item.status, $(if (@($item.differences).Count) { ': ' + (@($item.differences) -join ', ') } else { '' })) }
            Add-IbrLiveStep -Run $Run -Step 'Compare' -Status $(if ($changed.Count) { 'Failed' } else { 'Succeeded' }) -Data @{ protected = $protected.Count; changed = $changed.Count }
        }
        if (@(Get-IbrGraphRequestJournal | Where-Object method -ne 'GET').Count -gt 0) { $problems += 'a write was attempted during a read-only backup' }
        Add-IbrLiveProblem -Summary $summary -Problem $problems
        $summary.status = if ($summary.problems.Count -gt 0) { 'Failed' } else { 'Passed' }
    }
    catch {
        Add-IbrLiveProblem -Summary $summary -Problem @($_.Exception.Message)
        $summary.status = 'Stopped'
    }
    finally {
        if ($PrerequisiteInventory -and @($summary.prerequisites.before).Count -gt 0) {
            try {
                $summary.prerequisites.after = @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $PrerequisiteInventory -TenantId $TargetTenantId)
                $changes = @(Compare-IbrLivePrerequisiteFingerprint -Before $summary.prerequisites.before -After $summary.prerequisites.after)
                Add-IbrLiveProblem -Summary $summary -Problem $changes
                if ($changes.Count -gt 0 -and $summary.status -eq 'Passed') { $summary.status = 'Failed' }
            }
            catch { Add-IbrLiveProblem -Summary $summary -Problem @('prerequisites could not be read again: ' + $_.Exception.Message); if ($summary.status -eq 'Passed') { $summary.status = 'Failed' } }
        }
        $requests = @(Stop-IbrLiveGuard -Guard $guard -Confirm:$false -WhatIf:$false)
        Save-IbrLiveSummary -Run $Run -Summary $summary -Request $requests -Confirm:$false -WhatIf:$false
        [pscustomobject]$summary
    }
}

function Get-IbrLiveStepPreparation {
    <#
    .SYNOPSIS
        Offline preparation of one live scenario, shared by the live tools and the campaign:
        files checked, backup opened and checked (restore) or run folder and journal checked
        (rollback, verification), catalog types read and written (a backup only reads), scopes.
        Sends no Graph request.
    .OUTPUTS
        Tool, Source, Mapping, RunFolder, TypeKeys, Read, Write, Selected, Scopes.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][ValidateSet('Restore', 'Rollback', 'Verify', 'Backup')][string]$Tool,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][psobject]$Config,
        [Parameter(Mandatory = $true)][string]$RunRoot,
        [string]$BackupPath = '',
        [string[]]$IncludeType = @(),
        [string[]]$IncludeKey = @(),
        [string]$MappingFile = '',
        [string]$ConfirmTenant = '',
        [string]$RunFolder = '',
        [string]$PrerequisiteInventory = '',
        [string]$PrerequisiteBaseline = '',
        [switch]$Execute
    )
    foreach ($path in @($PrerequisiteInventory, $PrerequisiteBaseline) | Where-Object { $_ }) {
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw $(if ($path -eq $PrerequisiteInventory) { "Prerequisites inventory not found: $path" } else { "File not found: $path" }) }
    }
    if ($Tool -eq 'Restore') {
        if (-not $BackupPath) { throw 'A live restore needs -BackupPath.' }
        if ($BackupPath -match '\.ibrenc$') { throw 'Encrypted archives are not accepted by the live validation tools.' }
        $source = Open-IbrBackupSource -Path $BackupPath -Catalog $Catalog -Protection $null
        if (-not $source.Integrity.Valid) { throw ('The backup is not valid: ' + ($source.Integrity.Errors -join '; ')) }
        $refused = Test-IbrLiveSourceAllowed -BackupPath $BackupPath -Source $source -Config $Config
        if ($refused) { throw $refused }
        $mapping = if ($MappingFile) { Import-IbrMappingFile -Path $MappingFile -SourceTenantId ([string]$source.Manifest.tenantId) -TargetTenantId $ConfirmTenant } else { $null }
        $read = @(Get-IbrLiveInventoryType -Catalog $Catalog -Source $source -IncludeType $IncludeType -IncludeKey $IncludeKey)
        $selected = @(Get-IbrLiveWriteType -Catalog $Catalog -Source $source -IncludeType $IncludeType -IncludeKey $IncludeKey)
        if ($Execute -and $selected.Count -eq 0) { throw '-IncludeType and -IncludeKey select no object of the backup: nothing to write.' }
        $write = @(if ($Execute) { $selected })
        return [pscustomobject]@{
            Tool = $Tool; Source = $source; Mapping = $mapping; RunFolder = ''; TypeKeys = @($selected.key); Read = $read; Write = $write; Selected = $selected
            Scopes = @(Get-IbrLiveScope -ReadType $read -WriteType $write -Prerequisites:([bool]$PrerequisiteInventory))
        }
    }
    if ($Tool -eq 'Backup') {
        if ($Execute) { throw 'A live backup never writes.' }
        $types = @($Catalog.types | Where-Object { $_.key -in @($IncludeType) })
        $unknown = @($IncludeType | Where-Object { $_ -notin @($Catalog.types.key) })
        if ($types.Count -eq 0 -or $unknown.Count -gt 0) { throw ('A live backup needs known catalog types in -IncludeType{0}.' -f $(if ($unknown.Count) { ': unknown ' + ($unknown -join ', ') } else { '' })) }
        return [pscustomobject]@{
            Tool = $Tool; Source = $null; Mapping = $null; RunFolder = ''; TypeKeys = @($types.key); Read = $types; Write = @(); Selected = $types
            Scopes = @(Get-IbrLiveScope -ReadType $types -Prerequisites:([bool]$PrerequisiteInventory))
        }
    }
    if ($Execute -and $Tool -eq 'Verify') { throw 'A verification never writes.' }
    if (-not $RunFolder) { throw ('A live {0} needs -RunFolder.' -f $Tool.ToLowerInvariant()) }
    $folder = (Resolve-Path -LiteralPath $RunFolder -ErrorAction Stop).ProviderPath
    if (-not (Test-IbrPathInside -Path $folder -Parent $RunRoot)) { throw "The run folder is not under the configured RunRoot: $folder" }
    $typeKeys = @(Read-IbrRestoreJournal -RunFolder $folder | ForEach-Object { [string]$_.typeKey } | Where-Object { $_ } | Select-Object -Unique)
    $types = @($Catalog.types | Where-Object { $_.key -in $typeKeys })
    if ($types.Count -eq 0) { throw 'The journal names no catalog type.' }
    $write = @(if ($Execute) { $types })
    return [pscustomobject]@{
        Tool = $Tool; Source = $null; Mapping = $null; RunFolder = $folder; TypeKeys = $typeKeys; Read = $types; Write = $write; Selected = $types
        Scopes = @(Get-IbrLiveScope -ReadType $types -WriteType $write -Prerequisites:([bool]$PrerequisiteInventory))
    }
}

function Get-IbrLiveExitCode {
    <#
    .SYNOPSIS
        Exit code of a live scenario: 0 Passed or DryRunPassed, 2 Failed (a check after the writes or a
        read-only check failed), 1 Stopped.
    #>
    [CmdletBinding()]
    [OutputType([int])]
    param([Parameter(Mandatory = $true)][string]$Status)
    switch ($Status) { 'Passed' { return 0 } 'DryRunPassed' { return 0 } 'Failed' { return 2 } default { return 1 } }
}

#endregion

Export-ModuleMember -Function @(
    'Test-IbrLiveTargetProfile', 'Test-IbrLiveSourceAllowed', 'Assert-IbrLiveConnectedTenant', 'Connect-IbrLiveTenant', 'New-IbrLiveRun', 'Add-IbrLiveStep', 'Initialize-IbrLiveTool',
    'Set-IbrLiveCampaignWriteFilter', 'Set-IbrLivePackageLibrary', 'Start-IbrLiveGuard', 'Open-IbrLiveWrite', 'Close-IbrLiveWrite', 'Stop-IbrLiveGuard',
    'Test-IbrLivePlanExpectation', 'Test-IbrLiveRollbackExpectation', 'Test-IbrLiveSentWrite',
    'Get-IbrLivePrerequisiteFingerprint', 'Compare-IbrLivePrerequisiteFingerprint', 'Test-IbrLiveObjectAbsent', 'Test-IbrLiveRollbackResult',
    'Get-IbrLiveInventoryType', 'Get-IbrLiveStepPreparation', 'Test-IbrLiveWriteListMatch', 'Invoke-IbrLiveBackupScenario', 'Get-IbrLiveSourceOnlyId', 'Get-IbrLiveRunSourceOnlyId', 'Get-IbrLiveWriteType', 'Get-IbrLiveScope', 'Invoke-IbrLiveRestoreScenario', 'Invoke-IbrLiveRollbackScenario', 'Invoke-IbrLiveVerifyScenario', 'Get-IbrLiveExitCode'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBkJ8zkeqEVkmIN
# dOnU1azvFrz6RLust4sdwJN7wfVMe6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIIj/IwC8hXC4W8mV0S2Tq1rcIvz4UWb0E4sg7PKPP754MA0GCSqG
# SIb3DQEBAQUABIIBgHesZEpZa1unKEQGHp1AoJPN4Ht3gQRzGjSJmrs+WOtdIcwQ
# CYSANVLZDQGvmOSFKEX90RoEWF/4F66jCY6PHVxO0nuKIk8mdeKjsKhWJ2Zmzcbt
# g7+yjPWG0eHyBxSGb3BvzIiJ+PedmDgHITHcZRP1s6aJ1ud+SvgTvHDuySkyvwtL
# 3PpLQMJV69eJVb/miDYa+oNH66u2Pg0XkR0YwSd0qjySR1Hqx5LeIb9XKJNd1X8h
# 080uUv96qXc+XJut5wjCqNKETPk0rVifS8wI7lWq7A25vUUrn47rkOH2Jgs8E0Li
# IvCODSxzHuajTTSuhtq7xo5DgdmqNGQWTSMbbtY5xiJDi0XCaLSzOVRxzNCYFIGq
# 9MRaXBKwwF4V2vmmQks5Xt+JiSZxL8uUfPAFsCoggXfnNZ60pM9juYYkpCPSVUrB
# 5XA4VBpvhYS16+OzrYAZ4FhkiL7kgxVYEBImK/YW++NdopgI+5+uZw5vmkViUec/
# cn4R75aZ5L/yG/5/H6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQxMTEw
# MTZaMC8GCSqGSIb3DQEJBDEiBCBrD9LPotj+upMjVre0eWuC3CWqEN8pduxzdJUC
# pTH9zDANBgkqhkiG9w0BAQEFAASCAgBFXGvpKyNqY5saSvl4/quyLNjgd29H/Adc
# 8jtv7WZM1stp8l2GVI+QQmqIbWUhq1r7a3QSASLyuQN/G/XPrtUUPDtCwsYHYUQG
# +B+oEq9ZALrTRE7LPXVbdDwc7jIWxv9N/mzJEvmJsAse9rfJOb4awT1YTXTwcb1E
# N0Elxv7x65Igod93BTMW81SA7YwJUX0FN9aaSojhJ5utG42z3LceUmqNbk2msDqp
# D4dcRO5INGwlnHtEakm39A3PCwKJkX+50dViIABu1yuCCZvKapbXTlv1DXnRtnXV
# PzPrnmNZ9tFxQB8PXOn/w1fKhegUivHdZ1cSQ3XvtTqOOHuikZ2ObzYFO24F0C+9
# 2Fzbu1kkWIGl86aNJnI1Q1D6grv6oZ+nkMt02e1aFPH0LBQk7htwHIUzskuyBdYi
# EmofyZaXYne3Z77tAmmLC6IclN3Uw0HYyzBBfb9MYYOB/MsxwNtvKoRLx0Pj2po1
# 1llAq3x85rXJpCUpzcxgs7byXZGBW2ug8jIvViVkZ2wUYMMwzg14P6mzUcJl3Ium
# okSZHYFiSQaL3NBnPGmbYWRWEVPPnLHHMWWorBbXxgCr8ozF+EH8wVjcu0NNAPSO
# owiqGmD2LQKp1QaWjS8X+7aOCaBaT+2XvpcEzHkIgDWor3CauoIyv+UYkkXWofhN
# 2Swwpu96Gg==
# SIG # End signature block
