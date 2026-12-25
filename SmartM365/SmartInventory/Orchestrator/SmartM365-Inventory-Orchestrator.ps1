<#
.SYNOPSIS
Resident scheduler that runs SmartInventory scripts unattended at their configured times.

.DESCRIPTION
SmartM365-Inventory-Orchestrator is a bounded-lifetime resident process started by a single
Windows Task Scheduler task (at server startup plus a daily trigger). It loops with a
one-minute tick, launches each job exactly at its scheduled occurrences, then exits cleanly
after a configurable maximum lifetime (default 24 hours) so Task Scheduler restarts a fresh
instance (memory recycling).

Jobs are declared in Orchestrator-Jobs.json (hot reloaded on change). Each job runs in its
own detached pwsh child process with stdout/stderr redirected to a per-run log file, so a
running job always survives an orchestrator exit. On startup the new orchestrator instance
re-adopts children recorded as Running in Orchestrator-State.json (PID plus StartTime match)
and resumes their supervision (timeout, exit code, retries). Jobs longer than 24 hours can
therefore span several orchestrator lifecycles without being interrupted.

Features:
- Daily and weekly schedules, one or several times per day, per-job MissedRunPolicy
  (RunOnce catch-up or Skip).
- Distributed ownership: Elected jobs are assigned to one live capable server through a
  shared weighted plan and protected by an atomic per-occurrence claim. Pinned jobs use
  exactly one AllowedServers value; Manual jobs run only through an explicit -Force.
  Older manifest entries without AssignmentMode retain the legacy allowlist behavior.
- Per-job PowerShellEdition: jobs run in pwsh (PowerShell7, default) or powershell.exe
  (WindowsPowerShell) child processes; Exchange on-premises scripts require
  WindowsPowerShell.
- Catalog engine: a job whose definition in Orchestrator-Jobs.json.template declares Runtime or
  Execution is started through SmartM365.Inventory.Launch.psm1 (Direct or LocalCache, cache
  folder written to the job log); its LauncherPath is ignored. LauncherPath remains accepted
  for one version, with a warning in the job log. The launch is refused when the catalog script
  differs from the manifest ScriptPath, so Authenticode validates the script that runs.
- Per-server folders: the orchestrator data and log folders are automatically suffixed
  with the local computer name, so several servers can share the same UNC
  DataAllRootPath/LogAllRootPath without state, lock or log collisions.
- Global MaxConcurrency with queueing (a due occurrence is never lost while waiting).
- DependsOn chains executed in topological order; dependents blocked when a parent with
  ContinueOnError=false finally fails, or when the dependency wait timeout is exceeded.
- Per-job overlap guard based on the state file (effective across recycles) and a global
  lock file so two orchestrator instances never run together for the same tenant.
- Timeout with process-tree kill, retry policy (MaxRetries / RetryDelaySeconds).
- Tenant-wide orchestrator lifecycle CSV, daily job-runs CSV (atomic writes), orchestrator
  log with daily rotation, one log per job execution, retention cleanup and heartbeat.
- HTML error email on final job failure (JobMailMode Always/OnError/Never), optional
  daily or manual HTML execution summary (24 hours and 7 days), fatal error email if the orchestrator itself crashes.
  Mail uses the shared SmartM365.Core mail helper, so the orchestrator supports the same
  Graph/SMTP/Both transport selection, branding and HTML copy behavior as inventory scripts.
- Optional Authenticode validation before job launch, configurable and usable
  in Audit mode before switching to Enforce.
- Shared maintenance pauses automatic launches/retries, not supervision or Pipeline requests.
- Daily server acceptance (1.5.81): every resident, Active or Inactive, runs the acceptance test once a day
  at AcceptanceDailyTime (staggered 5 min per server) under its own account, outside the election.
- Disk space guard: below DiskSpaceBlockFreePercent free on the DATA share every new launch
  (scheduled, retry, Pipeline, -Force) waits until DiskSpaceResumeFreePercent; running jobs continue.
  Resume can catch up all suspended occurrences after explicit GUI confirmation;
  GUI transitions and process creation share a gate.

.PARAMETER Tenant
Tenant profile key to load from Config/Tenants. Defaults to test.

.PARAMETER Connect
Passed through to launched inventory scripts that declare a Connect parameter (forces a
fresh sign-in in those scripts). Scripts that do not support Connect are launched without it.

.PARAMETER DryRun
Prints the planned occurrences for the next 24 hours per job (plus pending catch-up runs),
then exits without launching anything.

.PARAMETER Once
Runs a single tick (adoption, supervision, due launches), saves state, then exits.
Launched children keep running detached. Intended for tests.

.PARAMETER Force
Job names to launch immediately on the first tick even if not due. This is the only
scheduler entry point for Manual jobs. Bypasses the schedule and dependency gate, but
still honors elected ownership, atomic claims, overlap and MaxConcurrency.

.PARAMETER Only
Restricts launching to the listed job names. Supervision of already running jobs is not
affected.

.PARAMETER Skip
Excludes the listed job names from launching.

.PARAMETER MaxConcurrency
Overrides the configured global concurrency limit (default 2).

.PARAMETER MaxLifetimeHours
Overrides the configured maximum lifetime in hours (default 24).

.PARAMETER JobsManifestPath
Overrides the jobs manifest path. Default: Orchestrator-Jobs.json next to this script.

.PARAMETER StatePath
Overrides the state file path. Default: Orchestrator-State.json in the orchestrator data
folder ({{DataAllRootPath}}\Orchestrator).

.PARAMETER Stop
Writes a stop request for the currently running orchestrator instance of this tenant, then
waits for it to exit cleanly. No inventory job process is killed; running jobs remain
detached and are re-adopted by the next orchestrator instance.

.PARAMETER StopTimeoutSeconds
Maximum time to wait for a -Stop request to be consumed. Defaults to 180 seconds.

.PARAMETER SendExecutionSummary
Sends an all-server execution summary email with one consolidated row per job followed by
detailed tables for the last 24 hours and 7 days, then exits without acquiring the resident
lock or launching inventory jobs.

.VERSION
1.5.102

.REQUIREMENTS
    PowerShell 7+.
    Config/SmartM365-TenantContext.ps1 (SmartM365 tenant context helper).
    SmartM365.Core, SmartM365.Orchestrator.Distributed.psm1,
    SmartM365.Orchestrator.Management.psm1, SmartM365.Orchestrator.Pipeline.psm1 and
    SmartM365.Orchestrator.JobStop.psm1. Microsoft Graph modules
    are required when capability probes or the orchestrator mail
    transport is Graph or Both; each job script manages its own inventory connections
    inside its own child process.

.NOTES
    Version : 1.5.102
    Author: https://github.com/khda79/workplacecloudhub.com
    Exit codes: 0 = normal end (recycle, DryRun, Once, summary sent), 1 = fatal error or summary send failure,
    2 = configuration or manifest error at startup, 3 = another live instance holds the lock,
    130 = operator pipeline cancellation (Ctrl+C).
#>

param(
    [string]$Tenant = 'test',
    [switch]$Connect,
    [switch]$DryRun,
    [switch]$Once,
    [string[]]$Force = @(),
    [string[]]$Only = @(),
    [string[]]$Skip = @(),
    [switch]$Stop,
    [int]$StopTimeoutSeconds = 180,
    [switch]$SendExecutionSummary,
    [ValidateSet('Administrators','Configured')][string]$ReportMailAudience,
    [int]$MaxConcurrency = 0,
    [int]$MaxLifetimeHours = 0,
    [string]$JobsManifestPath = '',
    [string]$StatePath = ''
)

# Local lifecycle only; no collection or publication is performed by this guard.
$smartM365LifecycleRoot=$PSScriptRoot
while ($smartM365LifecycleRoot -and -not (Test-Path -LiteralPath (Join-Path $smartM365LifecycleRoot 'Modules/SmartM365.Core/SmartM365-InventoryLifecycle.ps1') -PathType Leaf)) {
    $smartM365LifecycleParent=Split-Path $smartM365LifecycleRoot -Parent
    if($smartM365LifecycleParent -eq $smartM365LifecycleRoot){break}
    $smartM365LifecycleRoot=$smartM365LifecycleParent
}
if(-not $smartM365LifecycleRoot){throw 'SmartM365 lifecycle support is missing; update the complete runtime.'}
. (Join-Path $smartM365LifecycleRoot 'Modules/SmartM365.Core/SmartM365-InventoryLifecycle.ps1')
$smartM365RunGuard=Start-SmartM365InventoryRun -ScriptPath $PSCommandPath -RequireReturn
try {
$ErrorActionPreference = 'Stop'

$ScriptVersion = "1.5.102"
$ScriptName = 'SmartM365-Inventory-Orchestrator'
$global:SmartM365ScriptFileName = [System.IO.Path]::GetFileName($PSCommandPath)
$global:SmartM365ScriptVersion = $ScriptVersion

$startupSmartM365Root = Split-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -Parent
$startupTenantContextPath = Join-Path -Path $startupSmartM365Root -ChildPath 'Config\SmartM365-TenantContext.ps1'
if (-not (Test-Path -LiteralPath $startupTenantContextPath -PathType Leaf)) {
    throw "SmartM365 tenant context not found: $startupTenantContextPath"
}
. $startupTenantContextPath
Write-SmartM365StartupBanner

# Normalize list parameters: when launched through pwsh -File, a value such as
# "-Force JobA,JobB" arrives as a single comma-separated string.
$Force = @($Force | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$Only = @($Only | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$Skip = @($Skip | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

# ==========================================================
# Console timestamps (orchestrator standard): shadow Write-Host
# ==========================================================
function Write-Host {
    [CmdletBinding()]
    param(
        [Parameter(Position = 0, ValueFromPipeline = $true, ValueFromRemainingArguments = $true)]
        [System.Object]$Object,
        [switch]$NoNewline,
        [System.Object]$Separator,
        [System.ConsoleColor]$ForegroundColor,
        [System.ConsoleColor]$BackgroundColor
    )

    $optional = @{}
    if ($PSBoundParameters.ContainsKey('ForegroundColor')) { $optional['ForegroundColor'] = $ForegroundColor }
    if ($PSBoundParameters.ContainsKey('BackgroundColor')) { $optional['BackgroundColor'] = $BackgroundColor }
    if ($PSBoundParameters.ContainsKey('Separator')) { $optional['Separator'] = $Separator }
    if ($NoNewline) { $optional['NoNewline'] = $true }

    $text = ''
    if ($null -ne $Object) { $text = [string]$Object }

    if ([string]::IsNullOrEmpty($text)) {
        Microsoft.PowerShell.Utility\Write-Host $text @optional
        return
    }

    $stamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    foreach ($line in ($text -split "`r`n|`n")) {
        if ([string]::IsNullOrEmpty($line)) {
            Microsoft.PowerShell.Utility\Write-Host '' @optional
        }
        else {
            Microsoft.PowerShell.Utility\Write-Host ("[{0}] {1}" -f $stamp, $line) @optional
        }
    }
}

# ==========================================================
# PowerShell 7 minimum
# ==========================================================
if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host "This script requires PowerShell 7 or later." -ForegroundColor Red
    Write-Host "Current PowerShell version: $($PSVersionTable.PSVersion)" -ForegroundColor Yellow
    $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(2); exit $smartM365RunGuard.ExitCode
}

# ==========================================================
# SmartM365 - Tenant/config integration
# ==========================================================
function Find-SmartM365TenantContextPath {
    $d = $PSScriptRoot
    while ($d) {
        $candidates = @(
            (Join-Path -Path $d -ChildPath 'SmartM365-TenantContext.ps1'),
            (Join-Path -Path $d -ChildPath 'Config\SmartM365-TenantContext.ps1')
        )
        foreach ($p in $candidates) {
            if (Test-Path -LiteralPath $p) { return $p }
        }
        $parent = Split-Path -Path $d -Parent
        if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $d) { break }
        $d = $parent
    }
    throw 'SmartM365-TenantContext.ps1 not found.'
}

function Find-SmartM365CoreModulePath {
    $d = $PSScriptRoot
    while ($d) {
        $candidate = Join-Path -Path $d -ChildPath 'Modules\SmartM365.Core\SmartM365.Core.psd1'
        if (Test-Path -LiteralPath $candidate) { return $candidate }

        $parent = Split-Path -Path $d -Parent
        if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $d) { break }
        $d = $parent
    }
    throw 'SmartM365.Core module manifest not found.'
}
function Get-SmartM365ScriptLocalConfig {
    param()
    Read-SmartM365ScriptConfiguration -ScriptPath $PSCommandPath
}

function Resolve-SmartM365ScriptValue { param([AllowNull()]$Value) Resolve-SmartM365ConfigurationTokens -Value $Value -Config $script:SmartM365EffectiveConfig }

function Get-SmartM365ScriptConfigValue {
    param([Parameter(Mandatory)]$Config, [Parameter(Mandatory)][string]$Name, [AllowNull()]$DefaultValue = $null)
    Get-SmartM365ConfigurationValue -Name $Name -LocalConfig $Config -EffectiveConfig $script:SmartM365EffectiveConfig -DefaultValue $DefaultValue -EffectiveFallback Blank
}

function Get-SmartM365ScriptConfigInt {
    param(
        [Parameter(Mandatory = $true)]$Config,
        [Parameter(Mandatory = $true)][string]$Name,
        [int]$DefaultValue
    )

    $value = Get-SmartM365ScriptConfigValue -Config $Config -Name $Name -DefaultValue $DefaultValue
    if ($null -eq $value) { return $DefaultValue }
    try { return [int]$value } catch { return $DefaultValue }
}

function Get-SmartM365ScriptConfigBool {
    param(
        [Parameter(Mandatory = $true)]$Config,
        [Parameter(Mandatory = $true)][string]$Name,
        [bool]$DefaultValue
    )

    $value = Get-SmartM365ScriptConfigValue -Config $Config -Name $Name -DefaultValue $DefaultValue
    if ($null -eq $value) { return $DefaultValue }
    if ($value -is [bool]) { return $value }
    $text = ([string]$value).Trim()
    if ($text -in @('true', 'True', '1')) { return $true }
    if ($text -in @('false', 'False', '0')) { return $false }
    return $DefaultValue
}

# ==========================================================
# Logging (orchestrator log with daily rotation)
# ==========================================================
function Get-OrchestratorLogPath {
    param([datetime]$Date = (Get-Date))
    return Join-Path -Path $script:Settings.OrchestratorLogFolderPath -ChildPath ("{0}_{1}_{2}.log" -f $ScriptName, $env:COMPUTERNAME, $Date.ToString('yyyyMMdd'))
}

function Write-OrchestratorLog {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO'
    )

    $stamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    foreach ($line in ($Message -split "`r`n|`n")) {
        $fileLine = "[{0}][{1}] {2}" -f $stamp, $Level, $line
        if ($script:LogReady) {
            try { Add-Content -Path (Get-OrchestratorLogPath) -Value $fileLine -Encoding UTF8 } catch { }
        }
        switch ($Level) {
            'INFO' { Write-Host $line -ForegroundColor Gray }
            'WARN' { Write-Host $line -ForegroundColor Yellow }
            'ERROR' { Write-Host $line -ForegroundColor Red }
        }
    }
}

function Test-OrchestratorSharePointUploadConfigured {
    if (-not $script:Settings.SharePointUploadEnabled) { return $false }

    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($name in @('SharePointSiteHostname', 'SharePointSitePath', 'SharePointLibraryDisplayName', 'SharePointTargetFolderPath')) {
        if ([string]::IsNullOrWhiteSpace([string]$script:Settings.$name)) { $missing.Add($name) }
    }
    foreach ($name in @('AppId', 'TenantId', 'Thumbprint')) {
        if ([string]::IsNullOrWhiteSpace([string](Get-Variable -Name $name -Scope Global -ValueOnly -ErrorAction SilentlyContinue))) { $missing.Add($name) }
    }

    if ($missing.Count -gt 0) {
        $key = ($missing | Sort-Object) -join ','
        if ($script:LastSharePointConfigWarningKey -ne $key) {
            Write-OrchestratorLog -Message ("SharePoint upload enabled but not configured for orchestrator uploads. Missing: {0}" -f ($missing -join ', ')) -Level ERROR
            $script:LastSharePointConfigWarningKey = $key
        }
        return $false
    }
    return $true
}

function Test-OrchestratorUploadCategoryEnabled {
    param([Parameter(Mandatory)][string]$Category)
    $property = $script:Settings.PSObject.Properties['SharePointUploadPolicies']
    if ($null -eq $property -or $null -eq $property.Value) {
        $legacy = $script:Settings.PSObject.Properties['SharePointUploadEnabled']
        if ($null -eq $legacy) { return $true }
        return [bool]$legacy.Value
    }
    return [bool]$property.Value[$Category].Enabled
}

function Invoke-OrchestratorSharePointUpload {
    param(
        [Parameter(Mandatory = $true)][string]$LocalFilePath,
        [string]$Reason = 'orchestrator artifact',
        [switch]$Force
    )

    if ($Reason -eq 'operational folder mirror') { $category = 'DataAll' }
    elseif ($Reason -match 'log|mail HTML') { $category = 'LogAll' }
    else {
        $category = Get-SmartM365SharePointUploadCategory -Path $LocalFilePath -DataAllRoot $script:Settings.SharedDataFolderPath -LogAllRoot $script:Settings.OrchestratorLogFolderPath
        if (-not $category) { $category = 'DataAll' }
    }
    if (-not (Test-OrchestratorUploadCategoryEnabled -Category $category)) { return $false }
    if (-not (Test-OrchestratorSharePointUploadConfigured)) { return $false }
    if ([string]::IsNullOrWhiteSpace($LocalFilePath) -or -not (Test-Path -LiteralPath $LocalFilePath)) { return $false }

    $fileInfo = $null
    try { $fileInfo = Get-Item -LiteralPath $LocalFilePath -ErrorAction Stop }
    catch {
        Write-OrchestratorLog -Message ("SharePoint upload skipped for {0}: cannot read '{1}'. {2}" -f $Reason, $LocalFilePath, $_.Exception.Message) -Level ERROR
        return $false
    }

    $key = $fileInfo.FullName.ToLowerInvariant()
    $signature = "{0}|{1}" -f $fileInfo.Length, $fileInfo.LastWriteTimeUtc.Ticks
    if (-not $Force -and $script:SharePointUploadedFileState.ContainsKey($key) -and $script:SharePointUploadedFileState[$key] -eq $signature) {
        return $true
    }

    # Every upload needs the same Graph token. When it cannot be obtained (endpoint unreachable), each
    # further file would wait for the same retries again and hold the tick loop (stop request, heartbeat).
    # Uploads pause for SharePointTokenPauseMinutes; the files stay on the share for a later pass.
    if ([datetime]::UtcNow -lt $script:SharePointTokenPausedUntilUtc) {
        $script:SharePointTokenPausedSkips++
        return $false
    }
    # Connect-SmartM365GraphForSharePointUpload is internal to SmartM365.Core (not exported): call it in
    # the module scope, where it also caches the token for the upload that follows. Any failure of this
    # pre-check itself (not of the token) must never stop the orchestrator: the upload then runs as before.
    $tokenReady = $true
    try {
        $tokenThumbprint = if ($global:Thumbprint) { $global:Thumbprint } else { $global:Thumb }
        $coreModule = @(Get-Module -Name SmartM365.Core) | Select-Object -First 1
        if ($null -ne $coreModule) {
            $tokenResult = & $coreModule {
                param($AppId, $TenantId, $Thumbprint)
                Connect-SmartM365GraphForSharePointUpload -AppId $AppId -TenantId $TenantId -Thumbprint $Thumbprint
            } $global:AppId $global:TenantId $tokenThumbprint
            $tokenReady = [bool](@($tokenResult) | Select-Object -Last 1)
        }
    }
    catch {
        $tokenReady = $true
        if (-not $script:SharePointTokenPrecheckWarned) {
            $script:SharePointTokenPrecheckWarned = $true
            Write-OrchestratorLog -Message ("SharePoint token pre-check unavailable; uploads continue without pause: {0}" -f $_.Exception.Message) -Level WARN
        }
    }
    if (-not $tokenReady) {
        $script:SharePointTokenPausedUntilUtc = [datetime]::UtcNow.AddMinutes($script:SharePointTokenPauseMinutes)
        $script:SharePointTokenPausedSkips = 0
        Write-OrchestratorLog -Message ("SharePoint uploads paused for {0} minutes: Microsoft Graph token unavailable (first failure on {1}: '{2}'). Files stay on the shared storage; later passes upload them." -f $script:SharePointTokenPauseMinutes, $Reason, $fileInfo.FullName) -Level WARN
        return $false
    }
    if ($script:SharePointTokenPausedSkips -gt 0) {
        Write-OrchestratorLog -Message ("SharePoint uploads resumed: Microsoft Graph token available again; {0} upload(s) were skipped during the pause." -f $script:SharePointTokenPausedSkips)
        $script:SharePointTokenPausedSkips = 0
    }

    try {
        $record = Invoke-SmartM365SharePointCsvUpload -LocalFilePath $fileInfo.FullName -Enabled $true -SiteHostname $script:Settings.SharePointSiteHostname -SitePath $script:Settings.SharePointSitePath -LibraryDisplayName $script:Settings.SharePointLibraryDisplayName -TargetFolderPath $script:Settings.SharePointTargetFolderPath -EnsureParentFolders -ErrorAction Stop
        if ($record) {
            $script:SharePointUploadedFileState[$key] = $signature
            $target = if (-not [string]::IsNullOrWhiteSpace([string]$record.WebUrl)) { [string]$record.WebUrl } else { [string]$record.SharePointPath }
            Write-OrchestratorLog -Message ("SharePoint upload OK ({0}): {1}" -f $Reason, $target)
            return $true
        }
        Write-OrchestratorLog -Message ("SharePoint upload failed for {0}: no uploaded item returned for '{1}'." -f $Reason, $fileInfo.FullName) -Level ERROR
        return $false
    }
    catch {
        Write-OrchestratorLog -Message ("SharePoint upload failed for {0}: {1}" -f $Reason, $_.Exception.Message) -Level ERROR
        return $false
    }
}

function Get-OrchestratorSharePointMirrorRelativePath {
    param(
        [Parameter(Mandatory = $true)][string]$SharedDataFolderPath,
        [Parameter(Mandatory = $true)][string]$Path
    )

    $sharedRoot = [IO.Path]::GetFullPath($SharedDataFolderPath).TrimEnd([IO.Path]::DirectorySeparatorChar, [IO.Path]::AltDirectorySeparatorChar)
    $targetPath = [IO.Path]::GetFullPath($Path)
    $rootPrefix = $sharedRoot + [IO.Path]::DirectorySeparatorChar
    if ($targetPath -ne $sharedRoot -and -not $targetPath.StartsWith($rootPrefix, [StringComparison]::OrdinalIgnoreCase)) {
        throw "SharePoint mirror path is outside the shared orchestrator root: $targetPath"
    }

    $dataAllRoot = Split-Path -Path $sharedRoot -Parent
    $relative = [IO.Path]::GetRelativePath($dataAllRoot, $targetPath)
    return ('DATA-ALL/' + (($relative -replace '\\', '/').Trim('/')))
}

function Test-OrchestratorSharePointMirrorFile {
    param([Parameter(Mandatory = $true)][IO.FileInfo]$File)

    if ($File.Extension -notin @('.json', '.csv') -and $File.Name -notmatch '(?i)\.json\.txt$') { return $false }
    if ($File.Name -match '(?i)(?:\.lock|\.tmp|\.guard)$') { return $false }
    if ($File.Name -match '(?i)\.takeover\.lock$') { return $false }
    return $true
}

function Update-OrchestratorHeartbeatDuringLongOperation {
    # Keeps the shared heartbeat fresh while a long synchronous step blocks the tick loop.
    $now = Get-Date
    if ($script:LastLongOperationHeartbeat -ne [datetime]::MinValue -and ($now - $script:LastLongOperationHeartbeat).TotalSeconds -lt 60) { return }
    $script:LastLongOperationHeartbeat = $now
    Write-OrchestratorHeartbeat
}

function Test-OrchestratorPlannedRecycle {
    # Runtime update and lifetime recycles end cleanly and are restarted by Task Scheduler.
    return ($script:ExitCode -eq 0 -and [string]$script:OrchestratorStopReason -in @('RuntimeUpdate', 'MaxLifetime'))
}

function Get-OrchestratorSharePointMirrorSnapshot {
    param(
        [Parameter(Mandatory = $true)][string]$SharedDataFolderPath,
        [hashtable]$KnownSignatures = @{}
    )

    $folders = New-Object 'System.Collections.Generic.List[object]'
    $files = New-Object 'System.Collections.Generic.List[object]'
    $deferredPaths = [Collections.Generic.List[string]]::new()
    foreach ($rootName in @('Config', 'Audit', 'Election', 'PipelineRuns')) {
        $rootPath = Join-Path -Path $SharedDataFolderPath -ChildPath $rootName
        $folders.Add([pscustomobject]@{
            LocalPath = $rootPath
            RelativePath = (Get-OrchestratorSharePointMirrorRelativePath -SharedDataFolderPath $SharedDataFolderPath -Path $rootPath)
        })
        if (-not (Test-Path -LiteralPath $rootPath -PathType Container)) { continue }

        $items = @(Get-ChildItem -LiteralPath $rootPath -Recurse -Force -ErrorAction Stop)
        Update-OrchestratorHeartbeatDuringLongOperation
        $filePaths = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($candidate in $items) { if (-not $candidate.PSIsContainer) { [void]$filePaths.Add($candidate.FullName) } }

        foreach ($item in $items) {
            Update-OrchestratorHeartbeatDuringLongOperation
            if ($item.PSIsContainer) {
                $folders.Add([pscustomobject]@{
                    LocalPath = $item.FullName
                    RelativePath = (Get-OrchestratorSharePointMirrorRelativePath -SharedDataFolderPath $SharedDataFolderPath -Path $item.FullName)
                })
                continue
            }
            if (-not (Test-OrchestratorSharePointMirrorFile -File $item)) { continue }
            $itemRelativePath = Get-OrchestratorSharePointMirrorRelativePath -SharedDataFolderPath $SharedDataFolderPath -Path $item.FullName
            $itemSignature = '{0}|{1}' -f $item.Length, $item.LastWriteTimeUtc.Ticks
            $jsonReadRequired = $item.Name -match '\.json(?:\.txt)?$'
            if ($jsonReadRequired -and $KnownSignatures.ContainsKey($itemRelativePath) -and [string]$KnownSignatures[$itemRelativePath] -ceq $itemSignature) {
                # Unchanged file already mirrored: its preferred-name resolution only changes when a JSON twin exists.
                $twinPath = if ($item.Name -match '\.json\.txt$') { $item.FullName.Substring(0, $item.FullName.Length - 4) } else { $item.FullName + '.txt' }
                if (-not $filePaths.Contains($twinPath)) { $jsonReadRequired = $false }
            }
            if($jsonReadRequired){
                try { $json=Read-SmartM365JsonDocument $item.FullName }
                catch {
                    $relative = Get-OrchestratorSharePointMirrorRelativePath -SharedDataFolderPath $SharedDataFolderPath -Path $item.FullName
                    $missing = $_.Exception.Message -like 'JSON file missing:*' -or $_.Exception.InnerException -is [IO.FileNotFoundException] -or $_.Exception -is [IO.FileNotFoundException]
                    if ($missing -and $relative -match '^DATA-ALL/Orchestrator/Election/Concurrency/[^/]+\.json(?:\.txt)?$' -and
                        -not (Get-SmartM365JsonReadPath $item.FullName -Optional)) {
                        $names = Get-SmartM365JsonNames $item.FullName
                        foreach ($path in @($names.Legacy,$names.Preferred)) {
                            $deferredPaths.Add((Get-OrchestratorSharePointMirrorRelativePath -SharedDataFolderPath $SharedDataFolderPath -Path $path))
                        }
                        Write-OrchestratorLog -Message ("Concurrency lease disappeared during mirror scan; retaining remote state until next scan: {0}" -f $relative) -Level INFO
                        continue
                    }
                    throw
                }
                if($json.Path -ne $item.FullName){continue}
            }
            $files.Add([pscustomobject]@{
                LocalFilePath = $item.FullName
                RelativePath = $itemRelativePath
                Length = [long]$item.Length
                LastWriteTimeUtc = $item.LastWriteTimeUtc.ToString('o')
                Signature = $itemSignature
            })
        }
    }

    [pscustomobject]@{
        Folders = @($folders | Sort-Object RelativePath -Unique)
        Files = @($files | Sort-Object RelativePath -Unique)
        DeferredPaths = $deferredPaths.ToArray()
    }
}

function Read-OrchestratorSharePointMirrorState {
    param([Parameter(Mandatory = $true)][string]$Path)

    $selected = Get-SmartM365JsonReadPath $Path -Optional
    if (-not $selected) {
        return [pscustomobject]@{ SchemaVersion = 1; UpdatedAtUtc = ''; Files = @() }
    }
    try {
        $state = (Read-SmartM365JsonDocument $Path).Document
        if (-not $state.PSObject.Properties['Files']) { throw 'Files is missing.' }
        return $state
    }
    catch {
        throw "SharePoint mirror state is invalid; preserving prior state and remote files: $($_.Exception.Message)"
    }
}

function Save-OrchestratorSharePointMirrorState {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][object[]]$Files
    )

    $document = [pscustomobject][ordered]@{
        SchemaVersion = 1
        UpdatedAtUtc = [datetime]::UtcNow.ToString('o')
        Files = @($Files | Sort-Object RelativePath)
    }
    Write-FileAtomically -Path $Path -Content (($document | ConvertTo-Json -Depth 10) + [Environment]::NewLine)
}

function Enter-OrchestratorSharePointMirrorLock {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [int]$StaleMinutes = 120
    )

    for ($attempt = 0; $attempt -lt 2; $attempt++) {
        try {
            $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
            $metadata = [Text.UTF8Encoding]::new($false).GetBytes((([pscustomobject][ordered]@{
                Server = $env:COMPUTERNAME
                ProcessId = $PID
                CreatedAtUtc = [datetime]::UtcNow.ToString('o')
            } | ConvertTo-Json -Compress) + [Environment]::NewLine))
            $stream.Write($metadata, 0, $metadata.Length)
            $stream.Flush()
            return $stream
        }
        catch [IO.IOException] {
            if ($attempt -gt 0 -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
            $ageMinutes = ([datetime]::UtcNow - (Get-Item -LiteralPath $Path -Force -ErrorAction Stop).LastWriteTimeUtc).TotalMinutes
            if ($ageMinutes -le [math]::Max(30, $StaleMinutes)) { return $null }
            try {
                Remove-Item -LiteralPath $Path -Force -ErrorAction Stop
                Write-OrchestratorLog -Message ("Removed stale SharePoint mirror lock older than {0:N0} minute(s)." -f $ageMinutes) -Level WARN
            }
            catch { return $null }
        }
    }
    return $null
}

function Exit-OrchestratorSharePointMirrorLock {
    param(
        [AllowNull()]$LockStream,
        [Parameter(Mandatory = $true)][string]$Path
    )

    if ($null -ne $LockStream) { $LockStream.Dispose() }
    Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
}

function Invoke-OrchestratorEnsureSharePointFolder {
    param([Parameter(Mandatory = $true)][string]$RelativePath)

    $key = $RelativePath.ToLowerInvariant()
    if ($script:SharePointEnsuredFolderState.ContainsKey($key)) { return $true }
    try {
        $created = Initialize-SmartM365SharePointFolder -SharePointRelativeFolderPath $RelativePath -Enabled $true -SiteHostname $script:Settings.SharePointSiteHostname -SitePath $script:Settings.SharePointSitePath -LibraryDisplayName $script:Settings.SharePointLibraryDisplayName -TargetFolderPath $script:Settings.SharePointTargetFolderPath -ErrorAction Stop
        if ($created) {
            $script:SharePointEnsuredFolderState[$key] = $true
            return $true
        }
    }
    catch {
        Write-OrchestratorLog -Message ("SharePoint mirror folder creation failed for {0}: {1}" -f $RelativePath, $_.Exception.Message) -Level ERROR
    }
    return $false
}

function Invoke-OrchestratorSharePointDelete {
    param(
        [Parameter(Mandatory = $true)][string]$LocalFilePath,
        [Parameter(Mandatory = $true)][string]$Reason
    )

    try {
        $removed = Remove-SmartM365SharePointFile -LocalFilePath $LocalFilePath -Enabled $true -SiteHostname $script:Settings.SharePointSiteHostname -SitePath $script:Settings.SharePointSitePath -LibraryDisplayName $script:Settings.SharePointLibraryDisplayName -TargetFolderPath $script:Settings.SharePointTargetFolderPath -ErrorAction Stop
        if ($removed) {
            Write-OrchestratorLog -Message ("SharePoint removal OK ({0}): {1}" -f $Reason, $LocalFilePath)
            return $true
        }
    }
    catch {
        Write-OrchestratorLog -Message ("SharePoint removal failed for {0}: {1}" -f $Reason, $_.Exception.Message) -Level ERROR
    }
    return $false
}

function Invoke-OrchestratorSharePointMirror {
    param([switch]$Force)

    if (-not (Test-OrchestratorUploadCategoryEnabled -Category 'DataAll')) { return }
    if (-not (Test-OrchestratorSharePointUploadConfigured)) { return }
    $staleMinutes = [math]::Max(30, [int]$script:Settings.OrchestratorSharePointUploadIntervalMinutes * 2)
    $mirrorLock = Enter-OrchestratorSharePointMirrorLock -Path $script:Settings.SharePointMirrorLockPath -StaleMinutes $staleMinutes
    if ($null -eq $mirrorLock) { return }

    try {
        $previousState = Read-OrchestratorSharePointMirrorState -Path $script:Settings.SharePointMirrorStatePath
        $previousByPath = @{}
        $knownSignatures = @{}
        foreach ($entry in @($previousState.Files)) {
            if ($null -ne $entry -and -not [string]::IsNullOrWhiteSpace([string]$entry.RelativePath)) {
                $previousByPath[[string]$entry.RelativePath] = $entry
                if (-not $Force) { $knownSignatures[[string]$entry.RelativePath] = [string]$entry.Signature }
            }
        }
        $snapshot = Get-OrchestratorSharePointMirrorSnapshot -SharedDataFolderPath $script:Settings.SharedDataFolderPath -KnownSignatures $knownSignatures

        $currentByPath = @{}
        foreach ($entry in @($snapshot.Files)) { $currentByPath[[string]$entry.RelativePath] = $entry }
        $nextByPath = @{}
        $folderFailures = 0
        $uploaded = 0
        $unchanged = 0
        $deleted = 0
        $failed = 0
        $vanished = 0
        $failedPaths = [System.Collections.Generic.List[string]]::new()

        foreach ($folder in @($snapshot.Folders)) {
            if (-not (Invoke-OrchestratorEnsureSharePointFolder -RelativePath ([string]$folder.RelativePath))) { $folderFailures++ }
        }

        foreach ($entry in @($snapshot.Files)) {
            Update-OrchestratorHeartbeatDuringLongOperation
            $relativePath = [string]$entry.RelativePath
            $previous = if ($previousByPath.ContainsKey($relativePath)) { $previousByPath[$relativePath] } else { $null }
            if (-not $Force -and $null -ne $previous -and [string]$previous.Signature -ceq [string]$entry.Signature) {
                $nextByPath[$relativePath] = $entry
                $unchanged++
                continue
            }

            if (Invoke-OrchestratorSharePointUpload -LocalFilePath ([string]$entry.LocalFilePath) -Reason 'operational folder mirror' -Force:$Force) {
                $nextByPath[$relativePath] = $entry
                $uploaded++
            }
            else {
                if ($null -ne $previous) { $nextByPath[$relativePath] = $previous }
                # Leases and claims can be removed by another server between the scan and the upload:
                # not a failure, as long as the share itself still answers.
                if (-not [IO.File]::Exists([string]$entry.LocalFilePath) -and [IO.Directory]::Exists([string]$script:Settings.SharedDataFolderPath)) {
                    $vanished++
                }
                else {
                    $failed++
                    $failedPaths.Add($relativePath)
                }
            }
        }

        $claimRetentionDays = [int]$script:Settings.ElectionClaimRetentionDays
        $claimCutoffUtc = if ($claimRetentionDays -gt 0) { (Get-Date).ToUniversalTime().AddDays(-1 * $claimRetentionDays) } else { [datetime]::MinValue }
        $claimPurgeDeadline = (Get-Date).AddSeconds([int]$script:Settings.ElectionClaimRetentionMaxSecondsPerRun)
        $claimsDeleted = 0
        $claimsDeferred = 0
        $archivedRequestFilesDeleted = 0
        $archivedBatches = @{}
        foreach ($relativePath in @($previousByPath.Keys)) {
            if ($currentByPath.ContainsKey($relativePath)) { continue }
            $previous = $previousByPath[$relativePath]
            if ($snapshot.DeferredPaths -contains $relativePath) { $nextByPath[$relativePath] = $previous; continue }
            if ($relativePath -match '^DATA-ALL/Orchestrator/PipelineRuns/([^/]+)/') {
                # A request moved to PipelineRuns-Archive (not mirrored): remove its remote copy too,
                # within the same budget. Only when the archived folder exists and the live one is gone.
                $batchId = $Matches[1]
                if (-not $archivedBatches.ContainsKey($batchId)) {
                    $archivedBatches[$batchId] = (Test-Path -LiteralPath (Join-Path $script:Settings.PipelineRunsArchiveFolderPath $batchId) -PathType Container) -and
                        -not (Test-Path -LiteralPath (Join-Path $script:Settings.PipelineRunsFolderPath $batchId))
                }
                if ($archivedBatches[$batchId]) {
                    Update-OrchestratorHeartbeatDuringLongOperation
                    if ((Get-Date) -ge $claimPurgeDeadline) { $nextByPath[$relativePath] = $previous; $claimsDeferred++; continue }
                    if (Invoke-OrchestratorSharePointDelete -LocalFilePath ([string]$previous.LocalFilePath) -Reason 'archived pipeline request') {
                        $archivedRequestFilesDeleted++
                    }
                    else {
                        $nextByPath[$relativePath] = $previous
                        $failed++
                        $failedPaths.Add($relativePath)
                    }
                    continue
                }
            }
            if ($claimRetentionDays -gt 0 -and (Test-OrchestratorExpiredClaimRelativePath -RelativePath $relativePath -CutoffUtc $claimCutoffUtc)) {
                # The local claim was removed by claim retention: remove the mirrored copy too, within a time budget.
                Update-OrchestratorHeartbeatDuringLongOperation
                if ((Get-Date) -ge $claimPurgeDeadline) { $nextByPath[$relativePath] = $previous; $claimsDeferred++; continue }
                if (Invoke-OrchestratorSharePointDelete -LocalFilePath ([string]$previous.LocalFilePath) -Reason 'expired occurrence claim') {
                    $claimsDeleted++
                }
                else {
                    $nextByPath[$relativePath] = $previous
                    $failed++
                    $failedPaths.Add($relativePath)
                }
                continue
            }
            if($relativePath.EndsWith('.json',[StringComparison]::OrdinalIgnoreCase)){
                $preferredRelative=$relativePath+'.txt'
                if($nextByPath.ContainsKey($preferredRelative)){
                    # Verified preferred upload has handled the exact old remote item.
                    # Remove only the obsolete local mirror-index entry, never the cloud item.
                    continue
                }
                if($currentByPath.ContainsKey($preferredRelative) -or (Get-SmartM365JsonTransportPolicy).Mode -eq 'JsonText'){
                    $nextByPath[$relativePath]=$previous
                    Write-OrchestratorLog -Message ("Legacy remote item retained pending verified transition: {0}" -f $relativePath) -Level WARN
                    continue
                }
            }
            if ($relativePath -like 'DATA-ALL/Orchestrator/Election/Concurrency/*') {
                if (Invoke-OrchestratorSharePointDelete -LocalFilePath ([string]$previous.LocalFilePath) -Reason 'expired concurrency lease') {
                    $deleted++
                }
                else {
                    $nextByPath[$relativePath] = $previous
                    $failed++
                    $failedPaths.Add($relativePath)
                }
            }
            else {
                $nextByPath[$relativePath] = $previous
            }
        }

        Save-OrchestratorSharePointMirrorState -Path $script:Settings.SharePointMirrorStatePath -Files @($nextByPath.Values)
        $level = if ($failed -gt 0 -or $folderFailures -gt 0) { 'ERROR' } else { 'INFO' }
        $failedDetail = ''
        if ($failedPaths.Count -gt 0) {
            $failedDetail = ' Failed files: ' + (@($failedPaths | Select-Object -First 5) -join ', ')
            if ($failedPaths.Count -gt 5) { $failedDetail += (' and {0} more' -f ($failedPaths.Count - 5)) }
            $failedDetail += '.'
        }
        Write-OrchestratorLog -Message ("SharePoint operational mirror complete: folders={0}; files={1}; uploaded={2}; unchanged={3}; expiredLeasesDeleted={4}; expiredClaimsDeleted={5}; archivedRequestFilesDeleted={6}; deletionsDeferred={7}; folderFailures={8}; fileFailures={9}; filesRemovedDuringScan={10}.{11}" -f @($snapshot.Folders).Count, @($snapshot.Files).Count, $uploaded, $unchanged, $deleted, $claimsDeleted, $archivedRequestFilesDeleted, $claimsDeferred, $folderFailures, $failed, $vanished, $failedDetail) -Level $level
    }
    catch {
        Write-OrchestratorLog -Message ("SharePoint operational mirror failed safely; no remote cleanup was inferred from the incomplete scan: {0}" -f $_.Exception.Message) -Level ERROR
    }
    finally {
        Exit-OrchestratorSharePointMirrorLock -LockStream $mirrorLock -Path $script:Settings.SharePointMirrorLockPath
    }
}

function Invoke-OrchestratorMailHtmlUploads {
    param([int]$PreviousCount = 0)

    if (-not $global:SmartM365MailHtmlFiles) { return }
    $files = @($global:SmartM365MailHtmlFiles)
    if ($files.Count -le $PreviousCount) { return }
    foreach ($file in @($files | Select-Object -Skip $PreviousCount)) {
        Invoke-OrchestratorSharePointUpload -LocalFilePath ([string]$file) -Reason 'mail HTML copy' -Force | Out-Null
    }
}

function Save-OrchestratorDeferredSharePointUploads {
    # Called before releasing the resident lock: the next instance must not race this state write.
    if ($script:State -isnot [hashtable]) { return }
    $previous = if ($script:State.ContainsKey('DeferredSharePointUploads')) { @($script:State.DeferredSharePointUploads) } else { @() }
    $paths = @((Get-OrchestratorLogPath -Date (Get-Date)), $script:Settings.OrchestratorRunsCsvPath, (Get-JobRunsCsvPath), $script:Settings.StatePath, $script:Settings.HeartbeatPath) + @($global:SmartM365MailHtmlFiles)
    $script:State.DeferredSharePointUploads = @($previous + $paths | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Sort-Object -Unique)
    Save-OrchestratorState
}

function Invoke-OrchestratorPeriodicSharePointUpload {
    param(
        [Parameter(Mandatory = $true)][datetime]$Now,
        [switch]$RunNow,
        [switch]$Force,
        [switch]$SkipMirror
    )

    # A planned recycle must finish promptly even when each Graph upload times out.
    # Files stay on the shared storage; ordinary periodic uploads resume after restart.
    if ($SkipMirror) {
        Write-OrchestratorLog -Message 'SharePoint uploads deferred during planned recycle; local files remain available.'
        return
    }

    # Scheduling bypass is independent of forcing unchanged files to upload again.
    if (-not $RunNow -and -not $Force) {
        $interval = [int]$script:Settings.OrchestratorSharePointUploadIntervalMinutes
        if ($interval -le 0) { return }
        if ($script:LastSharePointUploadAttempt -ne [datetime]::MinValue -and ($Now - $script:LastSharePointUploadAttempt).TotalMinutes -lt $interval) { return }
    }
    $script:LastSharePointUploadAttempt = $Now

    foreach ($path in @(
        (Get-OrchestratorLogPath -Date $Now),
        $script:Settings.OrchestratorRunsCsvPath,
        (Get-JobRunsCsvPath),
        $script:Settings.StatePath,
        $script:Settings.HeartbeatPath
    )) {
        if (-not [string]::IsNullOrWhiteSpace([string]$path)) {
            Invoke-OrchestratorSharePointUpload -LocalFilePath ([string]$path) -Reason 'periodic orchestrator upload' -Force:$Force | Out-Null
        }
    }

    if ($global:SmartM365MailHtmlFiles) {
        foreach ($file in @($global:SmartM365MailHtmlFiles)) {
            Invoke-OrchestratorSharePointUpload -LocalFilePath ([string]$file) -Reason 'mail HTML copy' -Force:$Force | Out-Null
        }
    }

    # Process at most one artifact left by an earlier instance per periodic pass.
    # Keep a failed or missing path in durable state so it is not mistaken for delivery.
    if ($script:State -is [hashtable] -and $script:State.ContainsKey('DeferredSharePointUploads')) {
        $deferred = @($script:State.DeferredSharePointUploads | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        if ($deferred.Count) {
            $path = [string]$deferred[0]
            $logRoot = [IO.Path]::GetFullPath([string]$script:Settings.OrchestratorLogFolderPath).TrimEnd('\','/') + [IO.Path]::DirectorySeparatorChar
            $dataRoot = [IO.Path]::GetFullPath([string]$script:Settings.SharedDataFolderPath).TrimEnd('\','/') + [IO.Path]::DirectorySeparatorChar
            $fullPath = [IO.Path]::GetFullPath($path)
            if (-not ($fullPath.StartsWith($logRoot, [StringComparison]::OrdinalIgnoreCase) -or $fullPath.StartsWith($dataRoot, [StringComparison]::OrdinalIgnoreCase)) -or [IO.Path]::GetExtension($fullPath) -notin @('.htm','.html','.log','.csv','.json','.txt')) {
                Write-OrchestratorLog -Level ERROR -Message 'Deferred SharePoint path is invalid or outside orchestrator folders; it was not uploaded.'
                if ($deferred.Count -gt 1) { $script:State.DeferredSharePointUploads = @(@($deferred | Select-Object -Skip 1) + $path); Save-OrchestratorState }
            }
            elseif (Invoke-OrchestratorSharePointUpload -LocalFilePath $fullPath -Reason $(if ([IO.Path]::GetExtension($fullPath) -in @('.htm','.html')) { 'deferred mail HTML copy' } else { 'deferred orchestrator artifact' })) {
                $script:State.DeferredSharePointUploads = @($deferred | Select-Object -Skip 1)
                Save-OrchestratorState
            }
            elseif ($deferred.Count -gt 1) {
                # One missing or unavailable file must not starve the remaining artifacts.
                $script:State.DeferredSharePointUploads = @(@($deferred | Select-Object -Skip 1) + $path)
                Save-OrchestratorState
            }
        }
    }

    Invoke-OrchestratorSharePointMirror -Force:$Force
}

function Write-DependencyWaitLog {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][string[]]$BlockingDependencies,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $dependencies = @($BlockingDependencies | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)
    if ($dependencies.Count -eq 0) { $dependencies = @('unknown') }
    $dependencyKey = $dependencies -join '|'
    $state = $null
    if ($script:DependencyWaitLogState.ContainsKey($JobName)) { $state = $script:DependencyWaitLogState[$JobName] }

    $shouldLog = $false
    $prefix = 'waiting for dependencies'
    if ($null -eq $state -or $state.DependencyKey -ne $dependencyKey) {
        $shouldLog = $true
        $state = [pscustomobject]@{
            DependencyKey = $dependencyKey
            Dependencies = $dependencies
            FirstSeen = $Now
            LastLogged = [datetime]::MinValue
        }
    }
    else {
        $interval = [int]$script:Settings.DependencyWaitLogIntervalMinutes
        if ($interval -gt 0 -and ($Now - [datetime]$state.LastLogged).TotalMinutes -ge $interval) {
            $shouldLog = $true
            $prefix = ("still waiting for dependencies after {0} min" -f [int]($Now - [datetime]$state.FirstSeen).TotalMinutes)
        }
    }

    if ($shouldLog) {
        Write-OrchestratorLog -Message ("Job {0}: {1}: {2}." -f $JobName, $prefix, ($dependencies -join ', '))
        $state.LastLogged = $Now
        $script:DependencyWaitLogState[$JobName] = $state
    }
}

function Clear-DependencyWaitLog {
    param([Parameter(Mandatory = $true)][string]$JobName)

    if ($script:DependencyWaitLogState.ContainsKey($JobName)) {
        $state = $script:DependencyWaitLogState[$JobName]
        $duration = [int]((Get-Date) - [datetime]$state.FirstSeen).TotalMinutes
        Write-OrchestratorLog -Message ("Job {0}: dependencies cleared after {1} min; launch can continue." -f $JobName, $duration)
        $script:DependencyWaitLogState.Remove($JobName)
    }
}
# ==========================================================
# Atomic file helpers
# ==========================================================
function Write-FileAtomically {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Content
    )

    $folder = Split-Path -Path $Path -Parent
    if ($folder -and -not (Test-Path -LiteralPath $folder)) {
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
    }
    if ($Path -match '(?i)\.json(?:\.txt)?$') {
        $bytes = [Text.UTF8Encoding]::new($false).GetBytes($Content)
        $validate = { param($document) if ($document -isnot [pscustomobject]) { throw 'Orchestrator JSON must be an object.' } }
        if ([IO.Path]::GetFileName($Path) -match '^Orchestrator-(Heartbeat|Capabilities|ElectionPlan|Metrics)\.json(?:\.txt)?$') {
            $null = Publish-SmartM365RegeneratedJsonBytes -Path $Path -Owner 'Orchestrator operational snapshot' -Bytes $bytes -Validate $validate
        } else {
            $null = Write-SmartM365JsonBytesAtomically -Path $Path -Bytes $bytes -Validate $validate -LockTimeoutSeconds $script:Settings.AtomicWriteRetrySeconds
        }
        return
    }
    $temp = "{0}.{1}.{2}.tmp" -f $Path, $PID, ([guid]::NewGuid().ToString('N'))
    try {
        [System.IO.File]::WriteAllText($temp, $Content)
        $retrySeconds = 30
        if ($null -ne $script:Settings -and $script:Settings.PSObject.Properties['AtomicWriteRetrySeconds']) {
            $retrySeconds = [math]::Max(1, [int]$script:Settings.AtomicWriteRetrySeconds)
        }
        $deadline = (Get-Date).AddSeconds($retrySeconds)
        $attempt = 0
        while ($true) {
            try {
                # Move-Item -Force uses the Windows/SMB-compatible replace path that was
                # reliable before File.Move(source, destination, overwrite) was introduced.
                Move-Item -LiteralPath $temp -Destination $Path -Force -ErrorAction Stop
                return
            }
            catch {
                if ((Get-Date) -ge $deadline) { throw }
                $baseDelay = [math]::Min(2000, 100 * [math]::Pow(2, [math]::Min($attempt, 5)))
                $jitter = Get-Random -Minimum 0 -Maximum 251
                Start-Sleep -Milliseconds ([int]($baseDelay + $jitter))
                $attempt++
            }
        }
    }
    finally {
        if (Test-Path -LiteralPath $temp) {
            Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
        }
    }
}

function ConvertTo-StateTime {
    param([Parameter(Mandatory = $true)][datetime]$Value)
    return $Value.ToString('o')
}

function ConvertFrom-StateTime {
    param([AllowNull()][AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    return [datetime]::Parse($Text, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind)
}

# ==========================================================
# Mail helpers (System.Net.Mail + SmtpClient, explicit UTF-8)
# ==========================================================
function Resolve-IPv4Address {
    param([Parameter(Mandatory = $true)][string]$HostName)

    $addresses = [System.Net.Dns]::GetHostAddresses($HostName) | Where-Object { $_.AddressFamily -eq 'InterNetwork' }
    $first = $addresses | Select-Object -First 1
    if (-not $first) { throw "No IPv4 address found for $HostName" }
    return $first.IPAddressToString
}

function ConvertTo-HtmlText {
    param([AllowNull()][AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    return $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;')
}

function New-HtmlMailMessage {
    param(
        [Parameter(Mandatory = $true)][string]$From,
        [Parameter(Mandatory = $true)][string]$To,
        [Parameter(Mandatory = $true)][string]$Subject,
        [Parameter(Mandatory = $true)][string]$HtmlBody,
        [string]$Cc = '',
        [string]$Bcc = ''
    )

    $Subject = Format-SmartM365MailSubject -Subject $Subject -Orchestrator
    $HtmlBody = ConvertTo-SmartM365EmailBody -BodyHtml $HtmlBody -Subject $Subject -Category 'SmartM365 Orchestrator'
    $mail = New-Object System.Net.Mail.MailMessage
    $mail.From = New-Object System.Net.Mail.MailAddress($From)
    foreach ($addr in ($To -split ';' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
        $mail.To.Add((New-Object System.Net.Mail.MailAddress($addr.Trim())))
    }
    foreach ($addr in ($Cc -split ';' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
        $mail.CC.Add((New-Object System.Net.Mail.MailAddress($addr.Trim())))
    }
    foreach ($addr in ($Bcc -split ';' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
        $mail.Bcc.Add((New-Object System.Net.Mail.MailAddress($addr.Trim())))
    }
    $mail.Subject = $Subject
    $mail.Body = $HtmlBody
    $mail.IsBodyHtml = $true
    $utf8 = [System.Text.Encoding]::UTF8
    $mail.SubjectEncoding = $utf8
    $mail.BodyEncoding = $utf8
    $mail.HeadersEncoding = $utf8
    return $mail
}

function Send-HtmlMail {
    param(
        [Parameter(Mandatory = $true)][System.Net.Mail.MailMessage]$MailMessage,
        [Parameter(Mandatory = $true)][string]$SmtpEndpoint,
        [Parameter(Mandatory = $true)][int]$SmtpPort,
        [Parameter(Mandatory = $true)][bool]$UseIntegratedAuth,
        [bool]$UseSsl = $false
    )

    $client = New-Object System.Net.Mail.SmtpClient($SmtpEndpoint, $SmtpPort)
    $client.EnableSsl = $UseSsl
    if ($UseIntegratedAuth) { $client.UseDefaultCredentials = $true } else { $client.UseDefaultCredentials = $false }
    try { $client.Send($MailMessage) }
    finally { $MailMessage.Dispose(); $client.Dispose() }
}

function Send-OrchestratorMail {
    param(
        [Parameter(Mandatory = $true)][string]$Subject,
        [Parameter(Mandatory = $true)][string]$HtmlBody,
        [switch]$IsError,
        [ValidateSet('Auto','Report','Error','Maintenance')][string]$MailPurpose='Auto',
        [ValidateSet('Report','Operational')][string]$DeliveryClass='Operational',
        [string]$ReportCadenceKey=''
    )

    $Subject = Format-SmartM365MailSubject -Subject $Subject -Orchestrator
    if (-not $script:Settings.MailEnabled) {
        Write-OrchestratorLog -Message ("Mail disabled ({0}); email not sent: {1}" -f $script:Settings.MailConfigIssue, $Subject) -Level WARN
        return $false
    }
    $to = $script:Settings.MailTo
    if ($IsError -and -not [string]::IsNullOrWhiteSpace($script:Settings.ErrorMailTo)) { $to = $script:Settings.ErrorMailTo }
    if ([string]::IsNullOrWhiteSpace($to)) {
        Write-OrchestratorLog -Message ("No recipient resolved; email not sent: {0}" -f $Subject) -Level WARN
        return $false
    }
    try {
        if (-not [string]::IsNullOrWhiteSpace($script:Settings.MailBcc)) {
            Write-OrchestratorLog -Message "Bcc is configured but is not supported by the shared SmartM365 mail helper; Bcc is ignored for orchestrator mail." -Level WARN
        }

        $mailHtmlCountBefore = if ($global:SmartM365MailHtmlFiles) { @($global:SmartM365MailHtmlFiles).Count } else { 0 }

        if ($IsError) { $MailPurpose='Error' } elseif ($MailPurpose -eq 'Auto') { $MailPurpose='Report' }
        $cadenceArgs = @{}
        if ($ReportCadenceKey) { $cadenceArgs.ReportCadenceKey = $ReportCadenceKey }
        Send-SmartM365Mail -SmtpServer $script:Settings.SmtpServer -SmtpPort $script:Settings.SmtpPort -SendMailMode $script:Settings.SendMailMode -From $script:Settings.MailFrom -To $to -Cc $script:Settings.MailCc -Subject $Subject -BodyHtml $HtmlBody -BodyAsHtml -HighPriority:$IsError -MailPurpose $MailPurpose -DeliveryClass $DeliveryClass @cadenceArgs -ErrorAction Stop
        if ($ReportCadenceKey) {
            if ($global:SmartM365LastMailDelivery -eq 'Busy') { return $false }
            # A cadence skip is terminal for this day's automatic summary attempt.
            if ($global:SmartM365LastMailDelivery -eq 'Skipped') { return $true }
        }
        Write-OrchestratorLog -Message ("Email accepted for delivery via {0}: {1}" -f $script:Settings.SendMailMode, $Subject)

        Invoke-OrchestratorMailHtmlUploads -PreviousCount $mailHtmlCountBefore
        return $true
    }
    catch {
        Write-OrchestratorLog -Message ("Failed to send email via {0} '{1}': {2}" -f $script:Settings.SendMailMode, $Subject, $_.Exception.Message) -Level WARN
        return $false
    }
}

function Get-JobLogTailHtml {
    param([AllowNull()][AllowEmptyString()][string]$LogPath)

    if ([string]::IsNullOrWhiteSpace($LogPath) -or -not (Test-Path -LiteralPath $LogPath)) { return '' }
    try {
        $tail = Get-Content -LiteralPath $LogPath -Tail 40 -ErrorAction Stop
        if (-not $tail) { return '' }
        $safe = ConvertTo-HtmlText -Text (($tail | ForEach-Object { [string]$_ }) -join [Environment]::NewLine)
        return "<p><b>Last job log lines:</b></p><pre style='background-color:#F5F5F5;border:1px solid #DDDDDD;padding:8px;font-family:Consolas,monospace;font-size:12px;'>$safe</pre>"
    }
    catch { return '' }
}

function Send-JobResultEmail {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][string]$Status,
        [Parameter(Mandatory = $true)][hashtable]$Details,
        [AllowNull()][AllowEmptyString()][string]$LogPath
    )

    $isWarning = $Status -eq 'CompletedWithWarnings'
    $isFailure = $Status -notin @('Success', 'CompletedWithWarnings')
    $color = '#107C10'
    if ($isWarning) { $color = '#FF8C00' }
    elseif ($isFailure) { $color = '#D13438' }
    $rows = ''
    foreach ($key in $Details.Keys) {
        $rows += "<tr><td style='padding:3px 10px;border:1px solid #DDDDDD;'><b>{0}</b></td><td style='padding:3px 10px;border:1px solid #DDDDDD;'>{1}</td></tr>" -f (ConvertTo-HtmlText -Text $key), (ConvertTo-HtmlText -Text ([string]$Details[$key]))
    }
    $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:$color;'>Job $(ConvertTo-HtmlText -Text $JobName): $(ConvertTo-HtmlText -Text $Status)</h2>
<table style='border-collapse:collapse;'>$rows</table>
$(Get-JobLogTailHtml -LogPath $LogPath)
<p style='color:#5F6B7A;'>Sent by $ScriptName v$ScriptVersion on $(ConvertTo-HtmlText -Text $env:COMPUTERNAME) (tenant $(ConvertTo-HtmlText -Text $Tenant)).</p>
</body></html>
"@
    $statusWord = if ($isWarning) { 'completed with warnings' } elseif ($isFailure) { "failed ($Status)" } else { 'succeeded' }
    $subject = "[SmartM365 Orchestrator][$Tenant] Job $JobName $statusWord"
    Send-OrchestratorMail -Subject $subject -HtmlBody $body -IsError:$isFailure | Out-Null
}

function Send-OrchestratorFatalEmail {
    param([Parameter(Mandatory = $true)][string]$ErrorText)

    $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:#D13438;'>Orchestrator fatal error</h2>
<p>$ScriptName v$ScriptVersion crashed on $(ConvertTo-HtmlText -Text $env:COMPUTERNAME) (tenant $(ConvertTo-HtmlText -Text $Tenant)).</p>
<pre style='background-color:#F5F5F5;border:1px solid #DDDDDD;padding:8px;font-family:Consolas,monospace;font-size:12px;'>$(ConvertTo-HtmlText -Text $ErrorText)</pre>
<p>Running jobs (detached pwsh children) are not affected and will be re-adopted at the next start.</p>
</body></html>
"@
    Send-OrchestratorMail -Subject "[SmartM365 Orchestrator][$Tenant] Orchestrator fatal error" -HtmlBody $body -IsError | Out-Null
}

# ==========================================================
# Jobs manifest (load, validate, hot reload)
# ==========================================================
function ConvertTo-NormalizedJob {
    param(
        [Parameter(Mandatory = $true)]$RawJob,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][System.Collections.Generic.List[string]]$Errors
    )

    $name = ''
    if ($RawJob.PSObject.Properties['Name'] -and $RawJob.Name) { $name = [string]$RawJob.Name }
    if ([string]::IsNullOrWhiteSpace($name)) { $Errors.Add('A job has an empty Name.'); return $null }
    if ($name -notmatch '^[A-Za-z0-9._-]+$') { $Errors.Add("Job '$name': Name may only contain letters, digits, dot, underscore and dash."); return $null }

    $concurrencyKey = $name
    if ($RawJob.PSObject.Properties['ConcurrencyKey'] -and $RawJob.ConcurrencyKey) {
        $concurrencyKey = [string]$RawJob.ConcurrencyKey
    }
    if ($concurrencyKey -notmatch '^[A-Za-z0-9._-]+$') {
        $Errors.Add("Job '$name': ConcurrencyKey may only contain letters, digits, dot, underscore and dash.")
    }

    $scriptPath = ''
    if ($RawJob.PSObject.Properties['ScriptPath'] -and $RawJob.ScriptPath) { $scriptPath = [string]$RawJob.ScriptPath }
    if ([string]::IsNullOrWhiteSpace($scriptPath)) { $Errors.Add("Job '$name': ScriptPath is required.") }
    $launcherPath = ''
    if ($RawJob.PSObject.Properties['LauncherPath'] -and $RawJob.LauncherPath) { $launcherPath = [string]$RawJob.LauncherPath }

    $arguments = ''
    if ($RawJob.PSObject.Properties['Arguments'] -and $RawJob.Arguments) { $arguments = [string]$RawJob.Arguments }
    if (-not [string]::IsNullOrWhiteSpace($arguments)) {
        try { $arguments = Resolve-OrchestratorJobArguments -Arguments $arguments }
        catch {
            $Errors.Add(("Job '{0}': invalid Arguments value. {1}" -f $name, $_.Exception.Message))
            $arguments = ''
        }
    }

    $enabled = $false
    if ($RawJob.PSObject.Properties['Enabled']) { $enabled = [bool]$RawJob.Enabled }
    $group = ''
    if ($RawJob.PSObject.Properties['Group'] -and $RawJob.Group) { $group = [string]$RawJob.Group }
    $dependsOn = @()
    if ($RawJob.PSObject.Properties['DependsOn'] -and $null -ne $RawJob.DependsOn) { $dependsOn = @($RawJob.DependsOn | ForEach-Object { [string]$_ }) }
    $timeoutMinutes = 240
    if ($RawJob.PSObject.Properties['TimeoutMinutes'] -and $null -ne $RawJob.TimeoutMinutes) { $timeoutMinutes = [int]$RawJob.TimeoutMinutes }
    $maxRetries = 0
    if ($RawJob.PSObject.Properties['MaxRetries'] -and $null -ne $RawJob.MaxRetries) { $maxRetries = [int]$RawJob.MaxRetries }
    $retryDelaySeconds = 300
    if ($RawJob.PSObject.Properties['RetryDelaySeconds'] -and $null -ne $RawJob.RetryDelaySeconds) { $retryDelaySeconds = [int]$RawJob.RetryDelaySeconds }
    $continueOnError = $true
    if ($RawJob.PSObject.Properties['ContinueOnError']) { $continueOnError = [bool]$RawJob.ContinueOnError }
    $allowedServers = @()
    if ($RawJob.PSObject.Properties['AllowedServers'] -and $null -ne $RawJob.AllowedServers) {
        $allowedServers = @($RawJob.AllowedServers | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
    }
    # Missing AssignmentMode intentionally preserves the pre-1.4 allowlist behavior.
    $assignmentMode = 'Legacy'
    if ($RawJob.PSObject.Properties['AssignmentMode'] -and $RawJob.AssignmentMode) {
        $assignmentMode = [string]$RawJob.AssignmentMode
    }
    if ($assignmentMode -notin @('Legacy', 'Pinned', 'Elected', 'Manual')) {
        $Errors.Add("Job '$name': AssignmentMode must be 'Pinned', 'Elected' or 'Manual'.")
    }
    if ($assignmentMode -eq 'Pinned' -and $allowedServers.Count -ne 1) {
        $Errors.Add("Job '$name': AssignmentMode 'Pinned' requires exactly one AllowedServers value.")
    }
    $requiredCapabilities = @()
    if ($RawJob.PSObject.Properties['RequiredCapabilities'] -and $null -ne $RawJob.RequiredCapabilities) {
        $requiredCapabilities = @($RawJob.RequiredCapabilities | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ } | Sort-Object -Unique)
    }
    $validCapabilities = @('SharedRuntime', 'Graph', 'EXO', 'AD', 'ExchangeOnPrem', 'SharePointOnPrem', 'TeamsPowerShell', 'Adaxes', 'Python')
    foreach ($capability in $requiredCapabilities) {
        if ($capability -notin $validCapabilities) {
            $Errors.Add("Job '$name': unknown RequiredCapabilities value '$capability'.")
        }
    }
    $requiredGraphAppRoles = @()
    if ($RawJob.PSObject.Properties['RequiredGraphAppRoles'] -and $null -ne $RawJob.RequiredGraphAppRoles) {
        $requiredGraphAppRoles = @($RawJob.RequiredGraphAppRoles | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ } | Sort-Object -Unique)
    }
    if ($requiredGraphAppRoles.Count -gt 0 -and 'Graph' -notin $requiredCapabilities) {
        $Errors.Add("Job '$name': RequiredGraphAppRoles requires the Graph capability.")
    }
    $estimatedDurationMinutes = 5.0
    if ($RawJob.PSObject.Properties['EstimatedDurationMinutes'] -and $null -ne $RawJob.EstimatedDurationMinutes) {
        $estimatedDurationMinutes = [double]$RawJob.EstimatedDurationMinutes
    }
    if ($estimatedDurationMinutes -le 0) {
        $Errors.Add("Job '$name': EstimatedDurationMinutes must be greater than zero.")
    }
    $requiredLogPatterns = @('Execution context:|Environment initialized successfully|Starting .* v|(?s:Execution summary:.*Status:\s*(?:Success|CompletedWithWarnings).*Errors:\s*0)')
    if ($name -eq 'Maintenance-ServerDataCleanup') {
        $requiredLogPatterns = @('(?m)^SmartM365-ServerDataCleanup: Execute completed; FailedActions=0\.\r?$')
    }
    if ($RawJob.PSObject.Properties['RequiredLogPatterns']) {
        $requiredLogPatterns = @($RawJob.RequiredLogPatterns | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
    }
    $minimumSuccessDurationSeconds = 0
    if ($RawJob.PSObject.Properties['MinimumSuccessDurationSeconds'] -and $null -ne $RawJob.MinimumSuccessDurationSeconds) {
        $minimumSuccessDurationSeconds = [int]$RawJob.MinimumSuccessDurationSeconds
    }
    # Minutes without any write to the job log before the run is reported as stalled (alert only, 0 = off).
    $maxSilentMinutes = 60
    if ($RawJob.PSObject.Properties['MaxSilentMinutes'] -and $null -ne $RawJob.MaxSilentMinutes) {
        $maxSilentMinutes = [int]$RawJob.MaxSilentMinutes
        if ($maxSilentMinutes -lt 0) { $Errors.Add("Job '$name': MaxSilentMinutes cannot be negative.") }
    }
    $dependencyWaitTimeoutMinutes = 0
    if ($RawJob.PSObject.Properties['DependencyWaitTimeoutMinutes'] -and $null -ne $RawJob.DependencyWaitTimeoutMinutes) {
        $dependencyWaitTimeoutMinutes = [int]$RawJob.DependencyWaitTimeoutMinutes
    }
    $dependencyMode = 'LatestOccurrence'
    if ($RawJob.PSObject.Properties['DependencyMode'] -and $RawJob.DependencyMode) { $dependencyMode = [string]$RawJob.DependencyMode }
    if ($dependencyMode -notin @('LatestOccurrence', 'FreshSuccess')) {
        $Errors.Add("Job '$name': DependencyMode must be 'LatestOccurrence' or 'FreshSuccess'.")
    }
    $latestOccurrenceDependencies = @()
    if ($RawJob.PSObject.Properties['LatestOccurrenceDependencies']) {
        $latestOccurrenceDependencies = @($RawJob.LatestOccurrenceDependencies | ForEach-Object { ([string]$_).Trim() })
        if (@($latestOccurrenceDependencies | Sort-Object -Unique).Count -ne $latestOccurrenceDependencies.Count -or
            @($latestOccurrenceDependencies | Where-Object { -not $_ -or $_ -notin $dependsOn }).Count) {
            $Errors.Add("Job '$name': LatestOccurrenceDependencies must contain unique names from DependsOn.")
        }
    }
    $dependencyMaxAgeHours = 0
    if ($RawJob.PSObject.Properties['DependencyMaxAgeHours'] -and $null -ne $RawJob.DependencyMaxAgeHours) {
        $dependencyMaxAgeHours = [int]$RawJob.DependencyMaxAgeHours
        if ($dependencyMaxAgeHours -lt 0) { $Errors.Add("Job '$name': DependencyMaxAgeHours cannot be negative.") }
    }
    # Extra folders or files the job needs on this server, checked before each launch.
    # Strings mean ReadWrite folders; objects are { Path; Access = Read|ReadWrite; PathType = Container|Leaf }.
    $requiredPaths = @()
    if ($RawJob.PSObject.Properties['RequiredPaths'] -and $null -ne $RawJob.RequiredPaths) {
        foreach ($rawPath in @($RawJob.RequiredPaths)) {
            if ($rawPath -is [string]) { $rawPath = [pscustomobject]@{ Path = $rawPath } }
            $pathValue = if ($rawPath.PSObject.Properties['Path']) { ([string]$rawPath.Path).Trim() } else { '' }
            $accessValue = if ($rawPath.PSObject.Properties['Access'] -and $rawPath.Access) { [string]$rawPath.Access } else { 'ReadWrite' }
            $pathTypeValue = if ($rawPath.PSObject.Properties['PathType'] -and $rawPath.PathType) { [string]$rawPath.PathType } else { 'Container' }
            if (-not $pathValue) { $Errors.Add("Job '$name': RequiredPaths entries need a Path."); continue }
            if ($accessValue -notin @('Read', 'ReadWrite')) { $Errors.Add("Job '$name': RequiredPaths Access must be 'Read' or 'ReadWrite'.") }
            if ($pathTypeValue -notin @('Container', 'Leaf')) { $Errors.Add("Job '$name': RequiredPaths PathType must be 'Container' or 'Leaf'.") }
            if ($pathTypeValue -eq 'Leaf' -and $accessValue -eq 'ReadWrite') { $Errors.Add("Job '$name': RequiredPaths files can only be checked with Access 'Read'.") }
            $requiredPaths += [pscustomobject]@{ Path = $pathValue; Access = $accessValue; PathType = $pathTypeValue }
        }
    }
    $powerShellEdition = 'PowerShell7'
    if ($RawJob.PSObject.Properties['PowerShellEdition'] -and $RawJob.PowerShellEdition) { $powerShellEdition = [string]$RawJob.PowerShellEdition }
    # Execution.Mode in the runtime manifest overrides the catalog mode of the job.
    $executionMode = ''
    if ($RawJob.PSObject.Properties['Execution'] -and $null -ne $RawJob.Execution -and $RawJob.Execution.PSObject.Properties['Mode'] -and $RawJob.Execution.Mode) {
        $executionMode = [string]$RawJob.Execution.Mode
        if ($executionMode -notin @('Direct', 'LocalCache', 'Auto')) { $Errors.Add("Job '$name': Execution.Mode must be 'Direct', 'LocalCache' or 'Auto'.") }
    }
    if ($powerShellEdition -notin @('PowerShell7', 'WindowsPowerShell')) {
        $Errors.Add("Job '$name': PowerShellEdition must be 'PowerShell7' or 'WindowsPowerShell'.")
    }

    $scheduleType = ''
    $times = @()
    $daysOfWeek = @()
    $missedRunPolicy = 'RunOnce'
    if (-not $RawJob.PSObject.Properties['Schedule'] -or $null -eq $RawJob.Schedule) {
        $Errors.Add("Job '$name': Schedule is required.")
    }
    else {
        $schedule = $RawJob.Schedule
        if ($schedule.PSObject.Properties['Type'] -and $schedule.Type) { $scheduleType = [string]$schedule.Type }
        if ($scheduleType -notin @('Daily', 'Weekly')) { $Errors.Add("Job '$name': Schedule.Type must be 'Daily' or 'Weekly'.") }
        if ($schedule.PSObject.Properties['Times'] -and $null -ne $schedule.Times) { $times = @($schedule.Times | ForEach-Object { [string]$_ }) }
        if ($times.Count -eq 0) { $Errors.Add("Job '$name': Schedule.Times must contain at least one 'HH:mm' value.") }
        foreach ($t in $times) {
            if ($t -notmatch '^\d{2}:\d{2}$') { $Errors.Add("Job '$name': invalid Schedule time '$t' (expected HH:mm)."); continue }
            try { [TimeSpan]::ParseExact($t, 'hh\:mm', [System.Globalization.CultureInfo]::InvariantCulture) | Out-Null }
            catch { $Errors.Add("Job '$name': invalid Schedule time '$t' (expected HH:mm, 00:00 to 23:59).") }
        }
        if ($scheduleType -eq 'Weekly') {
            if ($schedule.PSObject.Properties['DaysOfWeek'] -and $null -ne $schedule.DaysOfWeek) { $daysOfWeek = @($schedule.DaysOfWeek | ForEach-Object { [string]$_ }) }
            if ($daysOfWeek.Count -eq 0) { $Errors.Add("Job '$name': Weekly schedule requires DaysOfWeek.") }
            $validDays = @('Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday')
            foreach ($d in $daysOfWeek) {
                if ($d -notin $validDays) { $Errors.Add("Job '$name': invalid DaysOfWeek value '$d'.") }
            }
        }
        if ($schedule.PSObject.Properties['MissedRunPolicy'] -and $schedule.MissedRunPolicy) { $missedRunPolicy = [string]$schedule.MissedRunPolicy }
        if ($missedRunPolicy -notin @('RunOnce', 'Skip')) { $Errors.Add("Job '$name': Schedule.MissedRunPolicy must be 'RunOnce' or 'Skip'.") }
    }

    return [pscustomobject]@{
        Name = $name
        ConcurrencyKey = $concurrencyKey
        ScriptPath = $scriptPath
        LauncherPath = $launcherPath
        Arguments = $arguments
        Enabled = $enabled
        Group = $group
        DependsOn = $dependsOn
        TimeoutMinutes = $timeoutMinutes
        MaxRetries = $maxRetries
        RetryDelaySeconds = $retryDelaySeconds
        ContinueOnError = $continueOnError
        AllowedServers = $allowedServers
        AssignmentMode = $assignmentMode
        RequiredCapabilities = $requiredCapabilities
        RequiredGraphAppRoles = $requiredGraphAppRoles
        EstimatedDurationMinutes = $estimatedDurationMinutes
        RequiredLogPatterns = $requiredLogPatterns
        MinimumSuccessDurationSeconds = $minimumSuccessDurationSeconds
        MaxSilentMinutes = $maxSilentMinutes
        DependencyWaitTimeoutMinutes = $dependencyWaitTimeoutMinutes
        DependencyMode = $dependencyMode
        LatestOccurrenceDependencies = $latestOccurrenceDependencies
        DependencyMaxAgeHours = $dependencyMaxAgeHours
        PowerShellEdition = $powerShellEdition
        ExecutionMode = $executionMode
        RequiredPaths = $requiredPaths
        Schedule = [pscustomobject]@{
            Type = $scheduleType
            Times = $times
            DaysOfWeek = $daysOfWeek
            MissedRunPolicy = $missedRunPolicy
        }
    }
}

function Get-TopologicalJobOrder {
    param([Parameter(Mandatory = $true)]$Jobs)

    $inDegree = @{}
    $children = @{}
    foreach ($j in $Jobs) {
        $inDegree[$j.Name] = 0
        $children[$j.Name] = New-Object System.Collections.Generic.List[string]
    }
    foreach ($j in $Jobs) {
        foreach ($dep in $j.DependsOn) {
            $children[$dep].Add($j.Name)
            $inDegree[$j.Name] = $inDegree[$j.Name] + 1
        }
    }
    $queue = New-Object System.Collections.Generic.Queue[string]
    foreach ($j in $Jobs) {
        if ($inDegree[$j.Name] -eq 0) { $queue.Enqueue($j.Name) }
    }
    $orderedNames = New-Object System.Collections.Generic.List[string]
    while ($queue.Count -gt 0) {
        $current = $queue.Dequeue()
        $orderedNames.Add($current)
        foreach ($child in $children[$current]) {
            $inDegree[$child] = $inDegree[$child] - 1
            if ($inDegree[$child] -eq 0) { $queue.Enqueue($child) }
        }
    }
    if ($orderedNames.Count -ne $Jobs.Count) {
        throw 'Dependency cycle detected in DependsOn definitions.'
    }
    $byName = @{}
    foreach ($j in $Jobs) { $byName[$j.Name] = $j }
    $ordered = New-Object System.Collections.Generic.List[object]
    foreach ($n in $orderedNames) { $ordered.Add($byName[$n]) }
    return $ordered
}

function Read-JobsManifest {
    param([Parameter(Mandatory = $true)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) { throw "Jobs manifest not found: $Path" }
    $raw = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    if (-not $raw.PSObject.Properties['Jobs'] -or $null -eq $raw.Jobs) { throw "Jobs manifest has no 'Jobs' array: $Path" }

    $errors = New-Object System.Collections.Generic.List[string]
    $jobs = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    foreach ($rawJob in @($raw.Jobs)) {
        $job = ConvertTo-NormalizedJob -RawJob $rawJob -Errors $errors
        if ($null -eq $job) { continue }
        if ($seen.ContainsKey($job.Name)) { $errors.Add("Duplicate job name: $($job.Name)"); continue }
        $seen[$job.Name] = $true
        $jobs.Add($job)
    }
    foreach ($job in $jobs) {
        foreach ($dep in $job.DependsOn) {
            if (-not $seen.ContainsKey($dep)) { $errors.Add("Job '$($job.Name)': DependsOn references unknown job '$dep'.") }
        }
    }
    $ordered = $null
    if ($errors.Count -eq 0) {
        try { $ordered = @(Get-TopologicalJobOrder -Jobs $jobs) }
        catch { $errors.Add($_.Exception.Message) }
    }
    if ($errors.Count -gt 0) {
        throw ("Invalid jobs manifest '{0}':{1}{2}" -f $Path, [Environment]::NewLine, ($errors -join [Environment]::NewLine))
    }

    $byName = @{}
    foreach ($j in $ordered) { $byName[$j.Name] = $j }
    return [pscustomobject]@{
        Path = $Path
        FileWriteTimeUtc = (Get-Item -LiteralPath $Path).LastWriteTimeUtc
        OrderedJobs = $ordered
        JobsByName = $byName
    }
}

function Write-OrchestratorTimeoutPolicySummary {
    $jobs = @($script:Manifest.OrderedJobs)
    $dailyOnce = @($jobs | Where-Object { $_.Schedule.Type -eq 'Daily' -and @($_.Schedule.Times).Count -eq 1 })
    $weeklyOnce = @($jobs | Where-Object { $_.Schedule.Type -eq 'Weekly' -and @($_.Schedule.DaysOfWeek).Count -eq 1 -and @($_.Schedule.Times).Count -eq 1 })
    $exceptions = Get-SmartM365OrchestratorTimeoutPolicyExceptions
    $dailyMismatches = @($dailyOnce | Where-Object { [int]$_.TimeoutMinutes -ne 1380 -and -not $exceptions.Contains([string]$_.Name) })
    $weeklyMismatches = @($weeklyOnce | Where-Object { [int]$_.TimeoutMinutes -ne 8640 -and -not $exceptions.Contains([string]$_.Name) })
    $keptExceptions = @(@($dailyOnce) + @($weeklyOnce) | Where-Object { $exceptions.Contains([string]$_.Name) } | ForEach-Object { '{0}={1}' -f $_.Name, $_.TimeoutMinutes })
    $level = if ($dailyMismatches.Count -eq 0 -and $weeklyMismatches.Count -eq 0) { 'INFO' } else { 'WARN' }
    $details = @()
    if ($keptExceptions.Count -gt 0) { $details += "intentional exceptions: $($keptExceptions -join ', ')" }
    if ($dailyMismatches.Count -gt 0) { $details += "daily mismatch: $(@($dailyMismatches.Name) -join ', ')" }
    if ($weeklyMismatches.Count -gt 0) { $details += "weekly mismatch: $(@($weeklyMismatches.Name) -join ', ')" }
    $suffix = if ($details.Count -gt 0) { "; $($details -join '; ')" } else { '' }
    Write-OrchestratorLog -Message ("Timeout policy audit: dailyOnce={0}, expected=1380 min, mismatches={1}; weeklyOnce={2}, expected=8640 min, mismatches={3}{4}." -f $dailyOnce.Count, $dailyMismatches.Count, $weeklyOnce.Count, $weeklyMismatches.Count, $suffix) -Level $level
}

function Update-JobsManifestIfChanged {
    if (-not (Test-Path -LiteralPath $script:Settings.JobsManifestPath)) {
        Write-OrchestratorLog -Message ("Jobs manifest disappeared: {0}; keeping the last valid manifest in memory." -f $script:Settings.JobsManifestPath) -Level WARN
        return
    }
    $writeTime = (Get-Item -LiteralPath $script:Settings.JobsManifestPath).LastWriteTimeUtc
    if ($writeTime -eq $script:Manifest.FileWriteTimeUtc) { return }
    try {
        $newManifest = Read-JobsManifest -Path $script:Settings.JobsManifestPath
        $script:Manifest = $newManifest
        $script:ElectionRebalanceRequested = $true
        Write-OrchestratorLog -Message ("Jobs manifest reloaded ({0} jobs); an explicit election rebalance is requested." -f $newManifest.OrderedJobs.Count)
        Write-OrchestratorTimeoutPolicySummary
        Write-ServerAllowlistSummary
        Initialize-NewJobStates
    }
    catch {
        $message = $_.Exception.Message
        Write-OrchestratorLog -Message ("Jobs manifest reload rejected; the last valid manifest stays in effect. {0}" -f $message) -Level ERROR
        $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:#D13438;'>Invalid jobs manifest rejected</h2>
<p>The orchestrator keeps running with the last valid manifest.</p>
<pre style='background-color:#F5F5F5;border:1px solid #DDDDDD;padding:8px;font-family:Consolas,monospace;font-size:12px;'>$(ConvertTo-HtmlText -Text $message)</pre>
</body></html>
"@
        Send-OrchestratorMail -Subject "[SmartM365 Orchestrator][$Tenant] Invalid jobs manifest rejected" -HtmlBody $body -IsError | Out-Null
        # Remember the rejected write time so the error is not repeated every tick.
        $script:Manifest.FileWriteTimeUtc = $writeTime
    }
}

# ==========================================================
# State file
# ==========================================================
function Read-OrchestratorState {
    if (Get-SmartM365JsonReadPath $script:Settings.StatePath -Optional) {
        try {
            $state = ConvertTo-SmartM365OrchestratorHashtable (Read-SmartM365JsonDocument $script:Settings.StatePath).Document
            if ($state -is [hashtable] -and $state.ContainsKey('Jobs')) { return $state }
            throw 'State file has an unexpected shape; existing state preserved.'
        }
        catch {
            throw "Failed to read state file '$($script:Settings.StatePath)'; existing state preserved: $($_.Exception.Message)"
        }
    }
    return @{
        SchemaVersion = 1
        LastDailySummaryDate = ''
        Jobs = @{}
    }
}

function Save-OrchestratorState {
    $script:State['UpdatedUtc'] = (Get-Date).ToUniversalTime().ToString('o')
    try {
        Write-FileAtomically -Path $script:Settings.StatePath -Content ($script:State | ConvertTo-Json -Depth 10)
        if (-not $script:StatePersistenceHealthy) {
            Write-OrchestratorLog -Message ("State persistence recovered after {0} failed write(s); new job launches are enabled again." -f $script:StatePersistenceFailureCount)
        }
        $script:StatePersistenceHealthy = $true
        $script:StatePersistenceFailureCount = 0
        $script:StatePersistenceLastError = ''
        $script:LastStatePersistenceWarningUtc = [datetime]::MinValue
    }
    catch {
        $script:StatePersistenceHealthy = $false
        $script:StatePersistenceFailureCount = [int]$script:StatePersistenceFailureCount + 1
        $script:StatePersistenceLastError = $_.Exception.Message
        $now = Get-Date
        if ($script:LastStatePersistenceWarningUtc -eq [datetime]::MinValue -or ($now - $script:LastStatePersistenceWarningUtc).TotalMinutes -ge 5) {
            $script:LastStatePersistenceWarningUtc = $now
            Write-OrchestratorLog -Message ("State persistence unavailable after {0} second(s) of UNC write retries; the scheduler remains alive but new job launches are paused. Path: {1}. Error: {2}" -f $script:Settings.AtomicWriteRetrySeconds, $script:Settings.StatePath, $script:StatePersistenceLastError) -Level ERROR
        }
    }
}

function Test-OrchestratorStatePersistenceReady {
    if ($script:StatePersistenceHealthy) { return $true }
    Save-OrchestratorState
    return [bool]$script:StatePersistenceHealthy
}

function Get-JobState {
    param([Parameter(Mandatory = $true)][string]$JobName)

    if (-not $script:State.Jobs.ContainsKey($JobName)) {
        $script:State.Jobs[$JobName] = @{
            LastScheduledOccurrence = $null
            LastRunStart = $null
            LastRunEnd = $null
            LastStatus = ''
            LastExitCode = $null
            RetryCount = 0
            Running = $null
            PendingRetry = $null
        }
    }
    return $script:State.Jobs[$JobName]
}

# ==========================================================
# Schedule computation
# ==========================================================
function Get-JobOccurrencesInWindow {
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][datetime]$WindowStart,
        [Parameter(Mandatory = $true)][datetime]$WindowEnd
    )

    $result = New-Object System.Collections.Generic.List[datetime]
    if ($WindowStart -gt $WindowEnd) { return $result }
    $schedule = $Job.Schedule
    $day = $WindowStart.Date
    while ($day -le $WindowEnd.Date) {
        $dayApplies = $false
        if ($schedule.Type -eq 'Daily') { $dayApplies = $true }
        elseif ($schedule.Type -eq 'Weekly') { $dayApplies = ($schedule.DaysOfWeek -contains $day.DayOfWeek.ToString()) }
        if ($dayApplies) {
            foreach ($t in $schedule.Times) {
                $ts = [TimeSpan]::ParseExact($t, 'hh\:mm', [System.Globalization.CultureInfo]::InvariantCulture)
                $occurrence = $day.Add($ts)
                if ($occurrence -ge $WindowStart -and $occurrence -le $WindowEnd) { $result.Add($occurrence) }
            }
        }
        $day = $day.AddDays(1)
    }
    $result.Sort()
    return $result
}

function Get-DueOccurrence {
    # Returns the most recent occurrence <= Now that is newer than the last handled one.
    param(
        [Parameter(Mandatory = $true)]$Job,
        [AllowNull()]$LastOccurrence,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $windowStart = $Now.Date.AddDays(-8)
    if ($null -ne $LastOccurrence) { $windowStart = ([datetime]$LastOccurrence).AddSeconds(1) }
    $occurrences = Get-JobOccurrencesInWindow -Job $Job -WindowStart $windowStart -WindowEnd $Now
    if ($occurrences.Count -eq 0) { return $null }
    return $occurrences[$occurrences.Count - 1]
}

function Get-MaintenanceCatchUpOccurrence {
    param([Parameter(Mandatory)]$Job, [Parameter(Mandatory)][hashtable]$State,
        [Parameter(Mandatory)]$Control, [switch]$ReadOnly)
    if ($Control.Enabled -or -not $Job.Enabled) { return $null }
    foreach ($window in @($Control.CatchUpWindows)) {
        $revision = [long]$window.Revision
        $currentRevision = if ($State.ContainsKey('MaintenanceCatchUpRevision')) { [long]$State.MaintenanceCatchUpRevision } else { -1L }
        if ($currentRevision -gt $revision) { continue }
        $snapshot = @($window.Jobs | Where-Object { [string]$_.Name -eq [string]$Job.Name })
        if ($snapshot.Count -ne 1) { continue }
        $scheduledJob = [pscustomobject]@{ Schedule = $snapshot[0].Schedule }
        $from = ([datetimeoffset]::Parse($window.FromUtc)).LocalDateTime
        $through = ([datetimeoffset]::Parse($window.ThroughUtc)).LocalDateTime
        if ($currentRevision -lt $revision) {
            if (-not $ReadOnly) {
                $State.MaintenanceCatchUpRevision = $revision
                $State.MaintenanceCatchUpLastOccurrence = ''
                Save-OrchestratorState
            }
            $last = $null
        }
        else { $last = ConvertFrom-StateTime -Text ([string]$State.MaintenanceCatchUpLastOccurrence) }
        $windowStart = if ($null -ne $last -and $last -ge $from) { $last.AddTicks(1) } else { $from }
        if ($windowStart -gt $through) { continue }
        $occurrences = @(Get-JobOccurrencesInWindow -Job $scheduledJob -WindowStart $windowStart -WindowEnd $through)
        if ($occurrences.Count -gt 0) { return $occurrences[0] }
        if (-not $ReadOnly) {
            $State.MaintenanceCatchUpLastOccurrence = ConvertTo-StateTime -Value $through
            Save-OrchestratorState
        }
    }
    return $null
}

function Complete-MaintenanceCatchUpOccurrence {
    param([Parameter(Mandatory)][hashtable]$State, [Parameter(Mandatory)][datetime]$Occurrence)
    $State.MaintenanceCatchUpLastOccurrence = ConvertTo-StateTime -Value $Occurrence
    Save-OrchestratorState
}

function Find-OrchestratorPeerMaintenanceCoverage {
    param([Parameter(Mandatory=$true)][string]$JobName,
          [Parameter(Mandatory=$true)][long]$Revision,
          [Parameter(Mandatory=$true)][datetime]$Occurrence)
    # Each cursor is persisted after a launch or a terminal admission decision.
    # Unlike short-lived occurrence claims, server state survives claim retention.
    # A later revision is reached only after preceding windows were traversed.
    $root = [string]$script:Settings.SharedDataFolderPath
    foreach ($directory in @(Get-ChildItem -LiteralPath $root -Directory -ErrorAction Stop)) {
        if ($directory.Name -ieq $env:COMPUTERNAME) { continue }
        $base = Join-Path $directory.FullName 'Orchestrator-State.json'
        $path = Get-SmartM365JsonReadPath $base -Optional
        if (-not $path) { continue }
        try {
            $document = ConvertTo-SmartM365OrchestratorHashtable (Read-OrchestratorSharedJsonDocument -Path $path)
            if ($document -isnot [hashtable] -or $document.Jobs -isnot [hashtable]) { throw 'Invalid peer state.' }
            if (-not $document.Jobs.ContainsKey($JobName)) { continue }
            $jobState = $document.Jobs[$JobName]
            if ($jobState -isnot [hashtable] -or -not $jobState.ContainsKey('MaintenanceCatchUpRevision')) { continue }
            $peerRevision = [long]$jobState.MaintenanceCatchUpRevision
            if ($peerRevision -gt $Revision) { return [pscustomobject]@{Server=$directory.Name;Revision=$peerRevision} }
            if ($peerRevision -ne $Revision -or -not $jobState.ContainsKey('MaintenanceCatchUpLastOccurrence')) { continue }
            $last = ConvertFrom-StateTime -Text ([string]$jobState.MaintenanceCatchUpLastOccurrence)
            if ($null -ne $last -and $last -ge $Occurrence) { return [pscustomobject]@{Server=$directory.Name;Revision=$peerRevision} }
        } catch { throw "Cannot safely read peer maintenance progress at '$path': $($_.Exception.Message)" }
    }
    return $null
}

function Get-OrchestratorSharedDependencyStatus {
    param([Parameter(Mandatory)]$Job,[Parameter(Mandatory)][datetime]$Now)
    # The latest scheduled occurrence can also be satisfied by a later manual recovery run.
    $expected = Get-LatestPastOccurrence -Job $Job -Now $Now
    if ($null -eq $expected) { return 'Waiting' }
    try { $record = Get-SmartM365OrchestratorOccurrenceClaim -ClaimsRootPath $script:Settings.ElectionClaimsPath -JobName $Job.Name -Occurrence $expected }
    catch {
        # A peer still replacing the claim after the module retries: wait for the next tick
        # instead of stopping the resident scheduler (1.5.92). Invalid claims still throw.
        if (-not (Test-SmartM365OrchestratorFileLockError -Exception $_.Exception)) { throw }
        Write-OrchestratorLog -Message ("Dependency {0}: its shared claim is still locked by another server after retries; dependents wait for the next tick: {1}" -f $Job.Name, $_.Exception.Message) -Level WARNING
        return 'Waiting'
    }
    $status = 'Waiting'
    if ($null -ne $record -and $null -ne $record.Claim) {
        $claim = $record.Claim
        if ([string]$claim.JobName -ne [string]$Job.Name -or
            ([datetime]$claim.OccurrenceUtc).ToUniversalTime() -ne $expected.ToUniversalTime()) {
            throw 'Dependency claim identity or scheduled occurrence mismatch.'
        }
        if ([string]$claim.Status -in @('Success','CompletedWithWarnings')) { $status = 'Ready' }
        elseif ([string]$claim.Status -in @('Failed','TimedOut','Interrupted','Cancelled')) { $status = 'Failed' }
    }
    if ($status -eq 'Failed' -or $null -eq $record -or $null -eq $record.Claim) {
        $laterStatus = Get-OrchestratorLaterDependencyClaimStatus -Job $Job -ExpectedOccurrence $expected -Now $Now
        if ($null -ne $laterStatus) { $status = $laterStatus }
        elseif ($null -eq $record -or $null -eq $record.Claim) {
            if (Test-OrchestratorOccurrenceCoveredByOverlap -Job $Job -ExpectedOccurrence $expected -Now $Now) { $status = 'Ready' }
        }
    }
    if ($status -eq 'Ready') {
        if ($Job.PSObject.Properties['ConcurrencyKey'] -and $Job.ConcurrencyKey) {
            $lease = Get-SmartM365OrchestratorConcurrencyLease -LeasesRootPath $script:Settings.ConcurrencyLeasesPath -ConcurrencyKey $Job.ConcurrencyKey
            if ($null -ne $lease -and $null -ne $lease.Lease -and [string]$lease.Lease.JobName -eq [string]$Job.Name) { return 'Waiting' }
        }
    }
    return $status
}

function Get-OrchestratorLaterDependencyClaimStatus {
    param([Parameter(Mandatory)]$Job,[Parameter(Mandatory)][datetime]$ExpectedOccurrence,[Parameter(Mandatory)][datetime]$Now)
    $expectedUtc = $ExpectedOccurrence.ToUniversalTime()
    $nowUtc = $Now.ToUniversalTime()
    $folder = Join-Path $script:Settings.ElectionClaimsPath ([string]$Job.Name)
    if (-not (Test-Path -LiteralPath $folder -PathType Container)) { return $null }
    $occurrences = @(Get-ChildItem -LiteralPath $folder -File -ErrorAction Stop |
        ForEach-Object { Get-OrchestratorClaimOccurrenceUtc -FileName $_.Name } |
        Where-Object { $null -ne $_ -and $_ -gt $expectedUtc -and $_ -le $nowUtc } |
        Sort-Object -Unique -Descending)
    if ($occurrences.Count -eq 0) { return $null }
    $record = Get-SmartM365OrchestratorOccurrenceClaim -ClaimsRootPath $script:Settings.ElectionClaimsPath -JobName $Job.Name -Occurrence $occurrences[0]
    if ($null -eq $record -or $null -eq $record.Claim) { return 'Waiting' }
    $claim = $record.Claim
    $claimOccurrenceUtc = ConvertTo-OrchestratorUtcTime -Value $claim.OccurrenceUtc
    # Claim filenames retain milliseconds; claim JSON retains finer DateTime ticks.
    $fileStamp = $occurrences[0].ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture)
    if ([string]$claim.JobName -ne [string]$Job.Name -or
        $null -eq $claimOccurrenceUtc -or
        $claimOccurrenceUtc.UtcDateTime.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture) -cne $fileStamp) {
        throw 'Later dependency claim identity or occurrence mismatch.'
    }
    $created = ConvertTo-OrchestratorUtcTime -Value $claim.CreatedAtUtc
    $updated = ConvertTo-OrchestratorUtcTime -Value $claim.UpdatedAtUtc
    if ($null -eq $created -or $null -eq $updated -or $created.UtcDateTime -lt $expectedUtc -or
        $updated.UtcDateTime -lt $created.UtcDateTime -or $updated.UtcDateTime -gt $nowUtc) { return 'Waiting' }
    if ([string]$claim.Status -in @('Success','CompletedWithWarnings')) { return 'Ready' }
    if ([string]$claim.Status -in @('Failed','TimedOut','Interrupted','Cancelled')) { return 'Failed' }
    return 'Waiting'
}

function Test-OrchestratorOccurrenceCoveredByOverlap {
    # The overlap guard skips an occurrence while the previous run is still in progress, so the
    # skipped occurrence never gets a claim. That previous run covers it when its claim was created
    # before the occurrence time and finished with success after it.
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][datetime]$ExpectedOccurrence,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $expectedUtc = $ExpectedOccurrence.ToUniversalTime()
    $cacheKey = 'overlap|{0}|{1}' -f $Job.Name, $expectedUtc.ToString('o')
    if ($script:DependencyFreshCache.ContainsKey($cacheKey) -and $Now -lt $script:DependencyFreshCache[$cacheKey].Until) {
        return [bool]$script:DependencyFreshCache[$cacheKey].Status
    }
    $script:DependencyFreshCache[$cacheKey] = @{ Status = $false; Until = $Now.AddMinutes(2) }

    $jobFolder = Join-Path -Path $script:Settings.ElectionClaimsPath -ChildPath ([string]$Job.Name)
    if (-not (Test-Path -LiteralPath $jobFolder -PathType Container)) { return $false }
    # The immediately preceding claim is the candidate; a late start (catch-up, retry) is allowed,
    # the creation and completion times below decide whether it was in progress.
    $windowStartUtc = $expectedUtc.AddDays(-8)
    $stamps = @(Get-ChildItem -LiteralPath $jobFolder -File -Force -ErrorAction Stop |
        ForEach-Object {
            $occurrenceUtc = Get-OrchestratorClaimOccurrenceUtc -FileName $_.Name
            if ($null -ne $occurrenceUtc -and $occurrenceUtc -ge $windowStartUtc -and $occurrenceUtc -lt $expectedUtc) { $_.Name.Substring(0, 19) }
        } |
        Sort-Object -Unique -Descending)
    if ($stamps.Count -eq 0) { return $false }

    # The most recent earlier occurrence is the run that was in progress, if any.
    $claimPath = Join-Path -Path $jobFolder -ChildPath ($stamps[0] + '.json')
    if (-not (Get-SmartM365JsonReadPath $claimPath -Optional)) { return $false }
    try { $claim = (Read-SmartM365JsonDocument $claimPath).Document }
    catch { return $false }
    if ([string]$claim.JobName -ne [string]$Job.Name -or [string]$claim.Status -notin @('Success', 'CompletedWithWarnings')) { return $false }
    $startedUtc = ConvertTo-OrchestratorUtcTime -Value $claim.CreatedAtUtc
    $completedUtc = ConvertTo-OrchestratorUtcTime -Value $claim.UpdatedAtUtc
    if ($null -eq $startedUtc -or $null -eq $completedUtc) { return $false }
    $covered = $startedUtc.UtcDateTime -lt $expectedUtc -and $completedUtc.UtcDateTime -ge $expectedUtc
    if ($covered) { $script:DependencyFreshCache[$cacheKey] = @{ Status = $true; Until = $Now.AddMinutes(10) } }
    return $covered
}

function Get-OrchestratorOccurrenceCoveredByLaterClaim {
    # A due elected occurrence is already covered when the cluster holds a successful claim for a
    # newer occurrence, or one started at or after the due occurrence (late catch-up, forced run).
    # Unreadable or inconsistent claims never cover: the occurrence then runs as before.
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][datetime]$ExpectedOccurrence,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $expectedUtc = $ExpectedOccurrence.ToUniversalTime()
    $nowUtc = $Now.ToUniversalTime()
    $cacheKey = 'covered-later|{0}|{1}' -f $Job.Name, $expectedUtc.ToString('o')
    if ($script:DependencyFreshCache.ContainsKey($cacheKey) -and $Now -lt $script:DependencyFreshCache[$cacheKey].Until) {
        return $script:DependencyFreshCache[$cacheKey].Status
    }
    $script:DependencyFreshCache[$cacheKey] = @{ Status = $null; Until = $Now.AddMinutes(2) }

    $jobFolder = Join-Path -Path $script:Settings.ElectionClaimsPath -ChildPath ([string]$Job.Name)
    if (-not (Test-Path -LiteralPath $jobFolder -PathType Container)) { return $null }
    # The same occurrence is handled by the peer claim check; older occurrences only count when
    # their run started at or after the due occurrence.
    $expectedStamp = $expectedUtc.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture)
    $windowStartUtc = $expectedUtc.AddDays(-8)
    $stamps = @(Get-ChildItem -LiteralPath $jobFolder -File -Force -ErrorAction Stop |
        ForEach-Object {
            $occurrenceUtc = Get-OrchestratorClaimOccurrenceUtc -FileName $_.Name
            if ($null -ne $occurrenceUtc -and $occurrenceUtc -ge $windowStartUtc -and $occurrenceUtc -le $nowUtc) { $_.Name.Substring(0, 19) }
        } |
        Where-Object { $_ -cne $expectedStamp } |
        Sort-Object -Unique -Descending)

    foreach ($stamp in $stamps) {
        $claimPath = Join-Path -Path $jobFolder -ChildPath ($stamp + '.json')
        if (-not (Get-SmartM365JsonReadPath $claimPath -Optional)) { continue }
        try { $claim = (Read-SmartM365JsonDocument $claimPath).Document }
        catch { continue }
        if ([string]$claim.JobName -ne [string]$Job.Name -or [string]$claim.Status -notin @('Success', 'CompletedWithWarnings')) { continue }
        $claimOccurrenceUtc = ConvertTo-OrchestratorUtcTime -Value $claim.OccurrenceUtc
        $startedUtc = ConvertTo-OrchestratorUtcTime -Value $claim.CreatedAtUtc
        $completedUtc = ConvertTo-OrchestratorUtcTime -Value $claim.UpdatedAtUtc
        if ($null -eq $claimOccurrenceUtc -or $null -eq $startedUtc -or $null -eq $completedUtc) { continue }
        if ($claimOccurrenceUtc.UtcDateTime.ToString('yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture) -cne $stamp) { continue }
        if ($completedUtc.UtcDateTime -lt $startedUtc.UtcDateTime -or $completedUtc.UtcDateTime -gt $nowUtc) { continue }
        if ($claimOccurrenceUtc.UtcDateTime -gt $expectedUtc -or $startedUtc.UtcDateTime -ge $expectedUtc) {
            $coverage = [pscustomobject]@{
                Occurrence = $claimOccurrenceUtc.LocalDateTime
                Started = $startedUtc.LocalDateTime
                Status = [string]$claim.Status
                OwnerServer = if ($claim.PSObject.Properties['OwnerServer']) { [string]$claim.OwnerServer } else { 'unknown' }
            }
            $script:DependencyFreshCache[$cacheKey] = @{ Status = $coverage; Until = $Now.AddMinutes(10) }
            return $coverage
        }
    }
    return $null
}

function Get-LatestPastOccurrence {
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $occurrences = Get-JobOccurrencesInWindow -Job $Job -WindowStart $Now.Date.AddDays(-8) -WindowEnd $Now
    if ($occurrences.Count -eq 0) { return $null }
    return $occurrences[$occurrences.Count - 1]
}

function Get-OrchestratorDependencyMaxAge {
    # Longest gap between two scheduled occurrences plus 2 hours: about 3 h for hourly, 26 h for
    # once-daily and 170 h for once-weekly dependencies. A positive override is a floor, so it can
    # relax slow or unreliable dependencies without making a weekly dependency stale.
    param(
        [Parameter(Mandatory = $true)]$DependencyJob,
        [int]$OverrideHours = 0,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $occurrences = @(Get-JobOccurrencesInWindow -Job $DependencyJob -WindowStart $Now.Date.AddDays(-15) -WindowEnd $Now)
    $maxGapHours = 24.0
    if ($occurrences.Count -ge 2) {
        $maxGapHours = 0.0
        for ($index = 1; $index -lt $occurrences.Count; $index++) {
            $gapHours = ($occurrences[$index] - $occurrences[$index - 1]).TotalHours
            if ($gapHours -gt $maxGapHours) { $maxGapHours = $gapHours }
        }
    }
    return [math]::Max(($maxGapHours + 2.0), [double][math]::Max(0, $OverrideHours))
}

function Get-OrchestratorFormerJobNames {
    # Former names of a job from the template RenamedJobs map (read once per orchestrator start, 1.5.98).
    param([Parameter(Mandatory = $true)][string]$JobName)
    if ($null -eq $script:FormerJobNamesByJob) {
        $map = @{}
        try {
            $templatePath = if ($PSScriptRoot) { Join-Path -Path $PSScriptRoot -ChildPath 'Orchestrator-Jobs.json.template' } else { '' }
            if ($templatePath -and (Test-Path -LiteralPath $templatePath -PathType Leaf)) {
                $template = Read-SmartM365OrchestratorJson -Path $templatePath
                if ($template.PSObject.Properties['RenamedJobs'] -and $null -ne $template.RenamedJobs) {
                    foreach ($property in @($template.RenamedJobs.PSObject.Properties)) {
                        $oldName = ([string]$property.Name).Trim(); $newName = ([string]$property.Value).Trim()
                        if (-not $oldName -or -not $newName -or $oldName -ieq $newName) { continue }
                        if (-not $map.ContainsKey($newName)) { $map[$newName] = [Collections.Generic.List[string]]::new() }
                        $map[$newName].Add($oldName) | Out-Null
                    }
                }
            }
        }
        catch { Write-OrchestratorLog -Message ("Former job names could not be read from the template: {0}" -f $_.Exception.Message) -Level WARN }
        $script:FormerJobNamesByJob = $map
    }
    if ($script:FormerJobNamesByJob.ContainsKey($JobName)) { return @($script:FormerJobNamesByJob[$JobName]) }
    return @()
}

function Get-OrchestratorDependencyFreshStatus {
    # FreshSuccess accepts a recent successful claim or a qualified producer receipt.
    param(
        [Parameter(Mandatory = $true)]$DependencyJob,
        [Parameter(Mandatory = $true)][double]$MaxAgeHours,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    # Pinned jobs have no elected claims. Never let a cached receipt hide an active remote run.
    if ($DependencyJob.AssignmentMode -eq 'Pinned') {
        return (Get-SmartM365OrchestratorPinnedDependencyReadiness -SharedDataFolderPath $script:Settings.SharedDataFolderPath `
            -Job $DependencyJob -Now $Now -MaxAgeHours $MaxAgeHours -ProfileKey ([string]$global:SmartM365ProfileKey) `
            -HeartbeatStaleMinutes $script:Settings.PeerHeartbeatStaleMinutes).State
    }
    # Evaluated every tick while a dependent waits: cache results to limit shared-storage reads.
    $cacheKey = '{0}|{1}' -f $DependencyJob.Name, $MaxAgeHours
    if ($script:DependencyFreshCache.ContainsKey($cacheKey) -and $Now -lt $script:DependencyFreshCache[$cacheKey].Until) {
        return $script:DependencyFreshCache[$cacheKey].Status
    }
    $script:DependencyFreshCache[$cacheKey] = @{ Status = 'Waiting'; Until = $Now.AddMinutes(2) }

    $receiptUtc = Get-SmartM365OrchestratorFreshProducerReceipt -SharedDataFolderPath $script:Settings.SharedDataFolderPath -Job $DependencyJob -TenantKey ([string]$global:SmartM365TenantKey) -Now $Now -MaxAgeHours $MaxAgeHours
    if ($null -ne $receiptUtc) {
        $readyUntil = $Now.AddMinutes(10)
        $expiresAt = ([datetime]$receiptUtc).AddHours($MaxAgeHours).ToLocalTime()
        if ($expiresAt -lt $readyUntil) { $readyUntil = $expiresAt }
        $script:DependencyFreshCache[$cacheKey] = @{ Status = 'Ready'; Until = $readyUntil }
        return 'Ready'
    }

    $nowUtc = $Now.ToUniversalTime()
    $freshnessCutoffUtc = $nowUtc.AddHours(-1 * $MaxAgeHours)
    # A claim's occurrence precedes its completion by at most the job timeout.
    $occurrenceCutoffUtc = $freshnessCutoffUtc.AddMinutes(-1 * [math]::Max(0, [int]$DependencyJob.TimeoutMinutes))
    # Claims of a renamed job stay under its former names (template RenamedJobs); they count too (1.5.98).
    $claimJobNames = @([string]$DependencyJob.Name) + @(Get-OrchestratorFormerJobNames -JobName ([string]$DependencyJob.Name))
    foreach ($claimJobName in $claimJobNames) {
        $jobFolder = Join-Path -Path $script:Settings.ElectionClaimsPath -ChildPath $claimJobName
        if (-not (Test-Path -LiteralPath $jobFolder -PathType Container)) { continue }
        $stamps = @(Get-ChildItem -LiteralPath $jobFolder -File -Force -ErrorAction Stop |
            ForEach-Object {
                $occurrenceUtc = Get-OrchestratorClaimOccurrenceUtc -FileName $_.Name
                if ($null -ne $occurrenceUtc -and $occurrenceUtc -ge $occurrenceCutoffUtc -and $occurrenceUtc -le $nowUtc) { $_.Name.Substring(0, 19) }
            } |
            Sort-Object -Unique -Descending)

        foreach ($stamp in $stamps) {
            $claimPath = Join-Path -Path $jobFolder -ChildPath ($stamp + '.json')
            if (-not (Get-SmartM365JsonReadPath $claimPath -Optional)) { continue }
            try { $claim = (Read-SmartM365JsonDocument $claimPath).Document }
            catch { continue }
            if ([string]$claim.JobName -ne $claimJobName -or [string]$claim.Status -notin @('Success', 'CompletedWithWarnings')) { continue }
            $completedUtc = ConvertTo-OrchestratorUtcTime -Value $claim.UpdatedAtUtc
            if ($null -eq $completedUtc) { continue }
            if ($completedUtc.UtcDateTime -ge $freshnessCutoffUtc) {
                $readyUntil = $Now.AddMinutes(10)
                $expiresAt = $completedUtc.UtcDateTime.AddHours($MaxAgeHours).ToLocalTime()
                if ($expiresAt -lt $readyUntil) { $readyUntil = $expiresAt }
                $script:DependencyFreshCache[$cacheKey] = @{ Status = 'Ready'; Until = $readyUntil }
                return 'Ready'
            }
        }
    }
    return 'Waiting'
}

function Get-OrchestratorDependencyActivity {
    # FreshSuccess never releases a downstream occurrence while a dependency that should have finished
    # before it is still running or awaiting a retry, even if an older success is fresh.
    param(
        [Parameter(Mandatory = $true)]$DependencyJob,
        [Parameter(Mandatory = $true)][datetime]$DownstreamOccurrence,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $scriptName = [IO.Path]::GetFileName([string]$DependencyJob.ScriptPath)
    # A script shared by several jobs has one run state that cannot identify the running job.
    $sharedScript = @($script:Manifest.OrderedJobs | Where-Object { $_.Enabled -and [IO.Path]::GetFileName([string]$_.ScriptPath) -ieq $scriptName }).Count -gt 1
    $runState = if ($sharedScript) { $null } else { Get-SmartM365OrchestratorSourceRunState -SharedDataFolderPath $script:Settings.SharedDataFolderPath -Job $DependencyJob }
    return Get-SmartM365OrchestratorDependencyActivity -ClaimsRootPath $script:Settings.ElectionClaimsPath -DependencyJob $DependencyJob `
        -DownstreamOccurrence $DownstreamOccurrence -Now $Now -LatestPastOccurrence (Get-LatestPastOccurrence -Job $DependencyJob -Now $Now) `
        -ClaimGraceMinutes $script:Settings.ElectionClaimGraceMinutes -RunState $runState
}

# ==========================================================
# Job-runs CSV (daily file, atomic writes)
# ==========================================================
function Get-JobRunsCsvPath {
    return Join-Path -Path $script:Settings.JobRunsFolderPath -ChildPath ("Orchestrator_JobRuns_{0}.csv" -f (Get-Date).ToString('yyyyMMdd'))
}

function ConvertTo-CsvField {
    param([AllowNull()][AllowEmptyString()][string]$Value)
    if ($null -eq $Value) { $Value = '' }
    return '"{0}"' -f $Value.Replace('"', '""')
}

function Add-JobRunCsvRow {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [AllowNull()]$ScheduledTime,
        [AllowNull()]$StartTime,
        [AllowNull()]$EndTime,
        [AllowNull()]$DurationSec,
        [AllowNull()]$ExitCode,
        [Parameter(Mandatory = $true)][string]$Status,
        [int]$RetryCount = 0,
        [string]$LogPath = ''
    )

    $format = 'yyyy-MM-dd HH:mm:ss'
    $scheduledText = ''
    if ($null -ne $ScheduledTime) { $scheduledText = ([datetime]$ScheduledTime).ToString($format) }
    $startText = ''
    if ($null -ne $StartTime) { $startText = ([datetime]$StartTime).ToString($format) }
    $endText = ''
    if ($null -ne $EndTime) { $endText = ([datetime]$EndTime).ToString($format) }
    $durationText = ''
    if ($null -ne $DurationSec) { $durationText = [string][int]$DurationSec }
    $exitText = ''
    if ($null -ne $ExitCode) { $exitText = [string]$ExitCode }

    $fields = @($JobName, $scheduledText, $startText, $endText, $durationText, $exitText, $Status, [string]$RetryCount, $LogPath)
    $line = (($fields | ForEach-Object { ConvertTo-CsvField -Value $_ }) -join ',')
    $csvPath = Get-JobRunsCsvPath
    $header = '"JobName","ScheduledTime","StartTime","EndTime","DurationSec","ExitCode","Status","RetryCount","LogPath"'
    $content = ''
    if (Test-Path -LiteralPath $csvPath) {
        $content = [System.IO.File]::ReadAllText($csvPath)
        if ($content.Length -gt 0 -and -not $content.EndsWith("`n")) { $content += [Environment]::NewLine }
    }
    else {
        $content = $header + [Environment]::NewLine
    }
    $content += $line + [Environment]::NewLine
    Write-FileAtomically -Path $csvPath -Content $content
}

# ==========================================================
# Orchestrator lifecycle runs CSV (shared per tenant)
# ==========================================================
function Get-OrchestratorRunMode {
    if ($DryRun) { return 'DryRun' }
    if ($Once) { return 'Once' }
    return 'Resident'
}

function Get-OrchestratorRunUserName {
    try {
        return [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    }
    catch {
        if (-not [string]::IsNullOrWhiteSpace($env:USERDOMAIN)) {
            return '{0}\{1}' -f $env:USERDOMAIN, $env:USERNAME
        }
        return [string]$env:USERNAME
    }
}

function Protect-OrchestratorRunText {
    param([AllowNull()][AllowEmptyString()][string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    $cleanText = (($Text -replace '[\r\n]+', ' ') -replace '\s{2,}', ' ').Trim()
    if ($cleanText.Length -gt 1000) { $cleanText = $cleanText.Substring(0, 1000) }
    return $cleanText
}

function Test-OrchestratorRunsCsvLockException {
    param([AllowNull()][Exception]$Exception)

    $current = $Exception
    while ($null -ne $current) {
        if ($current -is [System.IO.IOException] -or $current -is [UnauthorizedAccessException]) {
            return $true
        }
        $current = $current.InnerException
    }

    return $false
}

function Invoke-WithOrchestratorRunsCsvLock {
    param(
        [Parameter(Mandatory = $true)][scriptblock]$Action,
        [AllowEmptyCollection()][object[]]$ArgumentList = @(),
        [int]$TimeoutSeconds = 0,
        [int]$RetryDelayMilliseconds = 250
    )

    if ($TimeoutSeconds -le 0) {
        $TimeoutSeconds = 120
        if ($script:Settings -and $script:Settings.PSObject.Properties['OrchestratorRunsCsvLockTimeoutSeconds']) {
            $TimeoutSeconds = [int]$script:Settings.OrchestratorRunsCsvLockTimeoutSeconds
        }
    }

    $lockStream = $null
    $deadline = (Get-Date).AddSeconds([Math]::Max(1, $TimeoutSeconds))
    $lastException = $null
    $attempt = 0

    while ((Get-Date) -lt $deadline) {
        try {
            $lockStream = [System.IO.File]::Open(
                $script:Settings.OrchestratorRunsLockPath,
                [System.IO.FileMode]::OpenOrCreate,
                [System.IO.FileAccess]::ReadWrite,
                [System.IO.FileShare]::None
            )
            break
        }
        catch {
            $lastException = $_.Exception
            if (-not (Test-OrchestratorRunsCsvLockException -Exception $lastException)) { throw }
            $attempt++
            if (($attempt % 40) -eq 0) {
                Write-OrchestratorLog -Message ("Waiting for orchestrator-runs CSV lock: {0}" -f $script:Settings.OrchestratorRunsLockPath) -Level WARN
            }
            Start-Sleep -Milliseconds ([Math]::Max(50, $RetryDelayMilliseconds))
        }
    }

    if ($null -eq $lockStream) {
        $detail = if ($lastException) { $lastException.Message } else { 'timeout elapsed' }
        throw ("Could not acquire the orchestrator-runs CSV lock after {0}s: {1}. Last error: {2}" -f $TimeoutSeconds, $script:Settings.OrchestratorRunsLockPath, $detail)
    }

    try {
        & $Action @ArgumentList
    }
    finally {
        $lockStream.Dispose()
    }
}
function Read-OrchestratorRunsCsv {
    $csvPath = $script:Settings.OrchestratorRunsCsvPath
    if (-not (Test-Path -LiteralPath $csvPath)) { return @() }
    if ((Get-Item -LiteralPath $csvPath).Length -eq 0) { return @() }
    return @(Import-Csv -LiteralPath $csvPath)
}

function Write-OrchestratorRunsCsv {
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows)

    $columns = @(
        'RunId',
        'Tenant',
        'StartDateTime',
        'StartDateTimeUtc',
        'EndDateTime',
        'EndDateTimeUtc',
        'DurationSec',
        'Server',
        'User',
        'ProcessId',
        'OrchestratorVersion',
        'PowerShellVersion',
        'Mode',
        'Connect',
        'Status',
        'ExitCode',
        'StopReason',
        'ErrorMessage'
    )
    $csvLines = @($Rows | Select-Object -Property $columns | ConvertTo-Csv -NoTypeInformation)
    $content = ($csvLines -join [Environment]::NewLine) + [Environment]::NewLine
    Write-FileAtomically -Path $script:Settings.OrchestratorRunsCsvPath -Content $content
}

function Test-OrchestratorRunProcessActive {
    param(
        [Parameter(Mandatory = $true)][int]$ProcessId,
        [Parameter(Mandatory = $true)][string]$StartDateTime
    )

    try {
        $process = Get-Process -Id $ProcessId -ErrorAction Stop
        if ($process.ProcessName -notin @('pwsh', 'powershell')) { return $false }
        $expectedStart = ConvertFrom-StateTime -Text $StartDateTime
        if ($null -eq $expectedStart) { return $false }
        return [math]::Abs(($process.StartTime - $expectedStart).TotalSeconds) -le 5
    }
    catch {
        return $false
    }
}

function Add-OrchestratorRunTracking {
    $runId = [guid]::NewGuid().ToString()
    $startTime = $script:StartTime
    $detectedAt = (Get-Date).ToString('o')
    $server = [string]$env:COMPUTERNAME

    $action = {
        param($runId, $startTime, $detectedAt, $server)
        $rows = @(Read-OrchestratorRunsCsv)
        foreach ($row in $rows) {
            if ($row.Status -ne 'Running' -or $row.Tenant -ne $Tenant -or $row.Server -ne $server) { continue }
            $isActive = $false
            [int]$recordedPid = 0
            if ([int]::TryParse([string]$row.ProcessId, [ref]$recordedPid)) {
                $isActive = Test-OrchestratorRunProcessActive -ProcessId $recordedPid -StartDateTime ([string]$row.StartDateTime)
            }
            if ($isActive) { continue }

            $row.Status = 'Interrupted'
            $row.StopReason = 'UnexpectedStop'
            $row.ErrorMessage = "Detected at $detectedAt by a later orchestrator start; the recorded process is no longer running."
        }

        $rows += [pscustomobject][ordered]@{
            RunId = $runId
            Tenant = $Tenant
            StartDateTime = $startTime.ToString('o')
            StartDateTimeUtc = $startTime.ToUniversalTime().ToString('o')
            EndDateTime = ''
            EndDateTimeUtc = ''
            DurationSec = ''
            Server = $server
            User = Get-OrchestratorRunUserName
            ProcessId = [string]$PID
            OrchestratorVersion = $ScriptVersion
            PowerShellVersion = $PSVersionTable.PSVersion.ToString()
            Mode = Get-OrchestratorRunMode
            Connect = [string]$Connect.IsPresent
            Status = 'Running'
            ExitCode = ''
            StopReason = ''
            ErrorMessage = ''
        }
        Write-OrchestratorRunsCsv -Rows $rows
    }
    try {
        Invoke-WithOrchestratorRunsCsvLock -Action $action -ArgumentList @($runId, $startTime, $detectedAt, $server)
        $script:OrchestratorRunId = $runId
        $script:OrchestratorRunRegistered = $true
    }
    catch {
        Write-OrchestratorLog -Message ("Lifecycle run tracking skipped; orchestrator continues. {0}" -f $_.Exception.Message) -Level WARN
        $script:OrchestratorRunRegistered = $false
    }
}

function Complete-OrchestratorRunTracking {
    param(
        [Parameter(Mandatory = $true)][string]$Status,
        [Parameter(Mandatory = $true)][int]$ExitCode,
        [Parameter(Mandatory = $true)][string]$StopReason,
        [AllowNull()][AllowEmptyString()][string]$ErrorMessage = ''
    )

    if (-not $script:OrchestratorRunRegistered) { return }
    $endTime = Get-Date

    $action = {
        param($endTime, $Status, $ExitCode, $StopReason, $ErrorMessage, $RunId)
        $rows = @(Read-OrchestratorRunsCsv)
        $row = $rows | Where-Object { $_.RunId -eq $RunId } | Select-Object -First 1
        if ($null -eq $row) { throw "Orchestrator run '$RunId' was not found in the lifecycle CSV." }

        $startTime = ConvertFrom-StateTime -Text ([string]$row.StartDateTime)
        $row.EndDateTime = $endTime.ToString('o')
        $row.EndDateTimeUtc = $endTime.ToUniversalTime().ToString('o')
        if ($null -ne $startTime) {
            $row.DurationSec = [string][int][math]::Max(0, ($endTime - $startTime).TotalSeconds)
        }
        $row.Status = $Status
        $row.ExitCode = [string]$ExitCode
        $row.StopReason = $StopReason
        $row.ErrorMessage = Protect-OrchestratorRunText -Text $ErrorMessage
        Write-OrchestratorRunsCsv -Rows $rows
    }
    try {
        Invoke-WithOrchestratorRunsCsvLock -Action $action -ArgumentList @($endTime, $Status, $ExitCode, $StopReason, $ErrorMessage, $script:OrchestratorRunId)
    }
    catch {
        Write-OrchestratorLog -Message ("Lifecycle run completion update skipped. {0}" -f $_.Exception.Message) -Level WARN
    }
}

# ==========================================================
# Global lock and heartbeat
# ==========================================================
function Enter-OrchestratorLock {
    $lockPath = $script:Settings.LockPath
    $guard = $null
    $stream = $null
    try {
        # Keep this guard file; removing it would recreate the acquisition race.
        $guard = [IO.File]::Open($lockPath + '.guard', [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        if (Test-Path -LiteralPath $lockPath) {
            try {
                $existing = Get-Content -LiteralPath $lockPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
                if (-not $existing.PSObject.Properties['Pid'] -or [int]$existing.Pid -le 0) { throw 'Lock owner PID is invalid.' }
                $ownerProcess = $null
                try { $ownerProcess = Get-Process -Id ([int]$existing.Pid) -ErrorAction Stop }
                catch {
                    if ($_.FullyQualifiedErrorId -notlike 'NoProcessFoundForGivenId*') { throw }
                }
                if ($ownerProcess -and [string]::IsNullOrWhiteSpace([string]$ownerProcess.ProcessName)) { throw 'Process name is inaccessible.' }
                if ($ownerProcess -and $ownerProcess.ProcessName -eq 'pwsh') {
                    Write-OrchestratorLog -Message 'Another orchestrator process holds the resident lock.' -Level ERROR
                    return $false
                }
            }
            catch {
                Write-OrchestratorLog -Message 'Resident lock ownership could not be determined; leaving the existing lock unchanged.' -Level ERROR
                return $false
            }
            Remove-Item -LiteralPath $lockPath -Force -ErrorAction Stop
        }
        $stream = [IO.File]::Open($lockPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::Read)
        $payload = @{ Pid = $PID; StartTimeUtc = [Diagnostics.Process]::GetCurrentProcess().StartTime.ToUniversalTime().ToString('o'); ComputerName = $env:COMPUTERNAME } | ConvertTo-Json
        $bytes = [Text.Encoding]::UTF8.GetBytes($payload)
        $stream.Write($bytes, 0, $bytes.Length)
        $stream.Flush($true)
        $script:ResidentLockStream = $stream
        $script:ResidentLockGuard = $guard
        $stream = $null
        $guard = $null
        return $true
    }
    catch {
        Write-OrchestratorLog -Message ("Resident lock acquisition failed or is held by another instance: {0}" -f $_.Exception.Message) -Level ERROR
        return $false
    }
    finally {
        if ($null -ne $stream) { $stream.Dispose() }
        if ($null -ne $guard) { $guard.Dispose() }
    }
}

function Exit-OrchestratorLock {
    if (-not $script:LockOwned) { return }
    try {
        # The resident payload cannot be replaced while our stream is open.
        if ($null -ne $script:ResidentLockStream) {
            $script:ResidentLockStream.Dispose()
            $script:ResidentLockStream = $null
            if ($null -ne $script:ResidentLockGuard) {
                Remove-Item -LiteralPath $script:Settings.LockPath -Force -ErrorAction Stop
            }
        }
    }
    catch {
        Write-OrchestratorLog -Message ("Resident lock cleanup failed: {0}" -f $_.Exception.Message) -Level WARN
    }
    finally {
        if ($null -ne $script:ResidentLockGuard) {
            $script:ResidentLockGuard.Dispose()
            $script:ResidentLockGuard = $null
        }
        $script:LockOwned = $false
    }
}

function Test-OrchestratorProcessStartTime {
    param([Parameter(Mandatory)][datetime]$Actual,[Parameter(Mandatory)][datetime]$Expected)
    # CIM truncates native 100-nanosecond timestamps to microseconds.
    return [math]::Abs(($Actual.ToUniversalTime() - $Expected.ToUniversalTime()).Ticks) -le 9
}

function Get-OrchestratorLockOwner {
    if (-not (Test-Path -LiteralPath $script:Settings.LockPath)) { return $null }

    $ownerPid = 0
    $ownerStartTimeUtc = ''
    try {
        $existing = Get-Content -LiteralPath $script:Settings.LockPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        if ($existing.PSObject.Properties['Pid']) { $ownerPid = [int]$existing.Pid }
        if ($existing.PSObject.Properties['StartTimeUtc'] -and $existing.StartTimeUtc) { $ownerStartTimeUtc = ([datetime]$existing.StartTimeUtc).ToUniversalTime().ToString('o') }
    }
    catch {
        return $null
    }

    if ($ownerPid -le 0) { return $null }

    $process = Get-Process -Id $ownerPid -ErrorAction SilentlyContinue
    if (-not $process -or $process.ProcessName -ne 'pwsh') { return $null }

    $commandLine = ''
    try {
        $cim = Get-CimInstance -ClassName Win32_Process -Filter ("ProcessId={0}" -f $ownerPid) -ErrorAction Stop
        $commandLine = [string]$cim.CommandLine
    }
    catch { }

    if (-not $commandLine -or $commandLine -notmatch 'SmartM365-Inventory-Orchestrator\.ps1') { return $null }
    $tenantPattern = '(?i)(^|\s)-Tenant\s+[''\"]?{0}(?=[''\"\s]|$)' -f [regex]::Escape($Tenant)
    if ($commandLine -notmatch $tenantPattern) { return $null }
    if ($ownerStartTimeUtc -and -not (Test-OrchestratorProcessStartTime -Actual $process.StartTime -Expected ([datetime]$ownerStartTimeUtc))) { return $null }

    return [pscustomobject]@{
        Pid = $ownerPid
        StartTimeUtc = $process.StartTime.ToUniversalTime().ToString('o')
        Process = $process
        CommandLine = $commandLine
    }
}

function Get-OrchestratorScheduledTaskIdentity {
    return [pscustomobject]@{
        TaskPath = '\WCH\'
        TaskName = ('SmartM365 Inventory Orchestrator - {0}' -f $Tenant)
    }
}

function Get-OrchestratorProcessCandidate {
    $tenantPattern = '(?i)(^|\s)-Tenant\s+[''\"]?{0}(?=[''\"\s]|$)' -f [regex]::Escape($Tenant)
    try {
        $items = Get-CimInstance -ClassName Win32_Process -ErrorAction Stop | Where-Object {
            $_.CommandLine -and
            $_.Name -in @('pwsh.exe', 'powershell.exe') -and
            $_.CommandLine -match 'SmartM365-Inventory-Orchestrator\.ps1' -and
            $_.CommandLine -match $tenantPattern -and
            $_.ProcessId -ne $PID -and
            $_.CommandLine -notmatch '(?i)(^|\s)-Stop(\s|$)'
        }
        return $items
    }
    catch {
        Write-OrchestratorLog -Message ("Unable to enumerate orchestrator processes for stop diagnostics. {0}" -f $_.Exception.Message) -Level WARN
        throw
    }
}


function Test-OrchestratorScheduledTaskRunning {
    param([Parameter(Mandatory = $true)]$Task)

    $stateText = [string]$Task.State
    if ($stateText -eq 'Running') { return $true }

    try {
        return ([int]$Task.State -eq 4)
    }
    catch {
        return $false
    }
}
function Stop-OrchestratorScheduledTaskIfRunning {
    param(
        [string]$Reason = 'manual stop',
        [int]$WaitSeconds = 30
    )

    if (-not (Get-Command Get-ScheduledTask -ErrorAction SilentlyContinue) -or -not (Get-Command Stop-ScheduledTask -ErrorAction SilentlyContinue)) {
        Write-OrchestratorLog -Message "ScheduledTasks module cmdlets are not available; scheduled task stop skipped." -Level WARN
        return $false
    }

    $taskIdentity = Get-OrchestratorScheduledTaskIdentity
    $task = $null
    try {
        $task = Get-ScheduledTask -TaskPath $taskIdentity.TaskPath -TaskName $taskIdentity.TaskName -ErrorAction Stop
    }
    catch {
        Write-OrchestratorLog -Message ("Scheduled task not found; stop skipped. TaskPath={0}; TaskName={1}; {2}" -f $taskIdentity.TaskPath, $taskIdentity.TaskName, $_.Exception.Message) -Level WARN
        return $false
    }

    if (-not (Test-OrchestratorScheduledTaskRunning -Task $task)) {
        Write-OrchestratorLog -Message ("Scheduled task is not running; no Task Scheduler stop needed. TaskPath={0}; TaskName={1}; State={2}." -f $taskIdentity.TaskPath, $taskIdentity.TaskName, $task.State)
        return $true
    }

    Write-OrchestratorLog -Message ("Stopping scheduled task after {0}. TaskPath={1}; TaskName={2}; State={3}." -f $Reason, $taskIdentity.TaskPath, $taskIdentity.TaskName, $task.State) -Level WARN
    Write-Host ("Stopping scheduled task '{0}{1}' after {2}." -f $taskIdentity.TaskPath, $taskIdentity.TaskName, $Reason) -ForegroundColor Yellow

    try {
        Stop-ScheduledTask -TaskPath $taskIdentity.TaskPath -TaskName $taskIdentity.TaskName -ErrorAction Stop
    }
    catch {
        Write-OrchestratorLog -Message ("Failed to stop scheduled task. TaskPath={0}; TaskName={1}; {2}" -f $taskIdentity.TaskPath, $taskIdentity.TaskName, $_.Exception.Message) -Level ERROR
        Write-Host ("Failed to stop scheduled task '{0}{1}': {2}" -f $taskIdentity.TaskPath, $taskIdentity.TaskName, $_.Exception.Message) -ForegroundColor Red
        return $false
    }

    $deadline = (Get-Date).AddSeconds([math]::Max(1, $WaitSeconds))
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds 2
        try {
            $task = Get-ScheduledTask -TaskPath $taskIdentity.TaskPath -TaskName $taskIdentity.TaskName -ErrorAction Stop
            if (-not (Test-OrchestratorScheduledTaskRunning -Task $task)) {
                Write-OrchestratorLog -Message ("Scheduled task stopped. TaskPath={0}; TaskName={1}; State={2}." -f $taskIdentity.TaskPath, $taskIdentity.TaskName, $task.State)
                Write-Host ("Scheduled task '{0}{1}' stopped." -f $taskIdentity.TaskPath, $taskIdentity.TaskName) -ForegroundColor Green
                return $true
            }
        }
        catch { break }
    }

    Write-OrchestratorLog -Message ("Scheduled task stop was requested but the task is still Running after {0} second(s). TaskPath={1}; TaskName={2}." -f $WaitSeconds, $taskIdentity.TaskPath, $taskIdentity.TaskName) -Level ERROR
    Write-Host ("Scheduled task '{0}{1}' is still Running after {2} second(s)." -f $taskIdentity.TaskPath, $taskIdentity.TaskName, $WaitSeconds) -ForegroundColor Red
    return $false
}
function Request-OrchestratorStop {
    param([int]$TimeoutSeconds = 180)

    $owner = Get-OrchestratorLockOwner
    if (-not $owner) {
        $candidates = @(Get-OrchestratorProcessCandidate)
        if ($candidates.Count -gt 1) {
            Write-OrchestratorLog -Message 'Multiple orchestrator candidates found; stop target is ambiguous. Existing request preserved; no process stopped.' -Level ERROR
            return 1
        }
        if ($candidates.Count -eq 0) {
            Write-OrchestratorLog -Message 'No orchestrator process found. Existing stop request preserved; no scheduled task stopped.'
            return 0
        }
        $candidate = $candidates[0]
        if (-not $candidate.CreationDate) { throw 'Orchestrator candidate start time unavailable; no stop request changed.' }
        $candidateProcess = Get-Process -Id $candidate.ProcessId -ErrorAction Stop
        if (-not (Test-OrchestratorProcessStartTime -Actual $candidateProcess.StartTime -Expected $candidate.CreationDate)) { throw 'Candidate process identity changed; no request written.' }
        $owner = [pscustomobject]@{ Pid = $candidate.ProcessId; StartTimeUtc = $candidateProcess.StartTime.ToUniversalTime().ToString('o') }
        Write-OrchestratorLog -Message ("Resident lock unavailable; requesting graceful stop of verified process candidate PID {0}." -f $owner.Pid) -Level WARN
    }

    $payload = [pscustomobject]@{
        RequestedAtLocal = (Get-Date).ToString('o')
        RequestedAtUtc = (Get-Date).ToUniversalTime().ToString('o')
        RequestedBy = Get-OrchestratorRunUserName
        RequestedFrom = $env:COMPUTERNAME
        RequestProcessId = $PID
        TargetPid = $owner.Pid
        TargetStartTimeUtc = $owner.StartTimeUtc
        Tenant = $Tenant
        Reason = 'ManualStopRequest'
    }
    $existingRequest = $null
    if (Get-SmartM365JsonReadPath $script:Settings.StopRequestPath -Optional) {
        $existingDocument = Read-SmartM365JsonDocument $script:Settings.StopRequestPath
        $existingRequest = $existingDocument.Document
        if (-not $existingRequest.PSObject.Properties['TargetPid'] -or $existingRequest.TargetPid -ne $owner.Pid -or
            -not $existingRequest.PSObject.Properties['TargetStartTimeUtc'] -or
            -not (Test-OrchestratorProcessStartTime -Actual ([datetime]$owner.StartTimeUtc) -Expected ([datetime]$existingRequest.TargetStartTimeUtc))) {
            # A request whose exact target process no longer runs on this server can never be consumed:
            # it is retired with an audit line. A live or unspecified target is still preserved for review.
            $targetAlive = $true
            if ($existingRequest.PSObject.Properties['TargetPid'] -and $existingRequest.PSObject.Properties['TargetStartTimeUtc'] -and $existingRequest.TargetStartTimeUtc) {
                $targetProcess = Get-Process -Id ([int]$existingRequest.TargetPid) -ErrorAction SilentlyContinue
                $targetAlive = $null -ne $targetProcess -and (Test-OrchestratorProcessStartTime -Actual $targetProcess.StartTime -Expected ([datetime]$existingRequest.TargetStartTimeUtc))
            }
            if ($targetAlive) { throw 'Existing stop request targets another or unspecified process; preserved for review.' }
            $orphanRequestedBy = if ($existingRequest.PSObject.Properties['RequestedBy']) { [string]$existingRequest.RequestedBy } else { 'unknown' }
            $orphanRequestedAt = if ($existingRequest.PSObject.Properties['RequestedAtLocal']) { [string]$existingRequest.RequestedAtLocal } else { 'unknown' }
            Write-OrchestratorLog -Message ("Orphan stop request retired: target PID {0} started {1} no longer runs. RequestedBy={2}; RequestedAt={3}." -f $existingRequest.TargetPid, $existingRequest.TargetStartTimeUtc, $orphanRequestedBy, $orphanRequestedAt) -Level WARN
            Complete-SmartM365JsonConsumption -Path $script:Settings.StopRequestPath -Owner 'Orchestrator:StopRequestPath' -ExpectedSHA256 $existingDocument.SHA256
            $existingRequest = $null
        }
    }
    if ($existingRequest) {
        if (([datetime]$existingRequest.TargetStartTimeUtc).ToUniversalTime() -ne ([datetime]$owner.StartTimeUtc).ToUniversalTime()) {
            $existingRequest.TargetStartTimeUtc = $owner.StartTimeUtc
            Write-FileAtomically -Path $script:Settings.StopRequestPath -Content ($existingRequest | ConvertTo-Json -Depth 5)
        }
    } else {
        Write-FileAtomically -Path $script:Settings.StopRequestPath -Content ($payload | ConvertTo-Json -Depth 5)
    }
    Write-OrchestratorLog -Message ("Stop request written for orchestrator PID {0}: {1}" -f $owner.Pid, $script:Settings.StopRequestPath)
    Write-Host ("Stop request written for orchestrator PID {0}. Waiting up to {1} second(s)..." -f $owner.Pid, $TimeoutSeconds) -ForegroundColor Cyan

    $deadline = (Get-Date).AddSeconds([math]::Max(1, $TimeoutSeconds))
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds 2
        $stillRunning = Get-Process -Id $owner.Pid -ErrorAction SilentlyContinue
        if (-not $stillRunning) {
            Write-OrchestratorLog -Message ("Orchestrator PID {0} stopped after manual stop request." -f $owner.Pid)
            Write-Host ("Orchestrator PID {0} stopped." -f $owner.Pid) -ForegroundColor Green
            return 0
        }
    }

    Write-OrchestratorLog -Message ("Timed out waiting for orchestrator PID {0} to stop after {1} second(s). Stop request remains at {2}." -f $owner.Pid, $TimeoutSeconds, $script:Settings.StopRequestPath) -Level ERROR
    Write-Host ("Timed out waiting for orchestrator PID {0}. Stop request remains at {1}." -f $owner.Pid, $script:Settings.StopRequestPath) -ForegroundColor Red
    return 1
}

function Test-OrchestratorStopRequested {
    if (-not (Get-SmartM365JsonReadPath $script:Settings.StopRequestPath -Optional)) { return $false }
    $requestDocument = Read-SmartM365JsonDocument $script:Settings.StopRequestPath
    $request = $requestDocument.Document

    if ($request.PSObject.Properties['TargetPid'] -and $request.TargetPid -ne $PID) { return $false }
    if ($request.PSObject.Properties['TargetStartTimeUtc'] -and $request.TargetStartTimeUtc) {
        $currentStart = (Get-Process -Id $PID -ErrorAction Stop).StartTime.ToUniversalTime()
        if (-not (Test-OrchestratorProcessStartTime -Actual $currentStart -Expected ([datetime]$request.TargetStartTimeUtc))) { return $false }
    }

    $requestedBy = 'unknown'
    $requestedFrom = 'unknown'
    $requestedAt = 'unknown'
    try {
        if ($request.PSObject.Properties['RequestedBy']) { $requestedBy = [string]$request.RequestedBy }
        if ($request.PSObject.Properties['RequestedFrom']) { $requestedFrom = [string]$request.RequestedFrom }
        if ($request.PSObject.Properties['RequestedAtLocal']) { $requestedAt = [string]$request.RequestedAtLocal }
    }
    catch { }

    Complete-SmartM365JsonConsumption -Path $script:Settings.StopRequestPath -Owner 'Orchestrator:StopRequestPath' -ExpectedSHA256 $requestDocument.SHA256

    Write-OrchestratorLog -Message ("Manual stop request consumed. RequestedBy={0}; RequestedFrom={1}; RequestedAt={2}. No running inventory child job will be killed." -f $requestedBy, $requestedFrom, $requestedAt)
    return $true
}

function Get-OrchestratorPendingJobSnapshot {
    param([Parameter(Mandatory = $true)][datetime]$Now)

    $pending = [System.Collections.Generic.List[object]]::new()
    if (-not $script:Manifest -or -not $script:Manifest.OrderedJobs) { return @() }
    $diskSpaceGuard = if (Test-Path -LiteralPath 'variable:script:DiskSpaceGuard') { $script:DiskSpaceGuard } else { $null }

    foreach ($job in @($script:Manifest.OrderedJobs)) {
        if (-not $job.Enabled -or -not (Test-JobAllowedOnServer -Job $job)) { continue }
        $name = [string]$job.Name
        if ($script:RunningJobs.ContainsKey($name)) { continue }

        $state = Get-JobState -JobName $name
        if ($null -ne $diskSpaceGuard -and [bool]$diskSpaceGuard.Blocked) {
            # Only what would start now is listed: a forced run, a queued request, a retry or a due occurrence.
            $diskWaiting = ''
            $diskOccurrence = ''
            if ($script:ForcedPending -contains $name) { $diskWaiting = 'Forced run' }
            elseif ($null -ne $script:PipelinePending -and $script:PipelinePending.ContainsKey($name)) { $diskWaiting = 'Request {0}' -f $script:PipelinePending[$name].BatchId }
            elseif ($null -ne $state.PendingRetry) { $diskWaiting = 'Retry attempt {0}' -f $state.PendingRetry.Attempt; $diskOccurrence = [string]$state.PendingRetry.ScheduledOccurrence }
            else {
                $diskDue = Get-DueOccurrence -Job $job -LastOccurrence (ConvertFrom-StateTime -Text ([string]$state.LastScheduledOccurrence)) -Now $Now
                if ($null -ne $diskDue) { $diskWaiting = 'Scheduled occurrence'; $diskOccurrence = ConvertTo-StateTime -Value $diskDue }
            }
            if ($diskWaiting) {
                $pending.Add([pscustomobject]@{
                    Name = $name; ScheduledOccurrence = $diskOccurrence; Reason = 'LowDiskSpace'
                    FirstSeen = [string]$diskSpaceGuard.SinceUtc
                    Details = ('{0} waits for DATA disk space. {1}' -f $diskWaiting, $diskSpaceGuard.Detail)
                    ConcurrencyKey = [string]$job.ConcurrencyKey; BlockingJob = ''; BlockingServer = ''; BlockSafeUntilUtc = ''
                })
            }
            continue
        }
        if ($script:PipelineWaitState.ContainsKey($name) -and ($null -ne $state.PendingRetry -or ($null -ne $script:PipelinePending -and $script:PipelinePending.ContainsKey($name)))) {
            $wait = $script:PipelineWaitState[$name]
            $pending.Add([pscustomobject]@{
                Name = $name
                ScheduledOccurrence = ''
                Reason = 'WaitingDependencies'
                FirstSeen = ConvertTo-StateTime -Value $wait.FirstSeen
                Details = ('Request {0}: {1}' -f $wait.BatchId, $wait.Text)
                ConcurrencyKey = [string]$job.ConcurrencyKey
                BlockingJob = ''
                BlockingServer = ''
                BlockSafeUntilUtc = ''
            })
            continue
        }
        if (-not $script:MaintenanceHealthy -or ($null -ne $script:MaintenanceControl -and $script:MaintenanceControl.Enabled)) {
            $pipelineRetry = $null -ne $state.PendingRetry -and $state.PendingRetry.ContainsKey('PipelineBatchId') -and $state.PendingRetry.PipelineBatchId
            if (-not $pipelineRetry) {
                $pending.Add([pscustomobject]@{
                    Name=$name; ScheduledOccurrence=''; Reason=if ($script:MaintenanceHealthy) { 'Maintenance' } else { 'MaintenanceControlUnavailable' }
                    FirstSeen=''; Details=if ($script:MaintenanceHealthy) { $script:MaintenanceControl.Reason } else { $script:MaintenanceError }
                })
                continue
            }
        }
        if ($null -ne $state.PendingRetry) {
            $pending.Add([pscustomobject]@{
                Name = $name
                ScheduledOccurrence = [string]$state.PendingRetry.ScheduledOccurrence
                Reason = 'PendingRetry'
                FirstSeen = [string]$state.LastRunEnd
                Details = ("Retry attempt {0}; not before {1}; {2}." -f $state.PendingRetry.Attempt, $state.PendingRetry.NotBefore, $(
                    if ($state.PendingRetry.ContainsKey('HandoffFrom') -and $state.PendingRetry.HandoffFrom) { 'planned server: {0} (taken over from {1})' -f $env:COMPUTERNAME, $state.PendingRetry.HandoffFrom }
                    elseif ($state.PendingRetry.ContainsKey('HandoffOffered') -and $state.PendingRetry.HandoffOffered) { 'planned server: to be elected (another eligible server first, else {0} {1} s later)' -f $env:COMPUTERNAME, $script:RetryHandoffGraceSeconds }
                    else { 'planned server: {0}' -f $env:COMPUTERNAME }))
            })
            continue
        }

        if ($script:MaintenanceHealthy -and $null -ne $script:MaintenanceControl) {
            $catchUp = Get-MaintenanceCatchUpOccurrence -Job $job -State $state -Control $script:MaintenanceControl -ReadOnly
            if ($null -ne $catchUp) {
                $pending.Add([pscustomobject]@{
                    Name=$name; ScheduledOccurrence=(ConvertTo-StateTime -Value $catchUp)
                    Reason='MaintenanceCatchUp'; FirstSeen=(ConvertTo-StateTime -Value $catchUp)
                    Details='Missed scheduled occurrence queued by the confirmed maintenance resume.'
                })
                continue
            }
        }

        $lastOccurrence = ConvertFrom-StateTime -Text ([string]$state.LastScheduledOccurrence)
        $due = Get-DueOccurrence -Job $job -LastOccurrence $lastOccurrence -Now $Now
        if ($null -eq $due) { continue }

        $reason = 'DueNotStarted'
        $firstSeen = $due
        $details = 'The occurrence is due but has not been marked as handled.'
        $blockingJob = ''
        $blockingServer = ''
        $blockSafeUntilUtc = ''
        if ($script:DependencyWaitLogState.ContainsKey($name)) {
            $waitState = $script:DependencyWaitLogState[$name]
            $reason = 'WaitingDependencies'
            $firstSeen = [datetime]$waitState.FirstSeen
            $details = "Waiting for dependencies: $(@($waitState.Dependencies) -join ', ')."
        }
        else {
            try {
                $leaseRecord = Get-SmartM365OrchestratorConcurrencyLease -LeasesRootPath $script:Settings.ConcurrencyLeasesPath -ConcurrencyKey ([string]$job.ConcurrencyKey)
                if ($null -ne $leaseRecord -and $null -ne $leaseRecord.Lease) {
                    $reason = 'BlockedByConcurrencyKey'
                    $blockingJob = [string]$leaseRecord.Lease.JobName
                    $blockingServer = [string]$leaseRecord.Lease.OwnerServer
                    $blockSafeUntilUtc = [string]$leaseRecord.Lease.SafeUntilUtc
                    $details = ("ConcurrencyKey '{0}' is held by job {1} on {2} until {3}." -f $job.ConcurrencyKey, $blockingJob, $blockingServer, $blockSafeUntilUtc)
                }
            }
            catch {
                Write-OrchestratorRuntimeUpdateWarning -Key ("concurrency-snapshot:{0}:{1}" -f $name, $_.Exception.Message) -Message ("Job {0}: shared ConcurrencyKey lease could not be inspected for heartbeat: {1}" -f $name, $_.Exception.Message) -Now $Now
            }
            if ($reason -eq 'DueNotStarted' -and $script:RunningJobs.Count -ge $script:Settings.MaxConcurrency) {
                $reason = 'BlockedByServerConcurrency'
                $details = ("Local concurrency limit reached ({0}/{1})." -f $script:RunningJobs.Count, $script:Settings.MaxConcurrency)
            }
        }

        $pending.Add([pscustomobject]@{
            Name = $name
            ScheduledOccurrence = ConvertTo-StateTime -Value $due
            Reason = $reason
            FirstSeen = ConvertTo-StateTime -Value $firstSeen
            Details = $details
            ConcurrencyKey = [string]$job.ConcurrencyKey
            BlockingJob = $blockingJob
            BlockingServer = $blockingServer
            BlockSafeUntilUtc = $blockSafeUntilUtc
        })
    }
    return @($pending.ToArray())
}
function Get-OrchestratorSystemInfo {
    # Read once when the orchestrator starts; each part that cannot be read is named in Error.
    $info = [ordered]@{
        CollectedAtUtc = [datetime]::UtcNow.ToString('o'); Os = ''; Cpu = ''; LogicalProcessors = $null; MemoryGB = $null
        SystemDrive = 'C:'; SystemDriveSizeGB = $null; SystemDriveFreePercent = $null; Error = ''
    }
    $errors = [System.Collections.Generic.List[string]]::new()
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop | Select-Object -First 1
        $info.Os = '{0} ({1}, build {2})' -f ([string]$os.Caption).Trim(), $os.Version, $os.BuildNumber
        $info.MemoryGB = [math]::Round([double]$os.TotalVisibleMemorySize / 1MB, 1)
    }
    catch { $errors.Add('OS: ' + $_.Exception.Message) }
    try {
        $processors = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction Stop)
        $names = @($processors | ForEach-Object { ([string]$_.Name -replace '\s+', ' ').Trim() } | Sort-Object -Unique)
        $info.Cpu = if ($processors.Count -gt 1) { '{0} x {1}' -f $processors.Count, ($names -join ', ') } else { $names -join ', ' }
        $info.LogicalProcessors = [int](($processors | Measure-Object -Property NumberOfLogicalProcessors -Sum).Sum)
    }
    catch { $errors.Add('CPU: ' + $_.Exception.Message) }
    try {
        $disk = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='C:'" -ErrorAction Stop | Select-Object -First 1
        if ($null -eq $disk -or [double]$disk.Size -le 0) { throw 'drive C: not found' }
        $info.SystemDriveSizeGB = [math]::Round([double]$disk.Size / 1GB, 1)
        $info.SystemDriveFreePercent = [math]::Round([double]$disk.FreeSpace * 100 / [double]$disk.Size, 1)
    }
    catch { $errors.Add('Drive C: ' + $_.Exception.Message) }
    $info.Error = $errors -join '; '
    return [pscustomobject]$info
}

function Get-OrchestratorMetricsPath {
    return Join-Path -Path (Split-Path -Path $script:Settings.HeartbeatPath -Parent) -ChildPath 'Orchestrator-Metrics.json'
}

function Get-OrchestratorResourceSample {
    # Instant CPU load (average of the processors), memory in use and free space on drive C:, in percent.
    param([Parameter(Mandatory = $true)][datetime]$Now)
    $processors = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction Stop)
    $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop | Select-Object -First 1
    $cpu = ($processors | Measure-Object -Property LoadPercentage -Average).Average
    $total = [double]$os.TotalVisibleMemorySize
    # Drive C: fills up between restarts; an unreadable drive leaves the value empty without losing CPU and memory.
    $driveFree = $null
    try {
        $disk = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='C:'" -ErrorAction Stop | Select-Object -First 1
        if ($null -ne $disk -and [double]$disk.Size -gt 0) { $driveFree = [math]::Round([double]$disk.FreeSpace * 100 / [double]$disk.Size, 1) }
    }
    catch { $driveFree = $null }
    return [pscustomobject]@{
        TimeUtc = $Now.ToUniversalTime().ToString('o')
        Cpu = if ($null -ne $cpu) { [math]::Round([double]$cpu, 1) } else { $null }
        Memory = if ($total -gt 0) { [math]::Round(($total - [double]$os.FreePhysicalMemory) * 100 / $total, 1) } else { $null }
        SystemDriveFreePercent = $driveFree
    }
}

function Remove-OrchestratorExpiredResourceSamples {
    param([Parameter(Mandatory = $true)][datetime]$Now)
    $limit = $Now.ToUniversalTime().AddHours(-1 * $script:ResourceRetentionHours)
    $kept = @($script:ResourceSamples | Where-Object {
        $time = [datetimeoffset]::MinValue
        [datetimeoffset]::TryParse([string]$_.TimeUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$time) -and $time.UtcDateTime -ge $limit -and $time.UtcDateTime -le $Now.ToUniversalTime().AddMinutes(5)
    })
    $script:ResourceSamples = [System.Collections.Generic.List[object]]::new()
    foreach ($sample in $kept) { $script:ResourceSamples.Add($sample) }
}

function Import-OrchestratorResourceMetrics {
    # The curve continues after a restart; only the last 12 hours are kept.
    param([Parameter(Mandatory = $true)][datetime]$Now)
    $selected = Get-SmartM365JsonReadPath (Get-OrchestratorMetricsPath) -Optional
    if (-not $selected) { return }
    try {
        $document = (Read-SmartM365JsonDocument -Path $selected).Document
        foreach ($sample in @($document.Samples)) {
            $time = $sample.TimeUtc
            if ($time -is [datetime]) { $time = $time.ToUniversalTime().ToString('o') }
            $script:ResourceSamples.Add([pscustomobject]@{ TimeUtc = [string]$time; Cpu = $sample.Cpu; Memory = $sample.Memory })
        }
        Remove-OrchestratorExpiredResourceSamples -Now $Now
    }
    catch { Write-OrchestratorRuntimeUpdateWarning -Key 'resource-metrics-import' -Message ("Previous CPU and memory samples could not be read; the 12-hour curve restarts: {0}" -f $_.Exception.Message) -Now $Now }
}

function Update-OrchestratorResourceMetrics {
    # Every 5 minutes: sample, drop what is older than 12 hours and rewrite the small shared file.
    param([Parameter(Mandatory = $true)][datetime]$Now)
    if ($script:LastResourceSampleAt -ne [datetime]::MinValue -and ($Now - $script:LastResourceSampleAt).TotalMinutes -lt $script:ResourceSampleMinutes) { return }
    $script:LastResourceSampleAt = $Now
    try {
        $script:ResourceSamples.Add((Get-OrchestratorResourceSample -Now $Now))
        Remove-OrchestratorExpiredResourceSamples -Now $Now
        $document = [ordered]@{
            SchemaVersion = 1; Server = $env:COMPUTERNAME; SampleMinutes = $script:ResourceSampleMinutes; RetentionHours = $script:ResourceRetentionHours
            UpdatedAtUtc = $Now.ToUniversalTime().ToString('o'); Samples = @($script:ResourceSamples)
        }
        Write-FileAtomically -Path (Get-OrchestratorMetricsPath) -Content ($document | ConvertTo-Json -Depth 5)
    }
    catch { Write-OrchestratorRuntimeUpdateWarning -Key ("resource-metrics:{0}" -f $_.Exception.Message) -Message ("CPU and memory sample could not be recorded: {0}" -f $_.Exception.Message) -Now $Now }
}

function Write-OrchestratorHeartbeat {
    $now = Get-Date
    $running = @()
    foreach ($name in $script:RunningJobs.Keys) {
        $info = $script:RunningJobs[$name]
        $running += @{
            Name = $name
            Pid = if ($null -ne $info.Process) { $info.Process.Id } else { $info.RecordedPid }
            StartTime = ConvertTo-StateTime -Value $info.StartTime
            ScheduledOccurrence = ConvertTo-StateTime -Value $info.Occurrence
            # Stalled-job signals (orchestrator 1.5.72): log silence and process tree CPU.
            LastLogWriteUtc = if ($info.ContainsKey('LastActivityUtc')) { ([datetime]$info['LastActivityUtc']).ToString('o') } else { '' }
            SilentMinutes = $info['SilentMinutes']
            MaxSilentMinutes = $info['MaxSilentMinutes']
            Stalled = $info.ContainsKey('Stalled') -and [bool]$info['Stalled']
            CpuSeconds = $info['CpuSeconds']
            CpuSecondsPerMinute = $info['CpuSecondsPerMinute']
        }
    }
    # Starting/Recycling heartbeats keep the server alive for peers but publish no pending queue:
    # before re-adoption and after the loop ends that snapshot would not be meaningful.
    $lifecycle = [string]$script:HeartbeatLifecycle
    $pending = if ($lifecycle -eq 'Running') { @(Get-OrchestratorPendingJobSnapshot -Now $now) } else { @() }
    $heartbeat = @{
        Timestamp = $now.ToString('o')
        Lifecycle = $lifecycle
        Pid = $PID
        Tenant = $Tenant
        ScriptVersion = $ScriptVersion
        ProcessStartTime = ConvertTo-StateTime -Value $script:StartTime
        LifetimeDeadline = ConvertTo-StateTime -Value $script:LifetimeDeadline
        RunningJobs = $running
        SystemInfo = $script:SystemInfo
        ResourceUsage = if ($script:ResourceSamples.Count) { $script:ResourceSamples[$script:ResourceSamples.Count - 1] } else { $null }
        PendingJobs = $pending
        ReadyCapabilities = if ($null -ne $script:ServerCapabilities) { @($script:ServerCapabilities.ReadyCapabilities) } else { @() }
        CapabilityGeneratedAtUtc = if ($null -ne $script:ServerCapabilities) { [string]$script:ServerCapabilities.GeneratedAtUtc } else { '' }
        PrerequisiteBlocks = @(if ($script:State -is [hashtable] -and $script:State['PrerequisiteBlocks'] -is [hashtable]) { $script:State['PrerequisiteBlocks'].Values | ForEach-Object { @{ Name = [string]$_.Name; Jobs = @($_.Jobs); Capabilities = @($_.Capabilities); Detail = [string]$_.Detail; SinceUtc = [string]$_.SinceUtc } } })
        CertificateNotAfterUtc = if ($null -ne $script:LastCertificateReadiness) { [string]$script:LastCertificateReadiness.NotAfterUtc } else { '' }
        CertificateDaysRemaining = if ($null -ne $script:LastCertificateReadiness) { $script:LastCertificateReadiness.DaysRemaining } else { $null }
        ElectionPlanId = if ($null -ne $script:ElectionPlan) { [string]$script:ElectionPlan.PlanId } else { '' }
        # Active or Inactive (orchestrator 1.5.76): an Inactive server launches no job.
        ServerStateProtocol = 1
        ServerState = Get-OrchestratorLocalServerState
        ElectedJobsOwned = if ($null -ne $script:ElectionPlan) { @($script:ElectionPlan.Assignments | Where-Object { $_.OwnerServer -eq $env:COMPUTERNAME } | ForEach-Object { [string]$_.JobName } | Sort-Object) } else { @() }
        StatePersistenceHealthy = [bool]$script:StatePersistenceHealthy
        StatePersistenceFailureCount = [int]$script:StatePersistenceFailureCount
        StatePersistenceLastError = [string]$script:StatePersistenceLastError
        MaintenanceProtocol = 1
        MaintenanceCatchUpProtocol = 1
        MaintenanceResetProtocol = 1
        PipelineCancellationProtocol = 1
        PipelineQueueProtocol = 1
        RecoveryGuardProtocol = 2
        JobStopProtocol = 1
        MaintenanceHealthy = [bool]$script:MaintenanceHealthy
        MaintenanceRevision = if ($null -ne $script:MaintenanceControl) { $script:MaintenanceControl.Revision } else { -1 }
        MaintenanceEnabled = if ($null -ne $script:MaintenanceControl) { $script:MaintenanceControl.Enabled } else { $false }
        MaintenanceError = [string]$script:MaintenanceError
        # Disk space guard on the DATA share (orchestrator 1.5.75).
        DiskSpaceProtocol = 1
        DiskSpaceGuardEnabled = [bool]$script:Settings.DiskSpaceGuardEnabled
        DiskSpaceState = if ($null -ne $script:DiskSpaceGuard) { [string]$script:DiskSpaceGuard.State } else { '' }
        DiskSpaceBlocked = $null -ne $script:DiskSpaceGuard -and [bool]$script:DiskSpaceGuard.Blocked
        DiskSpaceFreePercent = if ($null -ne $script:DiskSpaceGuard) { $script:DiskSpaceGuard.FreePercent } else { $null }
        DiskSpaceFreeGB = if ($null -ne $script:DiskSpaceGuard) { $script:DiskSpaceGuard.FreeGB } else { $null }
        DiskSpaceTotalGB = if ($null -ne $script:DiskSpaceGuard) { $script:DiskSpaceGuard.TotalGB } else { $null }
        DiskSpaceCheckedAtUtc = if ($null -ne $script:DiskSpaceGuard) { [string]$script:DiskSpaceGuard.CheckedAtUtc } else { '' }
        DiskSpaceSinceUtc = if ($null -ne $script:DiskSpaceGuard) { [string]$script:DiskSpaceGuard.SinceUtc } else { '' }
        DiskSpaceDetail = if ($null -ne $script:DiskSpaceGuard) { [string]$script:DiskSpaceGuard.Detail } else { '' }
    }
    try { Write-FileAtomically -Path $script:Settings.HeartbeatPath -Content ($heartbeat | ConvertTo-Json -Depth 5) }
    catch { Write-OrchestratorLog -Message ("Failed to write heartbeat: {0}" -f $_.Exception.Message) -Level WARN }

    $interval = [int]$script:Settings.OrchestratorHeartbeatLogIntervalMinutes
    if ($interval -le 0 -or $lifecycle -ne 'Running') { return }
    if ($script:LastHeartbeatLogTime -ne [datetime]::MinValue -and ($now - $script:LastHeartbeatLogTime).TotalMinutes -lt $interval) { return }

    $script:LastHeartbeatLogTime = $now
    $enabledJobs = 0
    if ($script:Manifest -and $script:Manifest.OrderedJobs) {
        $enabledJobs = @($script:Manifest.OrderedJobs | Where-Object { $_.Enabled }).Count
    }
    $runningNames = @($running | ForEach-Object { [string]$_.Name } | Sort-Object)
    $runningText = if ($runningNames.Count -gt 0) { $runningNames -join ', ' } else { 'none' }
    $remaining = [TimeSpan]::Zero
    if ($script:LifetimeDeadline -gt $now) { $remaining = $script:LifetimeDeadline - $now }
    Write-OrchestratorLog -Message ("Heartbeat: alive; runningJobs={0}/{1}; enabledJobs={2}; nextTickSeconds={3}; lifetimeRemaining={4}; running={5}." -f $runningNames.Count, $script:Settings.MaxConcurrency, $enabledJobs, $script:Settings.TickSeconds, $remaining.ToString('hh\:mm\:ss'), $runningText)
}

# ==========================================================
# Distributed peer monitoring
# ==========================================================
function Test-JobAllowedOnNamedServer {
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][string]$ServerName
    )

    # An Inactive peer is expected to start nothing: no JobNotStarted incident for it.
    if (-not (Test-OrchestratorLocalServerActive -ServerName $ServerName)) { return $false }
    switch ([string]$Job.AssignmentMode) {
        'Manual' { return $false }
        'Elected' {
            $owner = Get-ElectedJobOwner -JobName $Job.Name
            return (-not [string]::IsNullOrWhiteSpace($owner) -and $owner -ieq $ServerName)
        }
        default {
            $allowed = @(Get-JobEffectiveAllowedServers -Job $Job)
            if ($allowed.Count -eq 0) { return $true }
            return @($allowed | Where-Object { [string]$_ -ieq $ServerName }).Count -gt 0
        }
    }
}

function Get-OrchestratorPeerMonitoringState {
    if (-not $script:State.ContainsKey('PeerMonitoring') -or $script:State.PeerMonitoring -isnot [hashtable]) {
        $script:State.PeerMonitoring = @{}
    }
    $state = $script:State.PeerMonitoring
    $defaults = @{
        CandidateIssueKey = ''
        CandidateCount = 0
        ActiveIssueKey = ''
        ActiveIssueSummary = ''
        LastAlertUtc = ''
        LastAlertAttemptUtc = ''
        LastAlertAttemptIssueKey = ''
        HealthyCount = 0
        LastRecoveryAttemptUtc = ''
        IssueLastAlertUtc = @{}
        IssueLastAttemptUtc = @{}
        # Consecutive checks that saw each issue (1.5.78: every issue is confirmed on its own).
        IssueSeenCount = @{}
    }
    foreach ($key in $defaults.Keys) {
        if (-not $state.ContainsKey($key)) { $state[$key] = $defaults[$key] }
    }
    return $state
}

function ConvertFrom-OrchestratorPeerMonitorTime {
    param([AllowNull()][AllowEmptyString()][string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    try { return [datetime]::Parse($Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind) }
    catch { return $null }
}

function ConvertTo-OrchestratorUtcTime {
    param([AllowNull()]$Value)

    if ($null -eq $Value) { return $null }
    if ($Value -is [datetimeoffset]) { return ([datetimeoffset]$Value).ToUniversalTime() }
    if ($Value -is [datetime]) { return ([datetimeoffset]([datetime]$Value)).ToUniversalTime() }

    $parsed = [datetimeoffset]::MinValue
    if ([datetimeoffset]::TryParse(
            [string]$Value,
            [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::RoundtripKind,
            [ref]$parsed)) {
        return $parsed.ToUniversalTime()
    }
    return $null
}

function New-OrchestratorPeerIssue {
    param(
        [Parameter(Mandatory = $true)][string]$Key,
        [Parameter(Mandatory = $true)][string]$Type,
        [string]$Server = '',
        [string]$Job = '',
        [string]$Status = '',
        [string]$LastSeen = '',
        [string]$AgeMinutes = '',
        [string]$Details = ''
    )
    return [pscustomobject][ordered]@{
        Key = $Key
        Type = $Type
        Server = $Server
        Job = $Job
        Status = $Status
        LastSeen = $LastSeen
        AgeMinutes = $AgeMinutes
        Details = $Details
    }
}

function Get-OrchestratorConcurrencyBlockState {
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $concurrencyKey = [string]$Job.ConcurrencyKey
    if ([string]::IsNullOrWhiteSpace($concurrencyKey)) { return $null }

    try {
        $leaseRecord = Get-SmartM365OrchestratorConcurrencyLease `
            -LeasesRootPath $script:Settings.ConcurrencyLeasesPath `
            -ConcurrencyKey $concurrencyKey
    }
    catch {
        Write-OrchestratorRuntimeUpdateWarning `
            -Key ("peer-concurrency:{0}:{1}" -f $Job.Name, $_.Exception.Message) `
            -Message ("Peer monitoring could not read the shared ConcurrencyKey lease for job {0}: {1}" -f $Job.Name, $_.Exception.Message) `
            -Now $Now
        return $null
    }

    if ($null -eq $leaseRecord -or $null -eq $leaseRecord.Lease) { return $null }

    $lease = $leaseRecord.Lease
    $safeUntilUtc = if ($lease.PSObject.Properties['SafeUntilUtc']) { ConvertTo-OrchestratorUtcTime -Value $lease.SafeUntilUtc } else { $null }

    return [pscustomobject]@{
        Active = [bool]($null -ne $safeUntilUtc -and ([datetimeoffset]$Now).ToUniversalTime() -le $safeUntilUtc)
        ConcurrencyKey = $concurrencyKey
        BlockingJob = [string]$lease.JobName
        BlockingServer = [string]$lease.OwnerServer
        SafeUntilUtc = if ($null -ne $safeUntilUtc) { $safeUntilUtc.ToString('o') } else { [string]$lease.SafeUntilUtc }
    }
}

function Get-OrchestratorPeerRecycleGrace {
    # Never shorter than the normal stale threshold.
    return [math]::Max([int]$script:Settings.PeerHeartbeatStaleMinutes, [int]$script:Settings.PeerRecycleGraceMinutes)
}

function Find-OrchestratorClusterOccurrenceActivity {
    # First server (other than -ExcludeServer) that runs the occurrence, or lists it in its PendingJobs.
    param(
        [AllowNull()][object[]]$Activity,
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][datetime]$ExpectedOccurrence,
        [string]$ExcludeServer = ''
    )
    $pendingFound = $null
    foreach ($serverActivity in @($Activity)) {
        if ($null -eq $serverActivity -or [string]$serverActivity.Server -ieq $ExcludeServer) { continue }
        foreach ($entry in @($serverActivity.RunningJobs)) {
            if ($null -eq $entry -or [string]$entry.Name -ine $JobName) { continue }
            $occurrence = ConvertFrom-StateTime -Text ([string]$entry.ScheduledOccurrence)
            if ($null -ne $occurrence -and $occurrence -ge $ExpectedOccurrence.AddSeconds(-1)) {
                return [pscustomobject]@{ Server = [string]$serverActivity.Server; Kind = 'Running'; Entry = $entry }
            }
        }
        if ($null -ne $pendingFound) { continue }
        foreach ($entry in @($serverActivity.PendingJobs)) {
            if ($null -eq $entry -or [string]$entry.Name -ine $JobName) { continue }
            $occurrence = ConvertFrom-StateTime -Text ([string]$entry.ScheduledOccurrence)
            if ($null -ne $occurrence -and ($occurrence - $ExpectedOccurrence).TotalSeconds -ge -60) {
                $pendingFound = [pscustomobject]@{ Server = [string]$serverActivity.Server; Kind = 'Pending'; Entry = $entry }
                break
            }
        }
    }
    return $pendingFound
}

function Get-OrchestratorPeerHealthSnapshot {
    param([Parameter(Mandatory = $true)][datetime]$Now)

    $issues = [System.Collections.Generic.List[object]]::new()
    $peerDetails = [System.Collections.Generic.List[object]]::new()
    $clusterActivity = [System.Collections.Generic.List[object]]::new()
    $jobAuditPeers = [System.Collections.Generic.List[object]]::new()
    $sharedRoot = [string]$script:Settings.SharedDataFolderPath
    try {
        if (-not (Test-Path -LiteralPath $sharedRoot -PathType Container)) {
            throw "Shared orchestrator root does not exist: $sharedRoot"
        }
        Get-ChildItem -LiteralPath $sharedRoot -Force -ErrorAction Stop | Select-Object -First 1 | Out-Null
    }
    catch {
        $issues.Add((New-OrchestratorPeerIssue -Key 'SharedStorageUnavailable' -Type 'MonitoringUnavailable' -Status 'Unavailable' -Details $_.Exception.Message))
        return [pscustomobject]@{ CheckedAt = $Now; Issues = @($issues.ToArray()); Peers = @() }
    }

    $localServer = [string]$env:COMPUTERNAME
    $expectedPeers = @(
        $script:Settings.ExpectedOrchestratorServers |
            Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) -and [string]$_ -ine $localServer } |
            Sort-Object -Unique
    )

    foreach ($peerServerValue in $expectedPeers) {
        $peerServer = [string]$peerServerValue
        $peerFolder = Join-Path -Path $sharedRoot -ChildPath $peerServer
        $heartbeatPath = Join-Path -Path $peerFolder -ChildPath 'Orchestrator-Heartbeat.json'; $selectedPeerPath = Get-SmartM365JsonReadPath $heartbeatPath -Optional; if ($selectedPeerPath) { $heartbeatPath = $selectedPeerPath }
        if (-not (Test-Path -LiteralPath $heartbeatPath -PathType Leaf)) {
            $issues.Add((New-OrchestratorPeerIssue -Key ("HeartbeatMissing|{0}" -f $peerServer.ToUpperInvariant()) -Type 'HeartbeatMissing' -Server $peerServer -Status 'Missing' -Details "No heartbeat file was found at $heartbeatPath"))
            continue
        }

        $heartbeat = $null
        $heartbeatTime = [datetimeoffset]::MinValue
        try {
            $heartbeat = Read-OrchestratorSharedJsonDocument -Path $heartbeatPath
            if (-not $heartbeat.PSObject.Properties['Timestamp']) { throw 'Heartbeat Timestamp is missing.' }
            $timestampValue = $heartbeat.Timestamp
            if ($timestampValue -is [datetimeoffset]) {
                $heartbeatTime = [datetimeoffset]$timestampValue
            }
            elseif ($timestampValue -is [datetime]) {
                $heartbeatTime = [datetimeoffset]([datetime]$timestampValue)
            }
            elseif (-not [datetimeoffset]::TryParse([string]$timestampValue, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$heartbeatTime)) {
                throw 'Heartbeat Timestamp is invalid.'
            }
        }
        catch {
            $issues.Add((New-OrchestratorPeerIssue -Key ("HeartbeatInvalid|{0}" -f $peerServer.ToUpperInvariant()) -Type 'HeartbeatInvalid' -Server $peerServer -Status 'Invalid' -Details $_.Exception.Message))
            continue
        }

        # Measure against the read time, not the tick start: earlier steps of a slow tick would
        # otherwise make a peer heartbeat written meanwhile look "in the future".
        $ageMinutes = ([datetime]::UtcNow - $heartbeatTime.UtcDateTime).TotalMinutes
        $lastSeenText = $heartbeatTime.LocalDateTime.ToString('yyyy-MM-dd HH:mm:ss')
        if ($ageMinutes -lt -2) {
            $issues.Add((New-OrchestratorPeerIssue -Key ("HeartbeatFuture|{0}" -f $peerServer.ToUpperInvariant()) -Type 'HeartbeatInvalid' -Server $peerServer -Status 'Future timestamp' -LastSeen $lastSeenText -AgeMinutes ([math]::Round($ageMinutes, 1)) -Details 'The peer heartbeat timestamp is more than two minutes in the future. Check clock synchronization.'))
            continue
        }
        $peerLifecycle = if ($heartbeat.PSObject.Properties['Lifecycle']) { [string]$heartbeat.Lifecycle } else { 'Running' }
        $runningJobs = if ($heartbeat.PSObject.Properties['RunningJobs']) { @($heartbeat.RunningJobs) } else { @() }
        $pendingJobs = if ($heartbeat.PSObject.Properties['PendingJobs']) { @($heartbeat.PendingJobs) } else { @() }
        # What every server still in the election runs or waits for, even with a slightly stale heartbeat:
        # after an election change the old owner may still hold the occurrence (1.5.79).
        if ($ageMinutes -le [double](Get-OrchestratorElectionExclusionMinutes)) {
            $clusterActivity.Add([pscustomobject]@{ Server = $peerServer; RunningJobs = $runningJobs; PendingJobs = $pendingJobs })
        }
        if (($peerLifecycle -eq 'Recycling' -and $ageMinutes -le [double](Get-OrchestratorPeerRecycleGrace)) -or
            ($peerLifecycle -eq 'Starting' -and $ageMinutes -le [double]$script:Settings.PeerHeartbeatStaleMinutes)) {
            # Planned restart in progress: no stale alert, and no job audit until the peer runs its tick loop again.
            $peerDetails.Add([pscustomobject]@{
                Server = $peerServer
                LastSeen = $lastSeenText
                AgeMinutes = [math]::Round($ageMinutes, 1)
                Pid = if ($heartbeat.PSObject.Properties['Pid']) { [string]$heartbeat.Pid } else { '' }
                RunningJobs = ''
                PendingJobs = $peerLifecycle
            })
            continue
        }
        if ($ageMinutes -gt [double]$script:Settings.PeerHeartbeatStaleMinutes) {
            $pidText = if ($heartbeat.PSObject.Properties['Pid']) { [string]$heartbeat.Pid } else { 'unknown' }
            if ($peerLifecycle -ne 'Running') { $pidText = "{0} ({1})" -f $pidText, $peerLifecycle }
            $issues.Add((New-OrchestratorPeerIssue -Key ("HeartbeatStale|{0}" -f $peerServer.ToUpperInvariant()) -Type 'HeartbeatStale' -Server $peerServer -Status 'Stale' -LastSeen $lastSeenText -AgeMinutes ([math]::Round($ageMinutes, 1)) -Details ("Last known PID: {0}." -f $pidText)))
            continue
        }

        $peerDetails.Add([pscustomobject]@{
            Server = $peerServer
            LastSeen = $lastSeenText
            AgeMinutes = [math]::Round($ageMinutes, 1)
            Pid = if ($heartbeat.PSObject.Properties['Pid']) { [string]$heartbeat.Pid } else { '' }
            RunningJobs = @($runningJobs | ForEach-Object { [string]$_.Name }) -join ', '
            PendingJobs = @($pendingJobs | ForEach-Object { "{0} ({1})" -f $_.Name, $_.Reason }) -join ', '
        })

        if ($heartbeat.PSObject.Properties['StatePersistenceHealthy'] -and -not [bool]$heartbeat.StatePersistenceHealthy) {
            $failureCount = if ($heartbeat.PSObject.Properties['StatePersistenceFailureCount']) { [int]$heartbeat.StatePersistenceFailureCount } else { 0 }
            $stateError = if ($heartbeat.PSObject.Properties['StatePersistenceLastError']) { [string]$heartbeat.StatePersistenceLastError } else { 'Unknown state persistence error.' }
            $issues.Add((New-OrchestratorPeerIssue -Key ("StatePersistenceUnavailable|{0}" -f $peerServer.ToUpperInvariant()) -Type 'StatePersistenceUnavailable' -Server $peerServer -Status 'Launches paused' -LastSeen $lastSeenText -AgeMinutes ([math]::Round($ageMinutes, 1)) -Details ("Failed writes: {0}. {1}" -f $failureCount, $stateError)))
        }

        if (-not $script:Settings.PeerJobMonitoringEnabled) { continue }
        $jobAuditPeers.Add([pscustomobject]@{ Server = $peerServer; Folder = $peerFolder; Heartbeat = $heartbeat; LastSeen = $lastSeenText; RunningJobs = $runningJobs; PendingJobs = $pendingJobs })
    }

    # Jobs are audited once every heartbeat is read, so an occurrence held by another server is known.
    $localRunning = @(
        foreach ($localName in @($script:RunningJobs.Keys)) {
            $localOccurrence = $script:RunningJobs[$localName].Occurrence
            [pscustomobject]@{ Name = [string]$localName; ScheduledOccurrence = $(if ($localOccurrence -is [datetime]) { ConvertTo-StateTime -Value $localOccurrence } else { '' }) }
        }
    )
    $clusterActivity.Add([pscustomobject]@{ Server = $localServer; RunningJobs = $localRunning; PendingJobs = @() })

    foreach ($auditPeer in $jobAuditPeers) {
        $peerServer = [string]$auditPeer.Server
        $peerFolder = [string]$auditPeer.Folder
        $heartbeat = $auditPeer.Heartbeat
        $lastSeenText = [string]$auditPeer.LastSeen
        $runningJobs = @($auditPeer.RunningJobs)
        $pendingJobs = @($auditPeer.PendingJobs)
        if ($heartbeat.PSObject.Properties['MaintenanceHealthy'] -and -not $heartbeat.MaintenanceHealthy) {
            $issues.Add((New-OrchestratorPeerIssue -Key ("MaintenanceUnavailable|{0}" -f $peerServer) -Type 'MaintenanceControlUnavailable' -Server $peerServer -Status 'Launches paused' -LastSeen $lastSeenText -Details ([string]$heartbeat.MaintenanceError)))
        }
        $peerStatePath = Join-Path -Path $peerFolder -ChildPath 'Orchestrator-State.json'; $selectedPeerPath = Get-SmartM365JsonReadPath $peerStatePath -Optional; if ($selectedPeerPath) { $peerStatePath = $selectedPeerPath }
        if (-not (Test-Path -LiteralPath $peerStatePath -PathType Leaf)) {
            $issues.Add((New-OrchestratorPeerIssue -Key ("StateMissing|{0}" -f $peerServer.ToUpperInvariant()) -Type 'StateMissing' -Server $peerServer -Status 'Missing' -LastSeen $lastSeenText -Details "Heartbeat is healthy but no orchestrator state file was found at $peerStatePath"))
            continue
        }

        $peerState = $null
        try {
            $peerState = ConvertTo-SmartM365OrchestratorHashtable (Read-OrchestratorSharedJsonDocument -Path $peerStatePath)
            if ($peerState -isnot [hashtable] -or -not $peerState.ContainsKey('Jobs')) { throw 'State file has an unexpected shape.' }
        }
        catch {
            $issues.Add((New-OrchestratorPeerIssue -Key ("StateInvalid|{0}" -f $peerServer.ToUpperInvariant()) -Type 'StateInvalid' -Server $peerServer -Status 'Invalid' -LastSeen $lastSeenText -Details $_.Exception.Message))
            continue
        }

        $auditNow = $Now.AddMinutes(-[int]$script:Settings.PeerJobStartGraceMinutes)
        # A peer paused by low DATA disk space does not start jobs on purpose; that pause is alerted on its own.
        $peerDiskSpaceBlocked = $null -ne $heartbeat -and $heartbeat.PSObject.Properties['DiskSpaceBlocked'] -and [bool]$heartbeat.DiskSpaceBlocked
        foreach ($job in @($script:Manifest.OrderedJobs)) {
            if (-not $job.Enabled -or -not (Test-JobAllowedOnNamedServer -Job $job -ServerName $peerServer)) { continue }
            $expectedOccurrence = Get-LatestPastOccurrence -Job $job -Now $auditNow
            if ($null -eq $expectedOccurrence) { continue }

            # A deliberate scheduling suspension is not a missing-start incident. Server/state
            # health and real run failures are still monitored above and in job supervision.
            if ($peerDiskSpaceBlocked) { continue }
            if ($script:MaintenanceHealthy -and $null -ne $script:MaintenanceControl -and
                ($script:MaintenanceControl.Enabled -or ($script:MaintenanceControl.ResumeAfterUtc -and
                 $expectedOccurrence.ToUniversalTime() -le ([datetimeoffset]::Parse($script:MaintenanceControl.ResumeAfterUtc)).UtcDateTime))) { continue }

            try {
                $claimRecord = Get-SmartM365OrchestratorOccurrenceClaim -ClaimsRootPath $script:Settings.ElectionClaimsPath -JobName ([string]$job.Name) -Occurrence $expectedOccurrence
                if ($null -ne $claimRecord -and $null -ne $claimRecord.Claim) {
                    $claimStatus = [string]$claimRecord.Claim.Status
                    if ($claimStatus -in @('Success', 'CompletedWithWarnings', 'Failed', 'TimedOut', 'Interrupted', 'Cancelled')) { continue }
                    if ($claimStatus -in @('Claimed', 'Running', 'RetryScheduled') -and $claimRecord.Claim.PSObject.Properties['SafeUntilUtc']) {
                        $claimSafeUntilUtc = ConvertTo-OrchestratorUtcTime -Value $claimRecord.Claim.SafeUntilUtc
                        if ($null -ne $claimSafeUntilUtc -and ([datetimeoffset]$Now).ToUniversalTime() -le $claimSafeUntilUtc) { continue }
                    }
                }
            }
            catch {
                Write-OrchestratorRuntimeUpdateWarning -Key ("peer-claim:{0}:{1}:{2}" -f $job.Name, $expectedOccurrence.ToUniversalTime().ToString('o'), $_.Exception.Message) -Message ("Peer monitoring could not read the shared claim for job {0}, occurrence {1}: {2}" -f $job.Name, $expectedOccurrence.ToString('yyyy-MM-dd HH:mm'), $_.Exception.Message) -Now $Now
            }

            $runningMatch = @(
                $runningJobs | Where-Object {
                    if ([string]$_.Name -ine [string]$job.Name) { return $false }
                    $runningOccurrence = ConvertFrom-StateTime -Text ([string]$_.ScheduledOccurrence)
                    return $null -ne $runningOccurrence -and $runningOccurrence -ge $expectedOccurrence.AddSeconds(-1)
                }
            )
            if ($runningMatch.Count -gt 0) { continue }

            $jobState = $null
            if ($peerState.Jobs -is [hashtable] -and $peerState.Jobs.ContainsKey([string]$job.Name)) {
                $jobState = $peerState.Jobs[[string]$job.Name]
            }
            $lastHandled = $null
            if ($jobState -is [hashtable] -and $jobState.ContainsKey('LastScheduledOccurrence')) {
                $lastHandled = ConvertFrom-StateTime -Text ([string]$jobState.LastScheduledOccurrence)
            }
            if ($null -ne $lastHandled -and $lastHandled -ge $expectedOccurrence.AddSeconds(-1)) { continue }

            $pendingMatch = @(
                $pendingJobs | Where-Object {
                    if ([string]$_.Name -ine [string]$job.Name) { return $false }
                    $pendingOccurrence = ConvertFrom-StateTime -Text ([string]$_.ScheduledOccurrence)
                    # A newer due occurrence supersedes the expected one (frequent schedules during the launch grace).
                    return $null -ne $pendingOccurrence -and ($pendingOccurrence - $expectedOccurrence).TotalSeconds -ge -60
                } | Select-Object -First 1
            )
            if ($pendingMatch.Count -eq 1) {
                $pendingReason = [string]$pendingMatch[0].Reason
                if ($pendingReason -in @('PendingRetry', 'BlockedByServerConcurrency', 'WaitingConcurrency', 'LowDiskSpace')) { continue }
                if ($pendingReason -eq 'BlockedByConcurrencyKey') {
                    $blockSafeUntilUtc = if ($pendingMatch[0].PSObject.Properties['BlockSafeUntilUtc']) { ConvertTo-OrchestratorUtcTime -Value $pendingMatch[0].BlockSafeUntilUtc } else { $null }
                    if ($null -ne $blockSafeUntilUtc -and ([datetimeoffset]$Now).ToUniversalTime() -le $blockSafeUntilUtc) { continue }
                    $blocker = if ($pendingMatch[0].PSObject.Properties['BlockingJob']) { [string]$pendingMatch[0].BlockingJob } else { 'unknown' }
                    $blockerServer = if ($pendingMatch[0].PSObject.Properties['BlockingServer']) { [string]$pendingMatch[0].BlockingServer } else { 'unknown' }
                    $concurrencyKey = if ($pendingMatch[0].PSObject.Properties['ConcurrencyKey']) { [string]$pendingMatch[0].ConcurrencyKey } else { [string]$job.ConcurrencyKey }
                    $issues.Add((New-OrchestratorPeerIssue -Key ("ConcurrencyBlockStale|{0}|{1}" -f $peerServer.ToUpperInvariant(), $job.Name) -Type 'ConcurrencyBlockStale' -Server $peerServer -Job ([string]$job.Name) -Status $pendingReason -LastSeen $lastSeenText -AgeMinutes ([math]::Round(($Now - $expectedOccurrence).TotalMinutes, 1)) -Details ("ConcurrencyKey '{0}' remains blocked by job {1} on {2}, but its lease expired or has no valid SafeUntilUtc. {3}" -f $concurrencyKey, $blocker, $blockerServer, [string]$pendingMatch[0].Details)))
                    continue
                }
                if ($pendingReason -eq 'WaitingDependencies') {
                    $dependencyTimeout = [int]$job.DependencyWaitTimeoutMinutes
                    if ($dependencyTimeout -le 0) { $dependencyTimeout = [int]$script:Settings.DependencyWaitTimeoutMinutes }
                    $pendingFirstSeen = ConvertFrom-StateTime -Text ([string]$pendingMatch[0].FirstSeen)
                    if ($dependencyTimeout -le 0 -or ($null -ne $pendingFirstSeen -and ($Now - $pendingFirstSeen).TotalMinutes -lt $dependencyTimeout)) { continue }
                    $issues.Add((New-OrchestratorPeerIssue -Key ("JobDependencyTimeout|{0}|{1}" -f $peerServer.ToUpperInvariant(), $job.Name) -Type 'JobWaitingTooLong' -Server $peerServer -Job ([string]$job.Name) -Status $pendingReason -LastSeen $lastSeenText -AgeMinutes ([math]::Round(($Now - $expectedOccurrence).TotalMinutes, 1)) -Details ([string]$pendingMatch[0].Details)))
                    continue
                }
            }

            # The occurrence may be held by another server still in the election (old owner after a
            # plan change, or a server whose plan is not refreshed yet): not a missed start (1.5.79).
            $elsewhere = Find-OrchestratorClusterOccurrenceActivity -Activity $clusterActivity -JobName ([string]$job.Name) -ExpectedOccurrence $expectedOccurrence -ExcludeServer $peerServer
            if ($null -ne $elsewhere) {
                if ($elsewhere.Kind -eq 'Running') { continue }
                $otherReason = [string]$elsewhere.Entry.Reason
                if ($otherReason -in @('PendingRetry', 'BlockedByServerConcurrency', 'WaitingConcurrency', 'LowDiskSpace')) { continue }
                if ($otherReason -eq 'BlockedByConcurrencyKey') {
                    $otherSafeUntilUtc = if ($elsewhere.Entry.PSObject.Properties['BlockSafeUntilUtc']) { ConvertTo-OrchestratorUtcTime -Value $elsewhere.Entry.BlockSafeUntilUtc } else { $null }
                    if ($null -ne $otherSafeUntilUtc -and ([datetimeoffset]$Now).ToUniversalTime() -le $otherSafeUntilUtc) { continue }
                }
                if ($otherReason -eq 'WaitingDependencies') {
                    $dependencyTimeout = [int]$job.DependencyWaitTimeoutMinutes
                    if ($dependencyTimeout -le 0) { $dependencyTimeout = [int]$script:Settings.DependencyWaitTimeoutMinutes }
                    $otherFirstSeen = ConvertFrom-StateTime -Text ([string]$elsewhere.Entry.FirstSeen)
                    if ($dependencyTimeout -le 0 -or ($null -ne $otherFirstSeen -and ($Now - $otherFirstSeen).TotalMinutes -lt $dependencyTimeout)) { continue }
                    $issues.Add((New-OrchestratorPeerIssue -Key ("JobDependencyTimeout|{0}|{1}" -f ([string]$elsewhere.Server).ToUpperInvariant(), $job.Name) -Type 'JobWaitingTooLong' -Server ([string]$elsewhere.Server) -Job ([string]$job.Name) -Status $otherReason -LastSeen $lastSeenText -AgeMinutes ([math]::Round(($Now - $expectedOccurrence).TotalMinutes, 1)) -Details ([string]$elsewhere.Entry.Details)))
                    continue
                }
            }

            # The peer heartbeat and its PendingJobs snapshot are written separately. Read the
            # shared lease directly so a short publication race cannot become JobNotStarted.
            $leaseBlock = Get-OrchestratorConcurrencyBlockState -Job $job -Now $Now
            if ($null -ne $leaseBlock) {
                if ($leaseBlock.Active) { continue }
                $issues.Add((New-OrchestratorPeerIssue -Key ("ConcurrencyBlockStale|{0}|{1}" -f $peerServer.ToUpperInvariant(), $job.Name) -Type 'ConcurrencyBlockStale' -Server $peerServer -Job ([string]$job.Name) -Status 'BlockedByConcurrencyKey' -LastSeen $lastSeenText -AgeMinutes ([math]::Round(($Now - $expectedOccurrence).TotalMinutes, 1)) -Details ("ConcurrencyKey '{0}' remains blocked by job {1} on {2}, but its shared lease expired or has no valid SafeUntilUtc ({3})." -f $leaseBlock.ConcurrencyKey, $leaseBlock.BlockingJob, $leaseBlock.BlockingServer, $leaseBlock.SafeUntilUtc)))
                continue
            }

            $pendingDescription = if ($pendingMatch.Count -eq 1) { " Peer reports: $([string]$pendingMatch[0].Reason). $([string]$pendingMatch[0].Details)" } else { '' }
            $issues.Add((New-OrchestratorPeerIssue -Key ("JobNotStarted|{0}|{1}" -f $peerServer.ToUpperInvariant(), $job.Name) -Type 'JobNotStarted' -Server $peerServer -Job ([string]$job.Name) -Status 'Not handled' -LastSeen $lastSeenText -AgeMinutes ([math]::Round(($Now - $expectedOccurrence).TotalMinutes, 1)) -Details ("Expected occurrence $($expectedOccurrence.ToString('yyyy-MM-dd HH:mm:ss')) was not recorded after the $($script:Settings.PeerJobStartGraceMinutes)-minute launch grace.$pendingDescription")))
        }
    }

    # A wait seen on another server can be reported while auditing several peers: one issue per key.
    $uniqueIssues = [ordered]@{}
    foreach ($issue in $issues) { if (-not $uniqueIssues.Contains([string]$issue.Key)) { $uniqueIssues[[string]$issue.Key] = $issue } }
    return [pscustomobject]@{
        CheckedAt = $Now
        Issues = @($uniqueIssues.Values)
        Peers = @($peerDetails.ToArray())
    }
}

function Send-OrchestratorPeerMonitoringEmail {
    param(
        [Parameter(Mandatory = $true)]$Snapshot,
        [switch]$Recovery,
        [string]$PreviousSummary = '',
        [ValidateSet('Server', 'Jobs')][string]$Category = 'Jobs'
    )

    $observer = [string]$env:COMPUTERNAME
    if ($Recovery) {
        $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:#107C10;'>Orchestrator peer monitoring recovered</h2>
<p>Observer <b>$(ConvertTo-HtmlText -Text $observer)</b> no longer detects peer heartbeat or scheduled-job issues for tenant <b>$(ConvertTo-HtmlText -Text $Tenant)</b>.</p>
<p><b>Previous incident:</b> $(ConvertTo-HtmlText -Text $PreviousSummary)</p>
<p><b>Recovered at:</b> $($Snapshot.CheckedAt.ToString('yyyy-MM-dd HH:mm:ss'))</p>
<p style='color:#5F6B7A;'>Sent independently by $ScriptName v$ScriptVersion on $(ConvertTo-HtmlText -Text $observer).</p>
</body></html>
"@
        return [bool](Send-OrchestratorMail -Subject "[SmartM365 Orchestrator][$Tenant] Peer monitoring recovered on $observer" -HtmlBody $body)
    }

    $categoryLabel = if ($Category -eq 'Server') { 'server health' } else { 'job schedule' }
    $rows = [System.Collections.Generic.List[string]]::new()
    foreach ($issue in @($Snapshot.Issues)) {
        $rows.Add(("<tr><td style='padding:5px;border:1px solid #DDDDDD;'>{0}</td><td style='padding:5px;border:1px solid #DDDDDD;'>{1}</td><td style='padding:5px;border:1px solid #DDDDDD;'>{2}</td><td style='padding:5px;border:1px solid #DDDDDD;'>{3}</td><td style='padding:5px;border:1px solid #DDDDDD;'>{4}</td><td style='padding:5px;border:1px solid #DDDDDD;'>{5}</td></tr>" -f (ConvertTo-HtmlText -Text $issue.Type), (ConvertTo-HtmlText -Text $issue.Server), (ConvertTo-HtmlText -Text $issue.Job), (ConvertTo-HtmlText -Text $issue.Status), (ConvertTo-HtmlText -Text $issue.AgeMinutes), (ConvertTo-HtmlText -Text $issue.Details)))
    }
    $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:#D13438;'>Orchestrator peer monitoring $categoryLabel alert</h2>
<p>Observer <b>$(ConvertTo-HtmlText -Text $observer)</b> detected $(@($Snapshot.Issues).Count) confirmed $categoryLabel issue(s) for tenant <b>$(ConvertTo-HtmlText -Text $Tenant)</b>.</p>
<table style='border-collapse:collapse;width:100%;'><thead><tr><th style='padding:5px;border:1px solid #DDDDDD;text-align:left;'>Type</th><th style='padding:5px;border:1px solid #DDDDDD;text-align:left;'>Server</th><th style='padding:5px;border:1px solid #DDDDDD;text-align:left;'>Job</th><th style='padding:5px;border:1px solid #DDDDDD;text-align:left;'>Status</th><th style='padding:5px;border:1px solid #DDDDDD;text-align:left;'>Age (min)</th><th style='padding:5px;border:1px solid #DDDDDD;text-align:left;'>Details</th></tr></thead><tbody>$($rows -join '')</tbody></table>
<p>Each healthy orchestrator server performs this check independently. Check the scheduled task, resident PowerShell process, shared heartbeat and per-server state/job-run files.</p>
<p style='color:#5F6B7A;'>Sent independently by $ScriptName v$ScriptVersion on $(ConvertTo-HtmlText -Text $observer).</p>
</body></html>
"@
    return [bool](Send-OrchestratorMail -Subject "[SmartM365 Orchestrator][$Tenant] Peer $categoryLabel alert from $observer" -HtmlBody $body -IsError)
}

function Invoke-OrchestratorPeerMonitoring {
    param([Parameter(Mandatory = $true)][datetime]$Now)

    if (-not $script:Settings.PeerMonitoringEnabled) { return }
    $expectedPeers = @($script:Settings.ExpectedOrchestratorServers | Where-Object { [string]$_ -ine [string]$env:COMPUTERNAME })
    if ($expectedPeers.Count -eq 0) { return }
    if ($script:LastPeerMonitoringCheckTime -ne [datetime]::MinValue -and ($Now - $script:LastPeerMonitoringCheckTime).TotalSeconds -lt [int]$script:Settings.PeerMonitoringCheckIntervalSeconds) { return }
    $script:LastPeerMonitoringCheckTime = $Now

    $monitorState = Get-OrchestratorPeerMonitoringState
    $snapshot = Get-OrchestratorPeerHealthSnapshot -Now $Now
    $issues = @($snapshot.Issues)
    $required = [math]::Max(1, [int]$script:Settings.PeerMonitoringConfirmationChecks)

    # Every issue is confirmed on its own (1.5.78): an issue that appears or clears elsewhere does not
    # restart the count of the others, so an evolving incident is not reported as 1/2 again and again.
    if ($monitorState.IssueSeenCount -isnot [hashtable]) { $monitorState.IssueSeenCount = @{} }
    $seen = @{}
    foreach ($issue in $issues) {
        $key = [string]$issue.Key
        $previous = if ($monitorState.IssueSeenCount.ContainsKey($key)) { [int]$monitorState.IssueSeenCount[$key] } else { 0 }
        $seen[$key] = $previous + 1
    }
    $monitorState.IssueSeenCount = $seen
    $confirmed = @($issues | Where-Object { [int]$seen[[string]$_.Key] -ge $required })
    $candidates = @($issues | Where-Object { [int]$seen[[string]$_.Key] -lt $required })
    if ($candidates.Count -gt 0) {
        # Unconfirmed observations (share latency, file being written) usually clear at the next check: INFO.
        $candidateSummary = @($candidates | ForEach-Object { '{0} ({1}/{2})' -f (Format-OrchestratorPeerIssue -Issue $_), $seen[[string]$_.Key], $required }) -join '; '
        Write-OrchestratorLog -Message ("Peer monitoring candidate issue: {0}" -f $candidateSummary)
    }
    $issueKey = @($confirmed | ForEach-Object { [string]$_.Key } | Sort-Object -Unique) -join "`n"
    $summary = @($confirmed | ForEach-Object { Format-OrchestratorPeerIssue -Issue $_ }) -join '; '
    $alertPaths = Get-OrchestratorPeerAlertPaths

    if ($confirmed.Count -eq 0) {
        $monitorState.HealthyCount = [int]$monitorState.HealthyCount + 1
        if (-not [string]::IsNullOrWhiteSpace([string]$monitorState.ActiveIssueKey) -and [int]$monitorState.HealthyCount -ge $required) {
            if (-not $script:Settings.PeerRecoveryEmailEnabled) {
                Write-OrchestratorLog -Message ("Peer monitoring recovered; recovery email disabled. Previous issues: {0}" -f $monitorState.ActiveIssueSummary)
                Reset-OrchestratorPeerMonitoringIncident -State $monitorState
                return
            }
            $lastAttempt = ConvertFrom-OrchestratorPeerMonitorTime -Value ([string]$monitorState.LastRecoveryAttemptUtc)
            if ($null -ne $lastAttempt -and ($Now - $lastAttempt).TotalMinutes -lt [int]$script:Settings.PeerAlertMailRetryMinutes) { return }
            # One recovery mail for the cluster: the first server that recovers sends it and clears the
            # shared alert entries; the others then only close their own incident.
            $lock = Enter-OrchestratorSharePointMirrorLock -Path $alertPaths.LockPath -StaleMinutes 10
            if ($null -eq $lock) { return }
            try {
                $monitorState.LastRecoveryAttemptUtc = $Now.ToUniversalTime().ToString('o')
                $shared = Read-OrchestratorPeerAlertState -Path $alertPaths.Path -Now $Now
                $activeKeys = @(([string]$monitorState.ActiveIssueKey) -split "`n" | Where-Object { $_ })
                $stillShared = @($activeKeys | Where-Object { $shared.ContainsKey($_) })
                if ($stillShared.Count -eq 0) {
                    Write-OrchestratorLog -Message ("Peer monitoring recovered; the recovery email was already sent by another server. Previous issues: {0}" -f $monitorState.ActiveIssueSummary)
                    Reset-OrchestratorPeerMonitoringIncident -State $monitorState
                    return
                }
                if (Send-OrchestratorPeerMonitoringEmail -Snapshot $snapshot -Recovery -PreviousSummary ([string]$monitorState.ActiveIssueSummary)) {
                    Write-OrchestratorLog -Message ("Peer monitoring recovery email sent. Previous issues: {0}" -f $monitorState.ActiveIssueSummary)
                    foreach ($key in $stillShared) { $shared.Remove($key) }
                    Save-OrchestratorPeerAlertState -Path $alertPaths.Path -Issues $shared
                    Reset-OrchestratorPeerMonitoringIncident -State $monitorState
                }
            }
            finally { Exit-OrchestratorSharePointMirrorLock -LockStream $lock -Path $alertPaths.LockPath }
        }
        return
    }

    $monitorState.HealthyCount = 0
    if ($monitorState.IssueLastAlertUtc -isnot [hashtable]) { $monitorState.IssueLastAlertUtc = @{} }
    if ($monitorState.IssueLastAttemptUtc -isnot [hashtable]) { $monitorState.IssueLastAttemptUtc = @{} }
    $currentIssueKeys = @($confirmed | ForEach-Object { [string]$_.Key } | Sort-Object -Unique)
    foreach ($storedKey in @($monitorState.IssueLastAlertUtc.Keys)) {
        if ($storedKey -notin $currentIssueKeys) { $monitorState.IssueLastAlertUtc.Remove($storedKey) }
    }
    foreach ($storedKey in @($monitorState.IssueLastAttemptUtc.Keys)) {
        if ($storedKey -notin $currentIssueKeys) { $monitorState.IssueLastAttemptUtc.Remove($storedKey) }
    }

    $dueIssues = @(
        foreach ($issue in $confirmed) {
            $key = [string]$issue.Key
            $lastAlert = if ($monitorState.IssueLastAlertUtc.ContainsKey($key)) { ConvertFrom-OrchestratorPeerMonitorTime -Value ([string]$monitorState.IssueLastAlertUtc[$key]) } else { $null }
            $lastAttempt = if ($monitorState.IssueLastAttemptUtc.ContainsKey($key)) { ConvertFrom-OrchestratorPeerMonitorTime -Value ([string]$monitorState.IssueLastAttemptUtc[$key]) } else { $null }
            $alertDue = $null -eq $lastAlert -or ($Now - $lastAlert).TotalMinutes -ge [int]$script:Settings.PeerAlertReminderMinutes
            $retryDue = $null -eq $lastAttempt -or ($Now - $lastAttempt).TotalMinutes -ge [int]$script:Settings.PeerAlertMailRetryMinutes
            if ($alertDue -and $retryDue) { $issue }
        }
    )
    if ($dueIssues.Count -eq 0) { return }

    # One alert per issue for the cluster (1.5.78): every server monitors every peer, so the alerts
    # already sent are shared in Orchestrator-PeerAlert.json under a lock. An issue alerted by another
    # server within PeerAlertReminderMinutes is only acknowledged here.
    $lock = Enter-OrchestratorSharePointMirrorLock -Path $alertPaths.LockPath -StaleMinutes 10
    if ($null -eq $lock) { return }
    $sentAny = $false
    $acknowledged = $false
    try {
        $shared = Read-OrchestratorPeerAlertState -Path $alertPaths.Path -Now $Now
        $toSend = [System.Collections.Generic.List[object]]::new()
        $alreadySent = [System.Collections.Generic.List[string]]::new()
        foreach ($issue in $dueIssues) {
            $key = [string]$issue.Key
            $entry = if ($shared.ContainsKey($key)) { $shared[$key] } else { $null }
            $sharedSent = if ($null -ne $entry) { ConvertFrom-OrchestratorPeerMonitorTime -Value ([string]$entry.SentAtUtc) } else { $null }
            if ($null -ne $sharedSent -and ($Now.ToUniversalTime() - $sharedSent.ToUniversalTime()).TotalMinutes -lt [int]$script:Settings.PeerAlertReminderMinutes) {
                $monitorState.IssueLastAlertUtc[$key] = $sharedSent.ToUniversalTime().ToString('o')
                $alreadySent.Add(('{0} (by {1})' -f (Format-OrchestratorPeerIssue -Issue $issue), [string]$entry.Observer))
                $acknowledged = $true
            }
            else { $toSend.Add($issue) }
        }
        if ($alreadySent.Count -gt 0) {
            Write-OrchestratorLog -Message ("Peer monitoring alert already sent by another server: {0}" -f ($alreadySent -join '; '))
        }
        $alertGroups = @(
            [pscustomobject]@{ Category = 'Server'; Issues = @($toSend | Where-Object { [string]::IsNullOrWhiteSpace([string]$_.Job) }) }
            [pscustomobject]@{ Category = 'Jobs'; Issues = @($toSend | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.Job) }) }
        )
        foreach ($group in $alertGroups) {
            if ($group.Issues.Count -eq 0) { continue }
            $attemptUtc = $Now.ToUniversalTime().ToString('o')
            foreach ($issue in $group.Issues) { $monitorState.IssueLastAttemptUtc[[string]$issue.Key] = $attemptUtc }
            $groupSnapshot = [pscustomobject]@{ CheckedAt = $snapshot.CheckedAt; Issues = @($group.Issues); Peers = @($snapshot.Peers) }
            if (Send-OrchestratorPeerMonitoringEmail -Snapshot $groupSnapshot -Category $group.Category) {
                foreach ($issue in $group.Issues) {
                    $monitorState.IssueLastAlertUtc[[string]$issue.Key] = $attemptUtc
                    $shared[[string]$issue.Key] = [pscustomobject]@{ SentAtUtc = $attemptUtc; Observer = [string]$env:COMPUTERNAME }
                }
                $groupSummary = @($group.Issues | ForEach-Object { Format-OrchestratorPeerIssue -Issue $_ }) -join '; '
                Write-OrchestratorLog -Message ("Peer monitoring {0} alert sent: {1}" -f $group.Category.ToLowerInvariant(), $groupSummary) -Level WARN
                $sentAny = $true
            }
        }
        if ($sentAny) { Save-OrchestratorPeerAlertState -Path $alertPaths.Path -Issues $shared }
    }
    finally { Exit-OrchestratorSharePointMirrorLock -LockStream $lock -Path $alertPaths.LockPath }
    if ($sentAny -or $acknowledged) {
        $monitorState.ActiveIssueKey = $issueKey
        $monitorState.ActiveIssueSummary = $summary
        $monitorState.LastAlertUtc = $Now.ToUniversalTime().ToString('o')
    }
}

function Format-OrchestratorPeerIssue {
    param([Parameter(Mandatory = $true)]$Issue)
    if ($Issue.Job) { return "$($Issue.Server)/$($Issue.Job): $($Issue.Type)" }
    if ($Issue.Server) { return "$($Issue.Server): $($Issue.Type)" }
    return [string]$Issue.Type
}

function Reset-OrchestratorPeerMonitoringIncident {
    param([Parameter(Mandatory = $true)][hashtable]$State)
    $State.ActiveIssueKey = ''
    $State.ActiveIssueSummary = ''
    $State.IssueLastAlertUtc = @{}
    $State.IssueLastAttemptUtc = @{}
    $State.LastRecoveryAttemptUtc = ''
}

function Get-OrchestratorPeerAlertPaths {
    [pscustomobject]@{
        Path = Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath 'Orchestrator-PeerAlert.json'
        LockPath = Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath 'Orchestrator-PeerAlert.lock'
    }
}

function Read-OrchestratorPeerAlertState {
    # Shared alerts already sent, by issue key: @{ SentAtUtc; Observer }. Entries older than two reminder
    # periods are dropped (an incident without recovery mail must not block the next alert forever).
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][datetime]$Now)
    $result = @{}
    try {
        $selected = Get-SmartM365JsonReadPath $Path -Optional
        if (-not $selected) { return $result }
        $document = (Read-SmartM365JsonDocument -Path $selected).Document
        if ($null -eq $document -or -not $document.PSObject.Properties['Issues'] -or $null -eq $document.Issues) { return $result }
        $maximumAgeMinutes = 2 * [math]::Max(1, [int]$script:Settings.PeerAlertReminderMinutes)
        foreach ($property in @($document.Issues.PSObject.Properties)) {
            $sentAt = ConvertFrom-OrchestratorPeerMonitorTime -Value ([string]$property.Value.SentAtUtc)
            if ($null -eq $sentAt -or ($Now.ToUniversalTime() - $sentAt.ToUniversalTime()).TotalMinutes -gt $maximumAgeMinutes) { continue }
            $result[$property.Name] = [pscustomobject]@{ SentAtUtc = [string]$property.Value.SentAtUtc; Observer = [string]$property.Value.Observer }
        }
    }
    catch {
        Write-OrchestratorRuntimeUpdateWarning -Key ('peer-alert-read:' + $_.Exception.Message) -Message ("Shared peer alert state unreadable; it restarts empty: {0}" -f $_.Exception.Message) -Now $Now
    }
    return $result
}

function Save-OrchestratorPeerAlertState {
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][hashtable]$Issues)
    $ordered = [ordered]@{}
    foreach ($key in @($Issues.Keys | Sort-Object)) { $ordered[$key] = $Issues[$key] }
    $document = [ordered]@{ SchemaVersion = 1; UpdatedAtUtc = [datetime]::UtcNow.ToString('o'); UpdatedBy = [string]$env:COMPUTERNAME; Issues = [pscustomobject]$ordered }
    try { Write-FileAtomically -Path $Path -Content ($document | ConvertTo-Json -Depth 5) }
    catch { Write-OrchestratorLog -Message ("Shared peer alert state could not be saved; another server may repeat the mail: {0}" -f $_.Exception.Message) -Level WARN }
}
# ==========================================================
# Authenticode validation (optional, audit/enforce)
# ==========================================================
function ConvertTo-OrchestratorStringList {
    param([AllowNull()]$Value)

    if ($null -eq $Value) { return @() }
    if ($Value -is [string]) { return @($Value -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
    return @($Value | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
}

function Resolve-OrchestratorAuthenticodeCertificatePath {
    param([Parameter(Mandatory = $true)][string]$Path)

    if ([System.IO.Path]::IsPathRooted($Path)) {
        return [System.IO.Path]::GetFullPath($Path)
    }

    return [System.IO.Path]::GetFullPath((Join-Path -Path $PSScriptRoot -ChildPath $Path))
}

function Install-OrchestratorAuthenticodeTrustedCertificates {
    if (-not $script:Settings.AuthenticodeValidationEnabled) { return }
    if (-not $script:Settings.AuthenticodeInstallTrustedCertificates) { return }

    $certificatePaths = @(ConvertTo-OrchestratorStringList -Value $script:Settings.AuthenticodeTrustedCertificatePaths)
    if ($certificatePaths.Count -eq 0) {
        Write-OrchestratorLog -Message 'Authenticode trust install enabled but no AuthenticodeTrustedCertificatePaths are configured.' -Level WARN
        return
    }

    $targetStores = @()
    if ($script:Settings.AuthenticodeInstallTrustedRoot) { $targetStores += 'Root' }
    if ($script:Settings.AuthenticodeInstallTrustedPublisher) { $targetStores += 'TrustedPublisher' }
    if ($targetStores.Count -eq 0) {
        Write-OrchestratorLog -Message 'Authenticode trust install enabled but both target stores are disabled.' -Level WARN
        return
    }

    foreach ($configuredPath in $certificatePaths) {
        $certPath = Resolve-OrchestratorAuthenticodeCertificatePath -Path $configuredPath
        if (-not (Test-Path -LiteralPath $certPath)) {
            $message = "Authenticode trusted certificate file not found: $certPath"
            $level = if ($script:Settings.AuthenticodeValidationMode -eq 'Enforce') { 'ERROR' } else { 'WARN' }
            Write-OrchestratorLog -Message $message -Level $level
            if ($script:Settings.AuthenticodeValidationMode -eq 'Enforce') { throw $message }
            continue
        }

        $cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($certPath)
        $thumbprint = ([string]$cert.Thumbprint).Replace(' ', '').ToUpperInvariant()
        $allowedThumbprints = @($script:Settings.AuthenticodeAllowedThumbprints)
        if ($allowedThumbprints.Count -gt 0 -and $allowedThumbprints -notcontains $thumbprint) {
            $message = "Authenticode trusted certificate skipped because thumbprint $thumbprint is not in AuthenticodeAllowedThumbprints: $certPath"
            $level = if ($script:Settings.AuthenticodeValidationMode -eq 'Enforce') { 'ERROR' } else { 'WARN' }
            Write-OrchestratorLog -Message $message -Level $level
            if ($script:Settings.AuthenticodeValidationMode -eq 'Enforce') { throw $message }
            continue
        }

        foreach ($storeName in $targetStores) {
            # Already trusted machine-wide (Install-WorkplaceCloudHub-CodeSigningCertificate.cmd): adding it to
            # CurrentUser\Root needs an interactive confirmation that a scheduled task cannot give (1.5.77).
            $machineStore = [System.Security.Cryptography.X509Certificates.X509Store]::new($storeName, [System.Security.Cryptography.X509Certificates.StoreLocation]::LocalMachine)
            $machineTrusted = $false
            try {
                $machineStore.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadOnly)
                $machineTrusted = @($machineStore.Certificates | Where-Object { ([string]$_.Thumbprint).Replace(' ', '').ToUpperInvariant() -eq $thumbprint }).Count -gt 0
            }
            catch { $machineTrusted = $false }
            finally { $machineStore.Close() }
            if ($machineTrusted) {
                Write-OrchestratorLog -Message ("Authenticode trusted certificate already present: store=LocalMachine\{0}; thumbprint={1}; subject={2}" -f $storeName, $thumbprint, $cert.Subject)
                continue
            }
            $store = [System.Security.Cryptography.X509Certificates.X509Store]::new($storeName, [System.Security.Cryptography.X509Certificates.StoreLocation]::CurrentUser)
            try {
                $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite)
                $existing = @($store.Certificates | Where-Object { ([string]$_.Thumbprint).Replace(' ', '').ToUpperInvariant() -eq $thumbprint })
                if ($existing.Count -gt 0) {
                    Write-OrchestratorLog -Message ("Authenticode trusted certificate already present: store=CurrentUser\{0}; thumbprint={1}; subject={2}" -f $storeName, $thumbprint, $cert.Subject)
                }
                else {
                    $store.Add($cert)
                    Write-OrchestratorLog -Message ("Authenticode trusted certificate installed: store=CurrentUser\{0}; thumbprint={1}; subject={2}; source={3}" -f $storeName, $thumbprint, $cert.Subject, $certPath)
                }
            }
            catch {
                $message = "Authenticode trusted certificate install failed: store=CurrentUser\$storeName; thumbprint=$thumbprint; error=$($_.Exception.Message)"
                $level = if ($script:Settings.AuthenticodeValidationMode -eq 'Enforce') { 'ERROR' } else { 'WARN' }
                Write-OrchestratorLog -Message $message -Level $level
                if ($script:Settings.AuthenticodeValidationMode -eq 'Enforce') { throw $message }
            }
            finally {
                if ($store) { $store.Close() }
            }
        }
    }
}

function Get-OrchestratorAuthenticodeFileList {
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][string]$ScriptFullPath
    )

    $items = New-Object System.Collections.Generic.List[object]
    $items.Add([pscustomobject]@{ Role = 'JobScript'; Path = $ScriptFullPath })

    if ($script:Settings.AuthenticodeCheckCoreModule) {
        $coreManifest = [string]$script:Settings.CoreModulePath
        if (-not [string]::IsNullOrWhiteSpace($coreManifest)) {
            $items.Add([pscustomobject]@{ Role = 'SmartM365.Core manifest'; Path = $coreManifest })
            $coreScript = Join-Path -Path (Split-Path -Path $coreManifest -Parent) -ChildPath 'SmartM365.Core.psm1'
            $items.Add([pscustomobject]@{ Role = 'SmartM365.Core module'; Path = $coreScript })
        }
    }

    if ($Job.PSObject.Properties['LaunchEngine'] -and $Job.LaunchEngine) {
        $items.Add([pscustomobject]@{ Role = 'SmartInventory launch module'; Path = $script:LaunchModulePath })
    }

    if ($script:Settings.AuthenticodeCheckWindowsPowerShellModule -and $Job.PowerShellEdition -eq 'WindowsPowerShell') {
        $coreRoot = Split-Path -Path ([string]$script:Settings.CoreModulePath) -Parent
        $ps5Root = Join-Path -Path $coreRoot -ChildPath 'Compatibility\WindowsPowerShell5'
        foreach ($name in @('SmartM365-WindowsPowerShell5.psd1', 'SmartM365-WindowsPowerShell5.psm1')) {
            $candidate = Join-Path -Path $ps5Root -ChildPath $name
            if (Test-Path -LiteralPath $candidate) {
                $items.Add([pscustomobject]@{ Role = 'SmartM365 WindowsPowerShell5 compatibility'; Path = $candidate })
            }
        }
    }

    return $items.ToArray()
}

function Test-OrchestratorAuthenticodeFile {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Role
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        return [pscustomobject]@{
            Role = $Role
            Path = $Path
            Status = 'Missing'
            Thumbprint = ''
            Subject = ''
            Signer = ''
            IsValid = $false
            Detail = 'File not found.'
        }
    }

    try {
        $signature = Get-AuthenticodeSignature -FilePath $Path -ErrorAction Stop
        $thumbprint = ''
        $subject = ''
        if ($signature.SignerCertificate) {
            $thumbprint = [string]$signature.SignerCertificate.Thumbprint
            $subject = [string]$signature.SignerCertificate.Subject
        }

        $allowedThumbprints = @($script:Settings.AuthenticodeAllowedThumbprints)
        $thumbprintAllowed = $true
        if ($allowedThumbprints.Count -gt 0) {
            $thumbprintAllowed = $false
            if (-not [string]::IsNullOrWhiteSpace($thumbprint)) {
                $thumbprintAllowed = ($allowedThumbprints -contains $thumbprint.ToUpperInvariant())
            }
        }

        $isValid = ([string]$signature.Status -eq 'Valid') -and $thumbprintAllowed
        $detail = [string]$signature.StatusMessage
        if ([string]::IsNullOrWhiteSpace($detail)) { $detail = [string]$signature.Status }
        if ([string]$signature.Status -eq 'Valid' -and -not $thumbprintAllowed) {
            $detail = 'Signature is valid, but the signer thumbprint is not in AuthenticodeAllowedThumbprints.'
        }

        return [pscustomobject]@{
            Role = $Role
            Path = $Path
            Status = [string]$signature.Status
            Thumbprint = $thumbprint
            Subject = $subject
            Signer = $subject
            IsValid = $isValid
            Detail = $detail
        }
    }
    catch {
        return [pscustomobject]@{
            Role = $Role
            Path = $Path
            Status = 'Error'
            Thumbprint = ''
            Subject = ''
            Signer = ''
            IsValid = $false
            Detail = $_.Exception.Message
        }
    }
}

function Get-OrchestratorFileFingerprint {
    param([Parameter(Mandatory = $true)][string]$Path)

    $hash = Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop
    return [string]$hash.Hash
}

function Get-OrchestratorRuntimeSnapshot {
    $scriptPath = [string]$script:Settings.OrchestratorScriptPath
    $coreManifestPath = [string]$script:Settings.CoreModulePath
    $coreModulePath = Join-Path -Path (Split-Path -Path $coreManifestPath -Parent) -ChildPath 'SmartM365.Core.psm1'
    $distributedModulePath = [string]$script:Settings.DistributedModulePath
    $managementModulePath = [string]$script:Settings.ManagementModulePath
    $pipelineModulePath = [string]$script:Settings.PipelineModulePath
    $maintenanceModulePath = Join-Path (Split-Path $scriptPath -Parent) 'SmartM365.Orchestrator.Maintenance.psm1'
    $jobStopModulePath = Join-Path (Split-Path $scriptPath -Parent) 'SmartM365.Orchestrator.JobStop.psm1'
    $maintenanceTokens=$null; $maintenanceErrors=$null
    [void][Management.Automation.Language.Parser]::ParseFile($maintenanceModulePath,[ref]$maintenanceTokens,[ref]$maintenanceErrors)
    if (@($maintenanceErrors).Count -gt 0) { throw ('Maintenance module parser validation failed: ' + (($maintenanceErrors | ForEach-Object Message) -join '; ')) }

    $distributedTokens = $null
    $distributedParseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($distributedModulePath, [ref]$distributedTokens, [ref]$distributedParseErrors)
    if (@($distributedParseErrors).Count -gt 0) {
        $distributedParseSummary = @($distributedParseErrors | ForEach-Object { $_.Message }) -join '; '
        throw "Distributed orchestrator module parser validation failed: $distributedParseSummary"
    }

    $managementTokens = $null
    $managementParseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($managementModulePath, [ref]$managementTokens, [ref]$managementParseErrors)
    if (@($managementParseErrors).Count -gt 0) {
        $managementParseSummary = @($managementParseErrors | ForEach-Object { $_.Message }) -join '; '
        throw "Management orchestrator module parser validation failed: $managementParseSummary"
    }

    $pipelineTokens = $null
    $pipelineParseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($pipelineModulePath, [ref]$pipelineTokens, [ref]$pipelineParseErrors)
    if (@($pipelineParseErrors).Count -gt 0) {
        $pipelineParseSummary = @($pipelineParseErrors | ForEach-Object { $_.Message }) -join '; '
        throw "Pipeline orchestrator module parser validation failed: $pipelineParseSummary"
    }
    $jobStopTokens = $null; $jobStopParseErrors = $null
    [void][Management.Automation.Language.Parser]::ParseFile($jobStopModulePath, [ref]$jobStopTokens, [ref]$jobStopParseErrors)
    if (@($jobStopParseErrors).Count -gt 0) {
        throw ('Job stop module parser validation failed: ' + (($jobStopParseErrors | ForEach-Object Message) -join '; '))
    }

    $tokens = $null
    $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$parseErrors)
    if (@($parseErrors).Count -gt 0) {
        $parseSummary = @($parseErrors | ForEach-Object { $_.Message }) -join '; '
        throw "Orchestrator parser validation failed: $parseSummary"
    }

    $scriptText = Get-Content -LiteralPath $scriptPath -Raw -ErrorAction Stop
    $versionMatch = [regex]::Match($scriptText, '(?m)^\s*\$ScriptVersion\s*=\s*["''](?<Version>\d+\.\d+\.\d+)["'']\s*$')
    if (-not $versionMatch.Success) {
        throw "Orchestrator ScriptVersion could not be read from $scriptPath"
    }

    $coreManifest = Import-PowerShellDataFile -LiteralPath $coreManifestPath -ErrorAction Stop
    if ($null -eq $coreManifest.ModuleVersion) {
        throw "SmartM365.Core ModuleVersion is missing from $coreManifestPath"
    }

    $scriptFileFingerprint = Get-OrchestratorFileFingerprint -Path $scriptPath
    $distributedModuleFingerprint = Get-OrchestratorFileFingerprint -Path $distributedModulePath
    $managementModuleFingerprint = Get-OrchestratorFileFingerprint -Path $managementModulePath
    $pipelineModuleFingerprint = Get-OrchestratorFileFingerprint -Path $pipelineModulePath
    $maintenanceModuleFingerprint = Get-OrchestratorFileFingerprint -Path $maintenanceModulePath
    $jobStopModuleFingerprint = Get-OrchestratorFileFingerprint -Path $jobStopModulePath
    $scriptFingerprint = $scriptFileFingerprint + '|' + $distributedModuleFingerprint + '|' + $managementModuleFingerprint + '|' + $pipelineModuleFingerprint + '|' + $maintenanceModuleFingerprint + '|' + $jobStopModuleFingerprint
    $coreManifestFingerprint = Get-OrchestratorFileFingerprint -Path $coreManifestPath
    $coreModuleFingerprint = Get-OrchestratorFileFingerprint -Path $coreModulePath
    $scriptVersionOnDisk = [version]$versionMatch.Groups['Version'].Value
    $coreVersionOnDisk = [version][string]$coreManifest.ModuleVersion

    return [pscustomobject]@{
        ScriptPath = $scriptPath
        ScriptVersion = $scriptVersionOnDisk
        ScriptFingerprint = $scriptFingerprint
        DistributedModulePath = $distributedModulePath
        DistributedModuleFingerprint = $distributedModuleFingerprint
        ManagementModulePath = $managementModulePath
        ManagementModuleFingerprint = $managementModuleFingerprint
        PipelineModulePath = $pipelineModulePath
        PipelineModuleFingerprint = $pipelineModuleFingerprint
        MaintenanceModulePath = $maintenanceModulePath
        MaintenanceModuleFingerprint = $maintenanceModuleFingerprint
        JobStopModulePath = $jobStopModulePath
        JobStopModuleFingerprint = $jobStopModuleFingerprint
        CoreManifestPath = $coreManifestPath
        CoreModulePath = $coreModulePath
        CoreVersion = $coreVersionOnDisk
        CoreFingerprint = ('{0}|{1}' -f $coreManifestFingerprint, $coreModuleFingerprint)
        Identity = ('script={0}|{1};core={2}|{3}' -f $scriptVersionOnDisk, $scriptFingerprint, $coreVersionOnDisk, $coreManifestFingerprint + '|' + $coreModuleFingerprint)
    }
}

function Write-OrchestratorRuntimeUpdateWarning {
    param(
        [Parameter(Mandatory = $true)][string]$Key,
        [Parameter(Mandatory = $true)][string]$Message,
        [datetime]$Now = (Get-Date),
        [ValidateSet('INFO', 'WARN')][string]$Level = 'WARN'
    )

    if ($script:RuntimeUpdateWarnings.ContainsKey($Key)) {
        return
    }

    $script:RuntimeUpdateWarnings[$Key] = $Now
    Write-OrchestratorLog -Message $Message -Level $Level
}

function Send-OrchestratorRuntimeUpdateEmail {
    param(
        [Parameter(Mandatory = $true)]$Candidate,
        [datetime]$DetectedAt = (Get-Date)
    )

    if ([string]$script:LastRuntimeUpdateMailIdentity -eq [string]$Candidate.Identity) { return $true }

    $baseline = $script:RuntimeUpdateBaseline
    $orchestratorChanged = $Candidate.ScriptVersion.CompareTo($baseline.ScriptVersion) -gt 0
    $coreChanged = $Candidate.CoreVersion.CompareTo($baseline.CoreVersion) -gt 0
    $changedComponents = @()
    if ($orchestratorChanged) { $changedComponents += 'SmartM365 Inventory Orchestrator' }
    if ($coreChanged) { $changedComponents += 'SmartM365.Core' }
    if ($changedComponents.Count -eq 0) { $changedComponents = @('Runtime files') }

    $rows = @(
        @('Tenant', $Tenant),
        @('Detected by server', $env:COMPUTERNAME),
        @('Detected at', $DetectedAt.ToString('yyyy-MM-dd HH:mm:ss zzz')),
        @('Changed components', ($changedComponents -join ', ')),
        @('Orchestrator version', ('{0} -> {1}' -f $baseline.ScriptVersion, $Candidate.ScriptVersion)),
        @('SmartM365.Core version', ('{0} -> {1}' -f $baseline.CoreVersion, $Candidate.CoreVersion)),
        @('Validation', 'Stable, parser-valid and Authenticode-approved'),
        @('Action', 'Clean runtime recycle requested'),
        @('Detached jobs still supervised', [string]$script:RunningJobs.Count)
    )
    $htmlRows = @(
        foreach ($row in $rows) {
            '<tr><td style="padding:4px 10px;border:1px solid #DDDDDD;"><b>{0}</b></td><td style="padding:4px 10px;border:1px solid #DDDDDD;">{1}</td></tr>' -f (ConvertTo-HtmlText -Text ([string]$row[0])), (ConvertTo-HtmlText -Text ([string]$row[1]))
        }
    ) -join [Environment]::NewLine
    $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:#0078D4;'>New SmartM365 orchestrator runtime version detected</h2>
<p>The resident process validated a newer signed runtime and will recycle cleanly. Running inventory children remain detached and will be re-adopted by the next instance.</p>
<table style='border-collapse:collapse;'>$htmlRows</table>
<p style='color:#5F6B7A;'>Sent by $ScriptName v$ScriptVersion on $(ConvertTo-HtmlText -Text $env:COMPUTERNAME).</p>
</body></html>
"@
    $subject = '[SmartM365 Orchestrator][{0}] Runtime update detected: {1} -> {2}' -f $Tenant, $baseline.ScriptVersion, $Candidate.ScriptVersion
    $sent = [bool](Send-OrchestratorMail -Subject $subject -HtmlBody $body)
    if ($sent) { $script:LastRuntimeUpdateMailIdentity = [string]$Candidate.Identity }
    return $sent
}

function Send-OrchestratorRuntimeUpdateEmailBounded {
    # The shared Core deadline bounds Graph token, send and retry waits together.
    # SMTP has no equivalent deadline in the shared helper; do not hold a recycle on it.
    param([Parameter(Mandatory)]$Candidate, [datetime]$DetectedAt = (Get-Date))
    if ([string]$script:Settings.SendMailMode -ne 'Graph') {
        Write-OrchestratorLog -Level WARN -Message 'Runtime update email skipped: a bounded notification is unavailable for this mail mode; the recycle continues.'
        return $false
    }
    $command = Get-Command Send-SmartM365Mail -ErrorAction SilentlyContinue
    $module = if ($command) { $command.Module } else { $null }
    if ($null -eq $module -or $module.Name -ne 'SmartM365.Core') {
        Write-OrchestratorLog -Level WARN -Message 'Runtime update email skipped: the bounded Graph mail helper is unavailable; the recycle continues.'
        return $false
    }
    $previous = & $module { Get-Variable -Name SmartM365NetworkDeadline -Scope Script -ValueOnly -ErrorAction SilentlyContinue }
    $deadline = [pscustomobject]@{ ExpiresAtUtc=[datetime]::UtcNow.AddSeconds(15); Label='Runtime update notification'; Minutes=0.25 }
    if ($null -ne $previous -and $previous.ExpiresAtUtc -lt $deadline.ExpiresAtUtc) { $deadline = $previous }
    try {
        & $module { param($value) $script:SmartM365NetworkDeadline = $value } $deadline
        return [bool](Send-OrchestratorRuntimeUpdateEmail -Candidate $Candidate -DetectedAt $DetectedAt)
    }
    finally { & $module { param($value) $script:SmartM365NetworkDeadline = $value } $previous }
}

function Test-OrchestratorRuntimeUpdate {
    param([datetime]$Now = (Get-Date))

    if (-not $script:Settings.AutoRecycleOnRuntimeUpdate) { return $false }
    if ($script:LastRuntimeUpdateCheckUtc -ne [datetime]::MinValue -and
        $Now.ToUniversalTime() -lt $script:LastRuntimeUpdateCheckUtc.AddSeconds($script:Settings.RuntimeUpdateCheckIntervalSeconds)) {
        return $false
    }
    $script:LastRuntimeUpdateCheckUtc = $Now.ToUniversalTime()

    try {
        $candidate = Get-OrchestratorRuntimeSnapshot
    }
    catch {
        $script:RuntimeUpdateCandidateIdentity = ''
        $script:RuntimeUpdateCandidateStableCount = 0
        Write-OrchestratorRuntimeUpdateWarning -Key ('snapshot|' + $_.Exception.Message) -Message ("Runtime update ignored because validation could not read a complete runtime: {0}" -f $_.Exception.Message) -Now $Now
        return $false
    }

    $scriptVersionComparison = $candidate.ScriptVersion.CompareTo($script:RuntimeUpdateBaseline.ScriptVersion)
    $scriptHashChanged = $candidate.ScriptFingerprint -ne $script:RuntimeUpdateBaseline.ScriptFingerprint
    $coreVersionComparison = 0
    $coreHashChanged = $false
    if ($script:Settings.MonitorCoreModuleVersion) {
        $coreVersionComparison = $candidate.CoreVersion.CompareTo($script:RuntimeUpdateBaseline.CoreVersion)
        $coreHashChanged = $candidate.CoreFingerprint -ne $script:RuntimeUpdateBaseline.CoreFingerprint
    }

    if ($scriptVersionComparison -lt 0 -or $coreVersionComparison -lt 0) {
        $script:RuntimeUpdateCandidateIdentity = ''
        $script:RuntimeUpdateCandidateStableCount = 0
        Write-OrchestratorRuntimeUpdateWarning -Key ('downgrade|' + $candidate.Identity) -Message ("Runtime update ignored because a lower version was deployed. Running orchestrator={0}, disk orchestrator={1}; running SmartM365.Core={2}, disk SmartM365.Core={3}." -f $script:RuntimeUpdateBaseline.ScriptVersion, $candidate.ScriptVersion, $script:RuntimeUpdateBaseline.CoreVersion, $candidate.CoreVersion) -Now $Now
        return $false
    }

    if (($scriptVersionComparison -eq 0 -and $scriptHashChanged) -or
        ($script:Settings.MonitorCoreModuleVersion -and $coreVersionComparison -eq 0 -and $coreHashChanged)) {
        $script:RuntimeUpdateCandidateIdentity = ''
        $script:RuntimeUpdateCandidateStableCount = 0
        Write-OrchestratorRuntimeUpdateWarning -Key ('same-version-change|' + $candidate.Identity) -Message ("Runtime update ignored because content changed without a version increase. Running/disk orchestrator={0}; running/disk SmartM365.Core={1}. Increase the modified component version before deployment." -f $candidate.ScriptVersion, $candidate.CoreVersion) -Now $Now
        return $false
    }

    $hasHigherVersion = $scriptVersionComparison -gt 0 -or ($script:Settings.MonitorCoreModuleVersion -and $coreVersionComparison -gt 0)
    if (-not $hasHigherVersion) {
        $script:RuntimeUpdateCandidateIdentity = ''
        $script:RuntimeUpdateCandidateStableCount = 0
        return $false
    }

    if ($candidate.Identity -eq $script:RuntimeUpdateCandidateIdentity) {
        $script:RuntimeUpdateCandidateStableCount++
    }
    else {
        $script:RuntimeUpdateCandidateIdentity = $candidate.Identity
        $script:RuntimeUpdateCandidateStableCount = 1
    }

    if ($script:RuntimeUpdateCandidateStableCount -lt $script:Settings.RuntimeUpdateStableChecks) {
        Write-OrchestratorLog -Message ("Runtime update candidate detected; stability check {0}/{1}. Orchestrator {2} -> {3}; SmartM365.Core {4} -> {5}." -f $script:RuntimeUpdateCandidateStableCount, $script:Settings.RuntimeUpdateStableChecks, $script:RuntimeUpdateBaseline.ScriptVersion, $candidate.ScriptVersion, $script:RuntimeUpdateBaseline.CoreVersion, $candidate.CoreVersion)
        return $false
    }

    $signatureResults = @(
        Test-OrchestratorAuthenticodeFile -Path $candidate.ScriptPath -Role 'Orchestrator runtime update'
        Test-OrchestratorAuthenticodeFile -Path $candidate.DistributedModulePath -Role 'Distributed orchestrator runtime module'
        Test-OrchestratorAuthenticodeFile -Path $candidate.ManagementModulePath -Role 'Management orchestrator runtime module'
        Test-OrchestratorAuthenticodeFile -Path $candidate.PipelineModulePath -Role 'Pipeline orchestrator runtime module'
        Test-OrchestratorAuthenticodeFile -Path $candidate.MaintenanceModulePath -Role 'Maintenance orchestrator runtime module'
    )
    if ($script:Settings.MonitorCoreModuleVersion) {
        $signatureResults += @(
            Test-OrchestratorAuthenticodeFile -Path $candidate.CoreManifestPath -Role 'SmartM365.Core runtime update manifest'
            Test-OrchestratorAuthenticodeFile -Path $candidate.CoreModulePath -Role 'SmartM365.Core runtime update module'
        )
    }
    $invalidSignatures = @($signatureResults | Where-Object { -not $_.IsValid })
    if ($invalidSignatures.Count -gt 0) {
        $details = @($invalidSignatures | ForEach-Object { '{0}: {1} ({2})' -f $_.Role, $_.Status, $_.Detail }) -join '; '
        Write-OrchestratorRuntimeUpdateWarning -Key ('signature|' + $candidate.Identity) -Message ("Runtime update ignored because Authenticode validation failed: {0}" -f $details) -Now $Now
        return $false
    }

    Write-OrchestratorLog -Message ("Validated runtime update is stable and signed. Recycling cleanly so Task Scheduler can start it. Orchestrator {0} -> {1}; SmartM365.Core {2} -> {3}. No detached inventory job will be stopped." -f $script:RuntimeUpdateBaseline.ScriptVersion, $candidate.ScriptVersion, $script:RuntimeUpdateBaseline.CoreVersion, $candidate.CoreVersion)
    if ($script:Settings.SendRuntimeUpdateEmail) {
        if (-not (Send-OrchestratorRuntimeUpdateEmailBounded -Candidate $candidate -DetectedAt $Now)) {
            Write-OrchestratorLog -Message 'The runtime update notification email could not be sent; the validated clean recycle continues.' -Level WARN
        }
    }
    return $true
}

function New-OrchestratorAuthenticodeHtmlReport {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)]$Results
    )

    $rows = @()
    foreach ($result in $Results) {
        $color = if ($result.IsValid) { '#107C10' } else { '#D13438' }
        $rows += "<tr><td style='padding:4px 8px;border:1px solid #DDDDDD;'>$(ConvertTo-HtmlText -Text $result.Role)</td><td style='padding:4px 8px;border:1px solid #DDDDDD;color:$color;'>$(ConvertTo-HtmlText -Text $result.Status)</td><td style='padding:4px 8px;border:1px solid #DDDDDD;'>$(ConvertTo-HtmlText -Text $result.Thumbprint)</td><td style='padding:4px 8px;border:1px solid #DDDDDD;'>$(ConvertTo-HtmlText -Text $result.Path)</td><td style='padding:4px 8px;border:1px solid #DDDDDD;'>$(ConvertTo-HtmlText -Text $result.Detail)</td></tr>"
    }

    return @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:#D13438;'>Authenticode validation rejected job $(ConvertTo-HtmlText -Text $JobName)</h2>
<table style='border-collapse:collapse;'>
<tr><th style='padding:4px 8px;border:1px solid #DDDDDD;'>Role</th><th style='padding:4px 8px;border:1px solid #DDDDDD;'>Status</th><th style='padding:4px 8px;border:1px solid #DDDDDD;'>Thumbprint</th><th style='padding:4px 8px;border:1px solid #DDDDDD;'>Path</th><th style='padding:4px 8px;border:1px solid #DDDDDD;'>Detail</th></tr>
$($rows -join "`n")
</table>
<p>Mode: $(ConvertTo-HtmlText -Text $script:Settings.AuthenticodeValidationMode). Tenant: $(ConvertTo-HtmlText -Text $Tenant). Server: $(ConvertTo-HtmlText -Text $env:COMPUTERNAME).</p>
</body></html>
"@
}

function Invoke-OrchestratorAuthenticodeValidation {
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][string]$ScriptFullPath
    )

    if (-not $script:Settings.AuthenticodeValidationEnabled) {
        return [pscustomobject]@{ Allowed = $true; Results = @(); Summary = 'Authenticode validation disabled.' }
    }

    $results = @()
    foreach ($item in (Get-OrchestratorAuthenticodeFileList -Job $Job -ScriptFullPath $ScriptFullPath)) {
        $result = Test-OrchestratorAuthenticodeFile -Path $item.Path -Role $item.Role
        $results += $result
        if ($result.IsValid) {
            Write-OrchestratorLog -Message ("Authenticode {0}: valid; thumbprint={1}; subject={2}; path={3}" -f $result.Role, $result.Thumbprint, $result.Subject, $result.Path)
        }
        else {
            $level = if ($script:Settings.AuthenticodeValidationMode -eq 'Enforce') { 'ERROR' } else { 'WARN' }
            Write-OrchestratorLog -Message ("Authenticode {0}: {1}; thumbprint={2}; path={3}; detail={4}" -f $result.Role, $result.Status, $result.Thumbprint, $result.Path, $result.Detail) -Level $level
        }
    }

    $failed = @($results | Where-Object { -not $_.IsValid })
    if ($failed.Count -eq 0) {
        return [pscustomobject]@{ Allowed = $true; Results = $results; Summary = 'Authenticode validation passed.' }
    }

    $summary = "Authenticode validation found $($failed.Count) invalid or untrusted file(s). Mode=$($script:Settings.AuthenticodeValidationMode)."
    if ($script:Settings.AuthenticodeValidationMode -eq 'Enforce') {
        $body = New-OrchestratorAuthenticodeHtmlReport -JobName $Job.Name -Results $results
        Send-OrchestratorMail -Subject ("[CRITICAL][SmartM365 Orchestrator][$Tenant] Authenticode rejected job $($Job.Name)") -HtmlBody $body -IsError | Out-Null
        return [pscustomobject]@{ Allowed = $false; Results = $results; Summary = $summary }
    }

    return [pscustomobject]@{ Allowed = $true; Results = $results; Summary = $summary }
}

# Child process management
# ==========================================================
function Get-OrchestratorJobLaunchDefinition {
    # Launch definition of a job in the committed catalog (Orchestrator-Jobs.json.template). A job that
    # declares Runtime or Execution there runs through the catalog engine; $null keeps the legacy launch.
    param([Parameter(Mandatory = $true)]$Job)

    try {
        # The template is read again only when it changes (hot update of the shared runtime).
        $templatePath = Join-Path -Path $script:SmartInventoryRoot -ChildPath 'Orchestrator\Orchestrator-Jobs.json.template'
        $writeTime = (Get-Item -LiteralPath $templatePath -ErrorAction Stop).LastWriteTimeUtc
        $cache = Get-Variable -Name LaunchCatalogCache -Scope Script -ValueOnly -ErrorAction SilentlyContinue
        if ($null -eq $cache -or $cache.WriteTime -ne $writeTime) {
            $cache = [pscustomobject]@{ WriteTime = $writeTime; Catalog = (Get-SmartM365InventoryCatalog -SmartInventoryRoot $script:SmartInventoryRoot) }
            $script:LaunchCatalogCache = $cache
        }
        $catalog = $cache.Catalog
        $entry = @($catalog.Entries | Where-Object { $_.Kind -eq 'Job' -and $_.Name -eq $Job.Name }) | Select-Object -First 1
    }
    catch {
        Write-OrchestratorLog -Message ("Job {0}: jobs catalog unreadable, legacy launch kept: {1}" -f $Job.Name, $_.Exception.Message) -Level WARN
        return $null
    }
    if ($null -eq $entry) { return $null }
    $definition = $entry.Definition
    $runtime = if ($definition.PSObject.Properties['Runtime'] -and $definition.Runtime) { [string]$definition.Runtime } else { '' }
    $hasExecution = [bool]($definition.PSObject.Properties['Execution'] -and $null -ne $definition.Execution)
    if (-not $runtime -and -not $hasExecution) { return $null }
    if (-not $runtime) { $runtime = [string]$Job.PowerShellEdition }
    $catalogScriptPath = [IO.Path]::GetFullPath((Join-Path -Path $script:SmartInventoryRoot -ChildPath ([string]$definition.ScriptPath)))
    return [pscustomobject]@{ Catalog = $catalog; Runtime = $runtime; HasExecution = $hasExecution; ScriptPath = $catalogScriptPath }
}

function Get-PwshPath {
    $candidate = Join-Path -Path $PSHOME -ChildPath 'pwsh.exe'
    if (Test-Path -LiteralPath $candidate) { return $candidate }
    $command = Get-Command -Name pwsh.exe -ErrorAction SilentlyContinue
    if ($command) { return $command.Source }
    throw 'pwsh.exe not found.'
}

function Get-JobEngine {
    # Returns the child-process engine for a job: pwsh (default) or Windows
    # PowerShell 5.1 for jobs that declare PowerShellEdition = WindowsPowerShell
    # (Exchange on-premises scripts).
    param([AllowNull()]$Job)

    if ($null -ne $Job -and $Job.PowerShellEdition -eq 'WindowsPowerShell') {
        $path = Join-Path -Path $env:SystemRoot -ChildPath 'System32\WindowsPowerShell\v1.0\powershell.exe'
        if (-not (Test-Path -LiteralPath $path)) { throw 'powershell.exe (Windows PowerShell 5.1) not found.' }
        return [pscustomobject]@{ Path = $path; ProcessName = 'powershell' }
    }
    return [pscustomobject]@{ Path = (Get-PwshPath); ProcessName = 'pwsh' }
}

function Get-OrchestratorWindowsPowerShellModulePathCommand {
    # Windows PowerShell 5.1 jobs: the supervisor child inherits the orchestrator's PowerShell 7 PSModulePath, and
    # the PowerShell 7 builds of built-in modules (Microsoft.PowerShell.Security: Get-Acl, Get-AuthenticodeSignature)
    # cannot load in 5.1. This prefix runs first in the 5.1 supervisor itself: its own modules ($PSHOME) come first and
    # the PowerShell 7 module folders are removed; the collector or launcher it starts inherits the repaired path.
    # The orchestrator process and PowerShell 7 jobs keep their environment.
    return @'
$smartM365ModulePath = New-Object System.Collections.Generic.List[string]; $smartM365ModulePath.Add((Join-Path -Path $PSHOME -ChildPath 'Modules')); foreach ($smartM365ModuleEntry in @([string]$env:PSModulePath -split [IO.Path]::PathSeparator)) { $smartM365ModuleTrimmed = $smartM365ModuleEntry.Trim().TrimEnd('\'); if (-not $smartM365ModuleTrimmed -or $smartM365ModuleTrimmed -match '(?i)(^|\\)PowerShell\\(7[^\\]*\\)?Modules$') { continue }; if (-not ($smartM365ModulePath -contains $smartM365ModuleTrimmed)) { $smartM365ModulePath.Add($smartM365ModuleTrimmed) } }; $env:PSModulePath = $smartM365ModulePath -join [IO.Path]::PathSeparator;
'@
}

function Resolve-OrchestratorJobArguments {
    param([AllowNull()][string]$Arguments)

    if ([string]::IsNullOrWhiteSpace($Arguments)) { return '' }
    if ($Arguments -notmatch '\{\{[^}]+\}\}') { return $Arguments }

    $resolved = $Arguments
    for ($i = 0; $i -lt 10; $i++) {
        $matches = [regex]::Matches($resolved, '\{\{(?<Name>[A-Za-z0-9_.-]+)\}\}')
        if ($matches.Count -eq 0) { break }
        $changed = $false
        foreach ($match in $matches) {
            $name = $match.Groups['Name'].Value
            $value = switch ($name) {
                'Tenant' { $Tenant; break }
                'TenantKey' { $global:SmartM365TenantKey; break }
                default { Get-SmartM365ScriptConfigValue -Config $script:OrchestratorLocalConfig -Name $name -DefaultValue '' }
            }
            if ([string]::IsNullOrWhiteSpace([string]$value)) {
                throw "Argument token '$($match.Value)' has no configured value. Remove the optional argument or configure the token before enabling the job."
            }
            $resolved = $resolved.Replace($match.Value, [string]$value)
            $changed = $true
        }
        if (-not $changed) { break }
    }
    if ($resolved -match '\{\{[^}]+\}\}') { throw "Job arguments still contain an unresolved token: $resolved" }
    return $resolved
}
function Resolve-OrchestratorJobPath {
    param([Parameter(Mandatory = $true)][string]$Path)

    $resolved = [Environment]::ExpandEnvironmentVariables($Path)
    $resolved = $resolved.Replace('{{Tenant}}', $Tenant)
    if ($resolved.Contains('{{TenantKey}}')) {
        $effectiveTenantKey = ([string]$global:SmartM365TenantKey).Trim()
        if ([string]::IsNullOrWhiteSpace($effectiveTenantKey)) {
            throw "Job path token '{{TenantKey}}' requires an effective tenant key."
        }
        $resolved = $resolved.Replace('{{TenantKey}}', $effectiveTenantKey)
    }
    if ([System.IO.Path]::IsPathRooted($resolved)) { return $resolved }
    return (Join-Path -Path $script:SmartInventoryRoot -ChildPath $resolved)
}
function Stop-ProcessTree {
    param([Parameter(Mandatory = $true)][int]$TargetPid)

    try {
        $output = & taskkill.exe /PID $TargetPid /T /F 2>&1
        Write-OrchestratorLog -Message ("taskkill /T /F on PID {0}: {1}" -f $TargetPid, (($output | ForEach-Object { [string]$_ }) -join ' | '))
    }
    catch {
        Write-OrchestratorLog -Message ("Failed to kill process tree of PID {0}: {1}" -f $TargetPid, $_.Exception.Message) -Level WARN
    }
}

function Test-ProcessMatchesRecord {
    param(
        [Parameter(Mandatory = $true)][int]$RecordedPid,
        [Parameter(Mandatory = $true)][datetime]$ExpectedStartTime,
        [string]$ExpectedProcessName = 'pwsh'
    )

    $process = $null
    try { $process = Get-Process -Id $RecordedPid -ErrorAction Stop }
    catch {
        if ($_.FullyQualifiedErrorId -like 'NoProcessFoundForGivenId*') { return $null }
        throw
    }
    if (-not $process) { return $null }
    if ([string]::IsNullOrWhiteSpace([string]$process.ProcessName)) { throw 'Process name could not be inspected.' }
    if ($process.ProcessName -ne $ExpectedProcessName) { return $null }
    $actualStart = $null
    $actualStart = $process.StartTime
    if ($null -eq $actualStart) { throw 'Process start time could not be inspected.' }
    if ([math]::Abs(($actualStart - $ExpectedStartTime).TotalSeconds) -gt 5) { return $null }
    # Pin the process handle now so the exit code stays readable after the process ends.
    try { $null = $process.Handle } catch { }
    return $process
}

function Update-OrchestratorRecoveryScheduleCursor {
    param([Parameter(Mandatory)][hashtable]$State, [AllowNull()]$LatestDue)
    $previousDue = ConvertFrom-StateTime -Text ([string]$State.LastScheduledOccurrence)
    if ($null -ne $latestDue -and ($null -eq $previousDue -or $latestDue -gt $previousDue)) {
        $State.LastScheduledOccurrence = ConvertTo-StateTime -Value $latestDue
    }
}

function Start-InventoryJob {
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][datetime]$Occurrence,
        [int]$Attempt = 0,
        [string]$ClaimPath = '',
        [string]$ConcurrencyLeasePath = '',
        [string]$ConcurrencyLeaseId = '',
        [string]$PipelineBatchId = '',
        [string]$PipelineStatusPath = '',
        [switch]$RecoveryRun
    )

    $state = Get-JobState -JobName $Job.Name
    $scriptFullPath = Resolve-OrchestratorJobPath -Path $Job.ScriptPath
    $launcherFullPath = ''
    if ($Job.PSObject.Properties['LauncherPath'] -and -not [string]::IsNullOrWhiteSpace([string]$Job.LauncherPath)) {
        $launcherFullPath = Resolve-OrchestratorJobPath -Path ([string]$Job.LauncherPath)
    }
    $useLauncher = -not [string]::IsNullOrWhiteSpace($launcherFullPath)
    # A job declared with Runtime or Execution in the catalog runs through the catalog engine; its LauncherPath is ignored.
    $launchDefinition = Get-OrchestratorJobLaunchDefinition -Job $Job
    $useEngine = $null -ne $launchDefinition
    $ignoredLauncherPath = ''
    $launchJob = $Job
    if ($useEngine) {
        $ignoredLauncherPath = $launcherFullPath
        $useLauncher = $false
        $launcherFullPath = ''
        $launchJob = $Job.PSObject.Copy()
        $launchJob.PowerShellEdition = $launchDefinition.Runtime
        $launchJob | Add-Member -NotePropertyName LaunchEngine -NotePropertyValue $true -Force
    }
    $startTime = Get-Date
    # Resolve before process creation: a malformed schedule must not leave a live untracked process.
    $recoveryDue = if ($RecoveryRun) { Get-LatestPastOccurrence -Job $Job -Now $startTime } else { $null }
    $logFolder = $script:Settings.JobLogFolderPath
    if (-not (Test-Path -LiteralPath $logFolder)) { New-Item -ItemType Directory -Path $logFolder -Force | Out-Null }
    $logPath = Join-Path -Path $logFolder -ChildPath ("Job-{0}_{1}_{2}.log" -f $Job.Name, $env:COMPUTERNAME, $startTime.ToString('yyyyMMdd_HHmmss'))
    $runId = [guid]::NewGuid().ToString('N')
    $resultPath = '{0}.{1}.result.json.txt' -f $logPath, $runId

    if (-not (Test-Path -LiteralPath $scriptFullPath)) {
        Write-OrchestratorLog -Message ("Job {0}: script not found: {1}" -f $Job.Name, $scriptFullPath) -Level ERROR
        $runInfo = @{ StartTime = $startTime; Occurrence = $Occurrence; LogPath = ''; Attempt = $Attempt; TimeoutMinutes = $Job.TimeoutMinutes; ClaimPath = $ClaimPath; ConcurrencyLeasePath = $ConcurrencyLeasePath; ConcurrencyLeaseId = $ConcurrencyLeaseId; PipelineBatchId = $PipelineBatchId; PipelineStatusPath = $PipelineStatusPath; RecoveryRun = [bool]$RecoveryRun }
        Complete-JobRun -JobName $Job.Name -RunInfo $runInfo -StatusHint 'LaunchFailed' -ExitCode $null -EndTime $startTime -ErrorText ("Script not found: {0}" -f $scriptFullPath)
        return
    }

    # Authenticode validates the manifest ScriptPath: the catalog engine must run that same script.
    if ($useEngine -and [IO.Path]::GetFullPath($scriptFullPath) -ine $launchDefinition.ScriptPath) {
        $mismatch = "Catalog script {0} differs from the manifest ScriptPath {1}; launch refused so that the validated script is the one that runs." -f $launchDefinition.ScriptPath, $scriptFullPath
        Write-OrchestratorLog -Message ("Job {0}: {1}" -f $Job.Name, $mismatch) -Level ERROR
        $runInfo = @{ StartTime = $startTime; Occurrence = $Occurrence; LogPath = ''; Attempt = $Attempt; TimeoutMinutes = $Job.TimeoutMinutes; ClaimPath = $ClaimPath; ConcurrencyLeasePath = $ConcurrencyLeasePath; ConcurrencyLeaseId = $ConcurrencyLeaseId; PipelineBatchId = $PipelineBatchId; PipelineStatusPath = $PipelineStatusPath; RecoveryRun = [bool]$RecoveryRun }
        Complete-JobRun -JobName $Job.Name -RunInfo $runInfo -StatusHint 'LaunchFailed' -ExitCode $null -EndTime $startTime -ErrorText $mismatch
        return
    }

    if ($useLauncher -and -not (Test-Path -LiteralPath $launcherFullPath)) {
        Write-OrchestratorLog -Message ("Job {0}: launcher not found: {1}" -f $Job.Name, $launcherFullPath) -Level ERROR
        $runInfo = @{ StartTime = $startTime; Occurrence = $Occurrence; LogPath = ''; Attempt = $Attempt; TimeoutMinutes = $Job.TimeoutMinutes; ClaimPath = $ClaimPath; ConcurrencyLeasePath = $ConcurrencyLeasePath; ConcurrencyLeaseId = $ConcurrencyLeaseId; PipelineBatchId = $PipelineBatchId; PipelineStatusPath = $PipelineStatusPath; RecoveryRun = [bool]$RecoveryRun }
        Complete-JobRun -JobName $Job.Name -RunInfo $runInfo -StatusHint 'LaunchFailed' -ExitCode $null -EndTime $startTime -ErrorText ("Launcher not found: {0}" -f $launcherFullPath)
        return
    }
    $authenticodeResult = Invoke-OrchestratorAuthenticodeValidation -Job $launchJob -ScriptFullPath $scriptFullPath
    if (-not $authenticodeResult.Allowed) {
        Write-OrchestratorLog -Message ("Job {0}: launch rejected by Authenticode validation. {1}" -f $Job.Name, $authenticodeResult.Summary) -Level ERROR
        $rejectLine = "[{0}] {1} rejected job {2}: AuthenticodeRejected. {3}" -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $ScriptName, $Job.Name, $authenticodeResult.Summary
        try { [System.IO.File]::WriteAllText($logPath, $rejectLine + [Environment]::NewLine) } catch { }
        $runInfo = @{ StartTime = $startTime; Occurrence = $Occurrence; LogPath = $logPath; Attempt = $Attempt; TimeoutMinutes = $Job.TimeoutMinutes; ClaimPath = $ClaimPath; ConcurrencyLeasePath = $ConcurrencyLeasePath; ConcurrencyLeaseId = $ConcurrencyLeaseId; PipelineBatchId = $PipelineBatchId; PipelineStatusPath = $PipelineStatusPath; RecoveryRun = [bool]$RecoveryRun }
        Complete-JobRun -JobName $Job.Name -RunInfo $runInfo -StatusHint 'LaunchFailed' -ExitCode $null -EndTime (Get-Date) -ErrorText ("AuthenticodeRejected: {0}" -f $authenticodeResult.Summary)
        return
    }

    $escapedScript = $scriptFullPath.Replace("'", "''")
    $escapedLog = $logPath.Replace("'", "''")
    $escapedTenant = $Tenant.Replace("'", "''")
    $escapedMaintenanceRoot = $script:Settings.SharedDataFolderPath.Replace("'", "''")
    $argumentPart = ''
    if (-not [string]::IsNullOrWhiteSpace($Job.Arguments)) { $argumentPart = ' ' + $Job.Arguments.Trim() }
    $connectPart = ''
    if ($Connect -and -not $useLauncher -and -not $useEngine) {
        try {
            $tokens = $null
            $parseErrors = $null
            $targetAst = [System.Management.Automation.Language.Parser]::ParseFile($scriptFullPath, [ref]$tokens, [ref]$parseErrors)
            if ($parseErrors -and $parseErrors.Count -gt 0) {
                $details = ($parseErrors | ForEach-Object { $_.Message }) -join '; '
                throw "Unable to inspect target script parameters: $details"
            }
            $targetParameterNames = @()
            if ($targetAst.ParamBlock) {
                $targetParameterNames = @($targetAst.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
            }
            if ($targetParameterNames -contains 'Connect') {
                $connectPart = ' -Connect'
            }
            else {
                Write-OrchestratorLog -Message ("Job {0}: -Connect not passed because the target script does not declare that parameter." -f $Job.Name) -Level INFO
            }
        }
        catch {
            Write-OrchestratorLog -Message ("Job {0}: unable to validate supported parameters: {1}" -f $Job.Name, $_.Exception.Message) -Level ERROR
            $runInfo = @{ StartTime = $startTime; Occurrence = $Occurrence; LogPath = $logPath; Attempt = $Attempt; TimeoutMinutes = $Job.TimeoutMinutes; ClaimPath = $ClaimPath; ConcurrencyLeasePath = $ConcurrencyLeasePath; ConcurrencyLeaseId = $ConcurrencyLeaseId; PipelineBatchId = $PipelineBatchId; PipelineStatusPath = $PipelineStatusPath; RecoveryRun = [bool]$RecoveryRun }
            Complete-JobRun -JobName $Job.Name -RunInfo $runInfo -StatusHint 'LaunchFailed' -ExitCode $null -EndTime (Get-Date) -ErrorText $_.Exception.Message
            return
        }
    }
    $engine = Get-JobEngine -Job $launchJob
    $escapedEnginePath = $engine.Path.Replace("'", "''")
    # Out-File:Encoding pins the *>> redirection to UTF-8: Windows PowerShell 5.1
    # would otherwise append UTF-16 output to the UTF-8 job log.
    if ($useEngine) {
        $engineArguments = ''
        if (-not [string]::IsNullOrWhiteSpace($Job.Arguments)) { $engineArguments = $Job.Arguments.Trim() }
        $noAutoConnectPart = if ($Connect) { '' } else { ' -NoAutoConnect' }
        $command = "`$env:SMARTM365_ORCHESTRATOR_TENANT = '" + $escapedTenant + "'; " +
            "`$ErrorActionPreference = 'Continue'; " +
            "`$PSDefaultParameterValues['Out-File:Encoding'] = 'utf8'; " +
            "try { Import-Module -Name '" + $script:LaunchModulePath.Replace("'", "''") + "' -Force -ErrorAction Stop; " +
            "`$resultExitCode = Invoke-SmartM365InventoryOrchestratedLaunch -SmartInventoryRoot '" + $script:SmartInventoryRoot.Replace("'", "''") + "' -Name '" + ([string]$Job.Name).Replace("'", "''") + "' -Tenant '" + $escapedTenant + "' -LogPath '" + $escapedLog + "' -ExecutionMode '" + ([string]$Job.ExecutionMode).Replace("'", "''") + "' -JobArguments '" + $engineArguments.Replace("'", "''") + "' -ExpectedScriptPath '" + $escapedScript + "'" + $noAutoConnectPart + " } " +
            "catch { ('Catalog engine launch failed: ' + `$_.Exception.Message) | Out-File -FilePath '" + $escapedLog + "' -Append; `$resultExitCode = 1 }"
    }
    elseif ($useLauncher) {
        $cmdLine = 'call "' + $launcherFullPath.Replace('"', '""') + '"' + $argumentPart
        $escapedCmdLine = $cmdLine.Replace("'", "''")
        $command = "`$env:SMARTM365_ORCHESTRATOR_TENANT = '" + $escapedTenant + "'; " +
            "`$ErrorActionPreference = 'Continue'; " +
            "`$PSDefaultParameterValues['Out-File:Encoding'] = 'utf8'; " +
            "& `$env:ComSpec /d /c '" + $escapedCmdLine + "' *>> '" + $escapedLog + "'; " +
            "`$commandSucceeded = `$?; `$nativeExitCode = `$LASTEXITCODE; " +
            "if (`$null -ne `$nativeExitCode) { `$resultExitCode = [int]`$nativeExitCode } elseif (-not `$commandSucceeded) { `$resultExitCode = 1 } else { `$resultExitCode = 0 }"
    }
    else {
        $command = "`$env:SMARTM365_ORCHESTRATOR_TENANT = '" + $escapedTenant + "'; " +
            "`$ErrorActionPreference = 'Continue'; " +
            "`$PSDefaultParameterValues['Out-File:Encoding'] = 'utf8'; " +
            # A separate child keeps the supervisor alive if the collector calls exit.
            "& '" + $escapedEnginePath + "' -NoProfile -ExecutionPolicy Bypass -File '" + $escapedScript + "'" + $argumentPart + " -Tenant '" + $escapedTenant + "'" + $connectPart + " *>> '" + $escapedLog + "'; " +
            "`$commandSucceeded = `$?; `$nativeExitCode = `$LASTEXITCODE; " +
            "if (`$null -ne `$nativeExitCode) { `$resultExitCode = [int]`$nativeExitCode } elseif (-not `$commandSucceeded) { `$resultExitCode = 1 } else { `$resultExitCode = 0 }"
    }
    $escapedResultPath = $resultPath.Replace("'", "''")
    $escapedRunId = $runId.Replace("'", "''")
    $escapedJobName = ([string]$Job.Name).Replace("'", "''")
    $command += "; try { " +
        "`$resultPath = '" + $escapedResultPath + "'; `$temporaryResultPath = `$resultPath + '.tmp.' + `$PID; " +
        "`$result = @{ RunId = '" + $escapedRunId + "'; JobName = '" + $escapedJobName + "'; ProcessId = `$PID; ExitCode = `$resultExitCode; CompletedAtUtc = [datetime]::UtcNow.ToString('o') }; " +
        "[System.IO.File]::WriteAllText(`$temporaryResultPath, (`$result | ConvertTo-Json -Compress), [System.Text.UTF8Encoding]::new(`$false)); " +
        "[System.IO.File]::Move(`$temporaryResultPath, `$resultPath) " +
        "} catch { ('Result marker write failed: ' + `$_.Exception.Message) | Out-File -FilePath '" + $escapedLog + "' -Append }; exit `$resultExitCode"
    $command = "`$env:SMARTM365_ORCHESTRATOR_SHARED_DATA_FOLDER = '" + $escapedMaintenanceRoot + "'; " + $command
    if ($engine.ProcessName -eq 'powershell') { $command = (Get-OrchestratorWindowsPowerShellModulePathCommand) + ' ' + $command }
    $encodedCommand = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($command))

    $stamp = $startTime.ToString('yyyy-MM-dd HH:mm:ss')
    $launchModeText = if ($useEngine) { 'CatalogEngine' } elseif ($useLauncher) { 'LauncherPath' } else { 'ScriptPath' }
    $launchDetailLines = New-Object System.Collections.Generic.List[string]
    if ($useEngine) {
        try {
            $plan = Resolve-SmartM365InventoryLaunch -Catalog $launchDefinition.Catalog -Name $Job.Name -Tenant $Tenant -ExecutionMode ([string]$Job.ExecutionMode) -ExecutionModeSource 'Job (runtime manifest)' -JobArguments ([string]$Job.Arguments) -NoAutoConnect:(-not $Connect)
            $zoneText = if ($plan.ModeInfo.Zone) { ', zone ' + $plan.ModeInfo.Zone } else { '' }
            $launchDetailLines.Add(("[{0}] Execution mode: {1} (requested {2}, source {3}{4})" -f $stamp, $plan.Mode, $plan.ModeInfo.Requested, $plan.ModeInfo.Source, $zoneText))
            if ($plan.Mode -eq 'LocalCache') {
                $launchDetailLines.Add(("[{0}] Cache folder: first writable of {1}; the engine logs the folder it uses below." -f $stamp, ((Get-SmartM365InventoryCacheCandidates -CacheName $plan.CacheName -Orchestrated) -join ' | ')))
            }
        }
        catch { $launchDetailLines.Add(("[{0}] Execution mode: not resolved before launch ({1})" -f $stamp, $_.Exception.Message)) }
        if ($ignoredLauncherPath) { $launchDetailLines.Add(("[{0}] LauncherPath ignored (catalog engine): {1}" -f $stamp, $ignoredLauncherPath)) }
    }
    elseif ($useLauncher) {
        $deprecation = 'LauncherPath is deprecated and will be removed in the next version: declare Runtime or Execution for this job in Orchestrator-Jobs.json.template.'
        $launchDetailLines.Add(("[{0}] WARNING: {1}" -f $stamp, $deprecation))
        Write-OrchestratorLog -Message ("Job {0}: {1}" -f $Job.Name, $deprecation) -Level WARN
    }
    $headerLines = @(
        ("[{0}] {1} launching job {2} (attempt {3}, scheduled {4})" -f $stamp, $ScriptName, $Job.Name, $Attempt, $Occurrence.ToString('yyyy-MM-dd HH:mm:ss')),
        ("[{0}] Script path verified: {1}" -f $stamp, $scriptFullPath),
        ("[{0}] Launch mode: {1}" -f $stamp, $launchModeText),
        ("[{0}] Launcher path: {1}" -f $stamp, $(if ($useLauncher) { $launcherFullPath } else { 'n/a' }))
    ) + @($launchDetailLines) + @(
        ("[{0}] PowerShell engine: {1} ({2})" -f $startTime.ToString('yyyy-MM-dd HH:mm:ss'), $engine.Path, $launchJob.PowerShellEdition),
        ("[{0}] Child command: {1}" -f $startTime.ToString('yyyy-MM-dd HH:mm:ss'), $command),
        ("[{0}] Start-Process arguments: -NoProfile -ExecutionPolicy Bypass -EncodedCommand <encoded; decoded child command logged above>" -f $startTime.ToString('yyyy-MM-dd HH:mm:ss'))
    )
    try { [System.IO.File]::WriteAllLines($logPath, $headerLines, [System.Text.UTF8Encoding]::new($false)) } catch { }

    try {
        if ($RecoveryRun -and $null -ne $recoveryDue) {
            Set-SmartM365OrchestratorRecoveryScheduleReceipt -SharedDataFolderPath $script:Settings.SharedDataFolderPath -Tenant $Tenant -JobName $Job.Name -BatchId $PipelineBatchId -CoveredThrough $recoveryDue
            $recoveryDue = (Get-SmartM365OrchestratorRecoveryScheduleReceipt -SharedDataFolderPath $script:Settings.SharedDataFolderPath -Tenant $Tenant -JobName $Job.Name).CoveredThroughUtc.ToLocalTime()
        }
        $process = Start-Process -FilePath $engine.Path -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', $encodedCommand) -WindowStyle Hidden -PassThru
    }
    catch {
        Write-OrchestratorLog -Message ("Job {0}: failed to start child process: {1}" -f $Job.Name, $_.Exception.Message) -Level ERROR
        $runInfo = @{ StartTime = $startTime; Occurrence = $Occurrence; LogPath = $logPath; Attempt = $Attempt; TimeoutMinutes = $Job.TimeoutMinutes; ClaimPath = $ClaimPath; ConcurrencyLeasePath = $ConcurrencyLeasePath; ConcurrencyLeaseId = $ConcurrencyLeaseId; PipelineBatchId = $PipelineBatchId; PipelineStatusPath = $PipelineStatusPath; RecoveryRun = [bool]$RecoveryRun }
        Complete-JobRun -JobName $Job.Name -RunInfo $runInfo -StatusHint 'LaunchFailed' -ExitCode $null -EndTime (Get-Date) -ErrorText $_.Exception.Message
        return
    }

    $processStart = $startTime
    try { $processStart = $process.StartTime } catch { }
    try { $null = $process.Handle } catch { }

    $script:RunningJobs[$Job.Name] = @{
        Process = $process
        StartTime = $processStart
        Occurrence = $Occurrence
        LogPath = $logPath
        RunId = $runId
        ResultPath = $resultPath
        Attempt = $Attempt
        TimeoutMinutes = $Job.TimeoutMinutes
        ProcessName = $engine.ProcessName
        ClaimPath = $ClaimPath
        ConcurrencyLeasePath = $ConcurrencyLeasePath
        ConcurrencyLeaseId = $ConcurrencyLeaseId
        PipelineBatchId = $PipelineBatchId
        PipelineStatusPath = $PipelineStatusPath
        RecoveryRun = [bool]$RecoveryRun
    }
    $state.Running = @{
        Pid = $process.Id
        StartTime = ConvertTo-StateTime -Value $processStart
        ScheduledOccurrence = ConvertTo-StateTime -Value $Occurrence
        LogPath = $logPath
        RunId = $runId
        ResultPath = $resultPath
        Attempt = $Attempt
        TimeoutMinutes = $Job.TimeoutMinutes
        ProcessName = $engine.ProcessName
        ClaimPath = $ClaimPath
        ConcurrencyLeasePath = $ConcurrencyLeasePath
        ConcurrencyLeaseId = $ConcurrencyLeaseId
        PipelineBatchId = $PipelineBatchId
        PipelineStatusPath = $PipelineStatusPath
        RecoveryRun = [bool]$RecoveryRun
    }
    if (-not [string]::IsNullOrWhiteSpace($ClaimPath)) {
        try {
            Set-SmartM365OrchestratorOccurrenceClaim -ClaimPath $ClaimPath -OwnerServer $env:COMPUTERNAME -Status Running -Attempt $Attempt -SafeMinutes ($Job.TimeoutMinutes + $script:Settings.ElectionClaimGraceMinutes) | Out-Null
        }
        catch {
            Write-OrchestratorLog -Message ("Job {0}: process started but shared claim could not be marked Running: {1}" -f $Job.Name, $_.Exception.Message) -Level ERROR
        }
    }
    $state.LastRunStart = ConvertTo-StateTime -Value $processStart
    if ($RecoveryRun) {
        # This real launch replaces the currently due occurrence, not future schedules.
        Update-OrchestratorRecoveryScheduleCursor -State $state -LatestDue $recoveryDue
    }
    $state.LastStatus = 'Running'
    $state.RetryCount = $Attempt
    $state.PendingRetry = $null
    Save-OrchestratorState
    if (-not [string]::IsNullOrWhiteSpace($PipelineBatchId)) {
        Set-OrchestratorPipelineJobStatus -BatchId $PipelineBatchId -JobName $Job.Name -Status Running -Attempt $Attempt
    }

    $launchTarget = if ($useEngine) { 'catalog engine: ' + $scriptFullPath } elseif ($useLauncher) { $launcherFullPath } else { $scriptFullPath }
    Write-OrchestratorLog -Message ("Job {0}: started PID {1} ({2}, attempt {3}, scheduled {4}, timeout {5} min, log {6}, target {7}; command {8})." -f $Job.Name, $process.Id, $engine.ProcessName, $Attempt, $Occurrence.ToString('yyyy-MM-dd HH:mm'), $Job.TimeoutMinutes, $logPath, $launchTarget, $command)
}

function Test-JobRunSuccessEvidence {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [AllowNull()][string]$LogPath,
        [int]$DurationSec,
        [AllowNull()]$ManifestJob
    )

    $issues = New-Object System.Collections.Generic.List[string]
    if ($null -eq $ManifestJob) { return [pscustomobject]@{ IsValid = $true; Message = '' } }

    $minimumDuration = 0
    if ($ManifestJob.PSObject.Properties['MinimumSuccessDurationSeconds'] -and $null -ne $ManifestJob.MinimumSuccessDurationSeconds) {
        $minimumDuration = [int]$ManifestJob.MinimumSuccessDurationSeconds
    }
    if ($minimumDuration -gt 0 -and $DurationSec -lt $minimumDuration) {
        $issues.Add(("duration {0}s is lower than required minimum {1}s" -f $DurationSec, $minimumDuration))
    }

    $patterns = @()
    if ($ManifestJob.PSObject.Properties['RequiredLogPatterns'] -and $null -ne $ManifestJob.RequiredLogPatterns) {
        $patterns = @($ManifestJob.RequiredLogPatterns | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
    }
    if ($patterns.Count -gt 0) {
        if ([string]::IsNullOrWhiteSpace($LogPath) -or -not (Test-Path -LiteralPath $LogPath)) {
            $issues.Add('job log is missing; required success evidence cannot be verified')
        }
        else {
            $logText = ''
            try { $logText = [System.IO.File]::ReadAllText($LogPath) }
            catch { $issues.Add(("job log cannot be read: {0}" -f $_.Exception.Message)) }
            if (-not [string]::IsNullOrEmpty($logText)) {
                foreach ($pattern in $patterns) {
                    if ($logText -notmatch $pattern) {
                        $issues.Add(("job log does not contain required success evidence pattern: {0}" -f $pattern))
                    }
                }
            }
            elseif ($issues.Count -eq 0) {
                $issues.Add('job log is empty; required success evidence cannot be verified')
            }
        }
    }

    if ($issues.Count -gt 0) {
        return [pscustomobject]@{ IsValid = $false; Message = ($issues -join '; ') }
    }
    return [pscustomobject]@{ IsValid = $true; Message = '' }
}

function Complete-JobRun {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][hashtable]$RunInfo,
        [Parameter(Mandatory = $true)][ValidateSet('Exited', 'TimedOut', 'Interrupted', 'LaunchFailed', 'Cancelled')][string]$StatusHint,
        [AllowNull()]$ExitCode,
        [Parameter(Mandatory = $true)][datetime]$EndTime,
        [string]$ErrorText = ''
    )

    $state = Get-JobState -JobName $JobName
    $manifestJob = $null
    if ($script:Manifest -and $script:Manifest.JobsByName.ContainsKey($JobName)) { $manifestJob = $script:Manifest.JobsByName[$JobName] }

    $status = 'Failed'
    switch ($StatusHint) {
        'TimedOut' { $status = 'TimedOut' }
        'Interrupted' { $status = 'Interrupted' }
        'Cancelled' { $status = 'Cancelled' }
        'LaunchFailed' { $status = 'Failed' }
        'Exited' {
            if ($null -eq $ExitCode) {
                $status = 'Failed'
                Write-OrchestratorLog -Message ("Job {0}: exit code could not be read; the run is treated as Failed." -f $JobName) -Level ERROR
            }
            elseif ([int]$ExitCode -eq 0) { $status = 'Success' }
            elseif ([int]$ExitCode -eq 3) { $status = 'CompletedWithWarnings' }
            else { $status = 'Failed' }
        }
    }

    $durationSec = [int][math]::Max(0, ($EndTime - [datetime]$RunInfo.StartTime).TotalSeconds)
    $attempt = [int]$RunInfo.Attempt

    if ($status -in @('Success', 'CompletedWithWarnings')) {
        $evidence = Test-JobRunSuccessEvidence -JobName $JobName -LogPath ([string]$RunInfo.LogPath) -DurationSec $durationSec -ManifestJob $manifestJob
        if (-not $evidence.IsValid) {
            $status = 'Failed'
            $message = "Job success evidence validation failed: $($evidence.Message)"
            if ([string]::IsNullOrWhiteSpace($ErrorText)) { $ErrorText = $message } else { $ErrorText = $ErrorText + '; ' + $message }
            Write-OrchestratorLog -Message ("Job {0}: {1}" -f $JobName, $message) -Level ERROR
        }
    }

    $retryScheduled = $false
    $pipelineCancelled = $false
    if ($RunInfo.ContainsKey('PipelineBatchId') -and $RunInfo.PipelineBatchId) {
        try { $pipelineCancelled = Test-SmartM365OrchestratorPipelineCancellation -SharedDataFolderPath $script:Settings.SharedDataFolderPath -BatchId ([string]$RunInfo.PipelineBatchId) }
        catch {
            $pipelineCancelled = $true
            Write-OrchestratorLog -Level ERROR -Message "Pipeline cancellation control could not be read; automatic retry suppressed: $($_.Exception.Message)"
        }
    }
    if (-not $pipelineCancelled -and $status -notin @('Success', 'CompletedWithWarnings', 'Cancelled') -and $null -ne $manifestJob -and $attempt -lt $manifestJob.MaxRetries) {
        $notBefore = $EndTime.AddSeconds($manifestJob.RetryDelaySeconds)
        $state.PendingRetry = @{
            NotBefore = ConvertTo-StateTime -Value $notBefore
            Attempt = $attempt + 1
            ScheduledOccurrence = ConvertTo-StateTime -Value ([datetime]$RunInfo.Occurrence)
            PipelineBatchId = if ($RunInfo.ContainsKey('PipelineBatchId')) { [string]$RunInfo.PipelineBatchId } else { '' }
            PipelineStatusPath = if ($RunInfo.ContainsKey('PipelineStatusPath')) { [string]$RunInfo.PipelineStatusPath } else { '' }
            Recovery = $RunInfo.ContainsKey('RecoveryRun') -and [bool]$RunInfo.RecoveryRun
        }
        $retryScheduled = $true
    }

    if ($RunInfo.ContainsKey('PipelineBatchId') -and -not [string]::IsNullOrWhiteSpace([string]$RunInfo.PipelineBatchId)) {
        $pipelineStatus = if ($retryScheduled) { 'RetryScheduled' } else { $status }
        $pipelineAttempt = if ($retryScheduled) { $attempt + 1 } else { $attempt }
        $pipelineNotBeforeUtc = if ($retryScheduled) { $notBefore.ToUniversalTime().ToString('o') } else { '' }
        Set-OrchestratorPipelineJobStatus -BatchId ([string]$RunInfo.PipelineBatchId) -JobName $JobName -Status $pipelineStatus -Attempt $pipelineAttempt -Detail $ErrorText -NotBeforeUtc $pipelineNotBeforeUtc -AllowRunningCancellation:($status -eq 'Cancelled')
    }

    if ($RunInfo.ContainsKey('ClaimPath') -and -not [string]::IsNullOrWhiteSpace([string]$RunInfo.ClaimPath)) {
        $claimStatus = if ($retryScheduled) { 'RetryScheduled' } else { $status }
        try {
            $safeMinutes = $script:Settings.ElectionClaimGraceMinutes
            if ($null -ne $manifestJob) { $safeMinutes += [int]$manifestJob.TimeoutMinutes }
            Set-SmartM365OrchestratorOccurrenceClaim -ClaimPath ([string]$RunInfo.ClaimPath) -OwnerServer $env:COMPUTERNAME -Status $claimStatus -Attempt $attempt -SafeMinutes $safeMinutes -Detail $ErrorText | Out-Null
        }
        catch {
            Write-OrchestratorLog -Message ("Job {0}: shared occurrence claim could not be finalized as {1}: {2}" -f $JobName, $claimStatus, $_.Exception.Message) -Level ERROR
            $claimStatus = ''
        }
        # Elected jobs only (a job pinned by AllowedServers keeps its retry here): the retry is
        # offered to the other eligible servers once the shared claim says RetryScheduled.
        if ($retryScheduled -and $claimStatus -eq 'RetryScheduled' -and $script:Settings.DistributedSchedulingEnabled -and [string]$manifestJob.AssignmentMode -eq 'Elected') {
            try {
                $state.PendingRetry['HandoffOfferId'] = Write-OrchestratorRetryOffer -JobName $JobName -PendingRetry $state.PendingRetry -ClaimPath ([string]$RunInfo.ClaimPath)
                $state.PendingRetry['HandoffOffered'] = $true
                Write-OrchestratorLog -Message ("Job {0}: retry attempt {1} offered to the other eligible servers from {2}; this server runs it itself if nobody took it {3} s after the retry delay." -f $JobName, $state.PendingRetry.Attempt, $state.PendingRetry.NotBefore, $script:RetryHandoffGraceSeconds)
            }
            catch { Write-OrchestratorLog -Message ("Job {0}: retry could not be offered to the other servers; it stays on this server: {1}" -f $JobName, $_.Exception.Message) -Level WARN }
        }
    }

    if ($RunInfo.ContainsKey('ConcurrencyLeasePath') -and
        $RunInfo.ContainsKey('ConcurrencyLeaseId') -and
        -not [string]::IsNullOrWhiteSpace([string]$RunInfo.ConcurrencyLeasePath) -and
        -not [string]::IsNullOrWhiteSpace([string]$RunInfo.ConcurrencyLeaseId)) {
        try {
            $released = Exit-SmartM365OrchestratorConcurrencyLease -LeasePath ([string]$RunInfo.ConcurrencyLeasePath) -LeaseId ([string]$RunInfo.ConcurrencyLeaseId) -OwnerServer $env:COMPUTERNAME
            if (-not $released) {
                Write-OrchestratorLog -Message ("Job {0}: concurrency lease was not released because ownership changed." -f $JobName) -Level WARN
            }
        }
        catch {
            Write-OrchestratorLog -Message ("Job {0}: concurrency lease could not be released: {1}" -f $JobName, $_.Exception.Message) -Level ERROR
        }
    }

    $state.LastRunEnd = ConvertTo-StateTime -Value $EndTime
    $state.LastExitCode = $ExitCode
    $state.LastStatus = $status
    if ($RunInfo.ContainsKey('OperatorStopRequestId') -and $RunInfo.OperatorStopRequestId) {
        $state.LastOperatorStopRequestId = [string]$RunInfo.OperatorStopRequestId
    }
    $state.Running = $null
    if ($script:RunningJobs.ContainsKey($JobName)) { $script:RunningJobs.Remove($JobName) }
    Save-OrchestratorState
    $csvStatus = $status
    if ($retryScheduled) { $csvStatus = 'Retried' }
    Add-JobRunCsvRow -JobName $JobName -ScheduledTime $RunInfo.Occurrence -StartTime $RunInfo.StartTime -EndTime $EndTime -DurationSec $durationSec -ExitCode $ExitCode -Status $csvStatus -RetryCount $attempt -LogPath ([string]$RunInfo.LogPath)
    if ($RunInfo.ContainsKey('OperatorStopRequestPath') -and $RunInfo.OperatorStopRequestPath) {
        $stopResult = if ($status -eq 'Cancelled') { 'Stopped' } else { 'AlreadyExited' }
        try { Set-SmartM365OrchestratorJobStopRequestStatus -Path ([string]$RunInfo.OperatorStopRequestPath) -Status $stopResult -Detail ("Final run status: {0}. {1}" -f $status, $ErrorText) }
        catch { Write-OrchestratorLog -Message ("Job {0}: stop request result could not be saved: {1}" -f $JobName, $_.Exception.Message) -Level ERROR }
    }


    Invoke-OrchestratorSharePointUpload -LocalFilePath ([string]$RunInfo.LogPath) -Reason ("job {0} log" -f $JobName) -Force | Out-Null
    Invoke-OrchestratorSharePointUpload -LocalFilePath (Get-JobRunsCsvPath) -Reason 'job-runs CSV' -Force | Out-Null
    $exitText = 'n/a'
    if ($null -ne $ExitCode) { $exitText = [string]$ExitCode }
    $level = if ($status -eq 'CompletedWithWarnings') { 'WARN' } elseif ($status -ne 'Success') { 'ERROR' } else { 'INFO' }
    Write-OrchestratorLog -Message ("Job {0}: finished with status {1} (exit code {2}, duration {3}s, attempt {4})." -f $JobName, $status, $exitText, $durationSec, $attempt) -Level $level
    if ($retryScheduled) {
        Write-OrchestratorLog -Message ("Job {0}: retry {1}/{2} scheduled after {3}s." -f $JobName, ($attempt + 1), $manifestJob.MaxRetries, $manifestJob.RetryDelaySeconds) -Level WARN
    }

    $jobMailMode = $script:Settings.JobMailMode
    $shouldEmail = $false
    if ($jobMailMode -eq 'Always' -and -not $retryScheduled) { $shouldEmail = $true }
    elseif ($jobMailMode -eq 'OnError' -and $status -notin @('Success', 'CompletedWithWarnings') -and -not $retryScheduled) { $shouldEmail = $true }
    if ($shouldEmail) {
        $details = [ordered]@{
            'Job' = $JobName
            'Status' = $status
            'Scheduled time' = ([datetime]$RunInfo.Occurrence).ToString('yyyy-MM-dd HH:mm:ss')
            'Start time' = ([datetime]$RunInfo.StartTime).ToString('yyyy-MM-dd HH:mm:ss')
            'End time' = $EndTime.ToString('yyyy-MM-dd HH:mm:ss')
            'Duration (s)' = $durationSec
            'Exit code' = $exitText
            'Attempt' = $attempt
            'Log path' = [string]$RunInfo.LogPath
        }
        if (-not [string]::IsNullOrWhiteSpace($ErrorText)) { $details['Error'] = $ErrorText }
        $detailsHashtable = @{}
        foreach ($key in $details.Keys) { $detailsHashtable[$key] = $details[$key] }
        Send-JobResultEmail -JobName $JobName -Status $status -Details $detailsHashtable -LogPath ([string]$RunInfo.LogPath)
    }
    if ($RunInfo.ContainsKey('ResultPath') -and -not [string]::IsNullOrWhiteSpace([string]$RunInfo.ResultPath)) {
        try { Remove-Item -LiteralPath ([string]$RunInfo.ResultPath) -Force -ErrorAction Stop }
        catch { if (Test-Path -LiteralPath ([string]$RunInfo.ResultPath)) { Write-OrchestratorLog -Message ("Job {0}: completed result marker could not be removed: {1}" -f $JobName, $_.Exception.Message) -Level WARN } }
    }
}

function Get-CompletedJobResult {
    param([Parameter(Mandatory = $true)][string]$JobName, [Parameter(Mandatory = $true)]$Record, [Parameter(Mandatory = $true)][datetime]$ExpectedStart)

    if (-not $Record.ContainsKey('RunId') -or -not $Record.ContainsKey('ResultPath') -or
        [string]::IsNullOrWhiteSpace([string]$Record.RunId) -or [string]::IsNullOrWhiteSpace([string]$Record.ResultPath)) { return $null }
    if (-not (Test-Path -LiteralPath ([string]$Record.ResultPath) -PathType Leaf)) { return $null }
    try {
        $result = Get-Content -LiteralPath ([string]$Record.ResultPath) -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        $completedUtc = [datetime]::MinValue
        $exitCode = 0
        if ([string]$result.RunId -cne [string]$Record.RunId -or [string]$result.JobName -cne $JobName -or
            [int]$result.ProcessId -ne [int]$Record.Pid) { throw 'Result marker identity does not match the recorded run.' }
        if (-not [int]::TryParse([string]$result.ExitCode, [ref]$exitCode)) { throw 'Result marker exit code is invalid.' }
        $hasCompletionTime = if ($result.CompletedAtUtc -is [datetime]) {
            $completedUtc = [datetime]$result.CompletedAtUtc
            $true
        }
        else { [datetime]::TryParse([string]$result.CompletedAtUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$completedUtc) }
        if (-not $hasCompletionTime -or
            $completedUtc.ToUniversalTime() -lt $ExpectedStart.ToUniversalTime().AddSeconds(-5) -or
            $completedUtc.ToUniversalTime() -gt [datetime]::UtcNow.AddMinutes(5)) { throw ("Result marker completion time is invalid: marker={0}, start={1}." -f $completedUtc.ToUniversalTime().ToString('o'), $ExpectedStart.ToUniversalTime().ToString('o')) }
        return [pscustomobject]@{ ExitCode = $exitCode; CompletedAt = $completedUtc.ToLocalTime() }
    }
    catch {
        Write-OrchestratorLog -Message ("Job {0}: result marker is invalid or unreadable: {1}" -f $JobName, $_.Exception.Message) -Level WARN
        return $null
    }
}

function Get-RunningJobTimeoutWindow {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)]$RunInfo,
        [datetime]$Now = (Get-Date)
    )

    $timeoutMinutes = [int]$RunInfo.TimeoutMinutes
    if ($script:Manifest.JobsByName.ContainsKey($JobName)) {
        $timeoutMinutes = [int]$script:Manifest.JobsByName[$JobName].TimeoutMinutes
    }
    $startUtc = ([datetime]$RunInfo.StartTime).ToUniversalTime()
    $timeoutUtc = $startUtc.AddMinutes([math]::Max(1, $timeoutMinutes))
    $leaseSafeUntilUtc = $timeoutUtc.AddMinutes([math]::Max(1, [int]$script:Settings.ElectionClaimGraceMinutes))
    # A supervised process may outlive its timeout when termination fails.
    $supervisionSafeUntilUtc = $Now.ToUniversalTime().AddMinutes([math]::Max(1, [int]$script:Settings.ElectionClaimGraceMinutes))
    if ($supervisionSafeUntilUtc -gt $leaseSafeUntilUtc) { $leaseSafeUntilUtc = $supervisionSafeUntilUtc }
    return [pscustomobject]@{
        TimeoutMinutes = $timeoutMinutes
        StartUtc = $startUtc
        TimeoutUtc = $timeoutUtc
        LeaseSafeUntilUtc = $leaseSafeUntilUtc
    }
}

function Get-OrchestratorProcessTreeCpuTime {
    # Cumulative CPU of the launcher and its descendants: the job itself runs in a child pwsh.
    param([Parameter(Mandatory = $true)][int]$RootPid)
    $children = @{}; $created = @{}
    foreach ($row in @(Get-CimInstance -ClassName Win32_Process -Property ProcessId, ParentProcessId, CreationDate -ErrorAction Stop)) {
        $created[[int]$row.ProcessId] = $row.CreationDate
        $parent = [int]$row.ParentProcessId
        if (-not $children.ContainsKey($parent)) { $children[$parent] = [System.Collections.Generic.List[int]]::new() }
        $children[$parent].Add([int]$row.ProcessId)
    }
    $total = 0.0
    $seen = @{}
    $queue = [System.Collections.Generic.Queue[int]]::new()
    $queue.Enqueue($RootPid)
    while ($queue.Count -gt 0) {
        $id = $queue.Dequeue()
        if ($seen.ContainsKey($id)) { continue }
        $seen[$id] = $true
        try { $total += (Get-Process -Id $id -ErrorAction Stop).TotalProcessorTime.TotalSeconds } catch { }
        if (-not $children.ContainsKey($id)) { continue }
        foreach ($child in $children[$id]) {
            # A child older than its parent belongs to a reused parent PID, not to this job.
            if ($null -ne $created[$id] -and $null -ne $created[$child] -and $created[$child] -lt $created[$id]) { continue }
            $queue.Enqueue($child)
        }
    }
    return [math]::Round($total, 1)
}

function Get-OrchestratorJobLogActivity {
    # The size is read through an open handle: the directory entry of a file that another
    # process keeps appending to can report a stale size and write time.
    param([AllowNull()][AllowEmptyString()][string]$LogPath)
    if ([string]::IsNullOrWhiteSpace($LogPath) -or -not (Test-Path -LiteralPath $LogPath -PathType Leaf)) { return $null }
    $stream = [IO.File]::Open($LogPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete)
    try { $length = $stream.Length } finally { $stream.Dispose() }
    return [pscustomobject]@{ Length = [long]$length; LastWriteUtc = [IO.File]::GetLastWriteTimeUtc($LogPath) }
}

function Send-JobStalledEmail {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][hashtable]$RunInfo
    )
    $cpuText = if ($RunInfo.ContainsKey('CpuSeconds')) { '{0} s (+{1} s per minute)' -f $RunInfo['CpuSeconds'], $(if ($RunInfo.ContainsKey('CpuSecondsPerMinute')) { $RunInfo['CpuSecondsPerMinute'] } else { '?' }) } else { 'not measured' }
    $details = [ordered]@{
        Server = $env:COMPUTERNAME
        Started = ([datetime]$RunInfo.StartTime).ToString('yyyy-MM-dd HH:mm:ss')
        'Last log write' = ([datetime]$RunInfo['LastActivityUtc']).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss')
        'Silent for' = '{0} min (limit {1} min)' -f $RunInfo['SilentMinutes'], $RunInfo['MaxSilentMinutes']
        'Process tree CPU' = $cpuText
        'Job log' = [string]$RunInfo.LogPath
    }
    $rows = ''
    foreach ($key in $details.Keys) {
        $rows += "<tr><td style='padding:3px 10px;border:1px solid #DDDDDD;'><b>{0}</b></td><td style='padding:3px 10px;border:1px solid #DDDDDD;'>{1}</td></tr>" -f (ConvertTo-HtmlText -Text $key), (ConvertTo-HtmlText -Text ([string]$details[$key]))
    }
    $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:#FF8C00;'>Job $(ConvertTo-HtmlText -Text $JobName) seems stalled</h2>
<p>The job has not written to its log for $(ConvertTo-HtmlText -Text ([string]$RunInfo['SilentMinutes'])) minutes. It was <b>not stopped</b>: the administrator decides whether to stop it (GUI Operations, Running jobs, Stop selected job). Its timeout still applies.</p>
<table style='border-collapse:collapse;'>$rows</table>
$(Get-JobLogTailHtml -LogPath ([string]$RunInfo.LogPath))
<p style='color:#5F6B7A;'>Sent once per run by $ScriptName v$ScriptVersion on $(ConvertTo-HtmlText -Text $env:COMPUTERNAME) (tenant $(ConvertTo-HtmlText -Text $Tenant)).</p>
</body></html>
"@
    return [bool](Send-OrchestratorMail -Subject "[SmartM365 Orchestrator][$Tenant] Job $JobName stalled on $($env:COMPUTERNAME)" -HtmlBody $body -IsError)
}

function Update-RunningJobActivity {
    # Alert only: a silent job is never stopped automatically, the administrator decides.
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][hashtable]$RunInfo,
        [Parameter(Mandatory = $true)][datetime]$Now
    )
    $nowUtc = $Now.ToUniversalTime()
    if ($RunInfo.ContainsKey('ActivityCheckedUtc') -and ($nowUtc - [datetime]$RunInfo['ActivityCheckedUtc']).TotalSeconds -lt $script:JobActivityCheckSeconds) { return }
    $RunInfo['ActivityCheckedUtc'] = $nowUtc
    $startUtc = ([datetime]$RunInfo.StartTime).ToUniversalTime()
    $log = $null
    try { $log = Get-OrchestratorJobLogActivity -LogPath ([string]$RunInfo.LogPath) } catch { $log = $null }
    if (-not $RunInfo.ContainsKey('LastActivityUtc')) {
        $RunInfo['LastActivityUtc'] = $startUtc
        if ($null -ne $log -and $log.LastWriteUtc -gt $startUtc) { $RunInfo['LastActivityUtc'] = $log.LastWriteUtc }
    }
    if ($null -ne $log) {
        if ($RunInfo.ContainsKey('LogLength') -and [long]$RunInfo['LogLength'] -ne $log.Length) { $RunInfo['LastActivityUtc'] = $nowUtc }
        elseif ($log.LastWriteUtc -gt [datetime]$RunInfo['LastActivityUtc'] -and $log.LastWriteUtc -le $nowUtc) { $RunInfo['LastActivityUtc'] = $log.LastWriteUtc }
        $RunInfo['LogLength'] = $log.Length
    }
    if ($null -ne $RunInfo['Process']) {
        try {
            $cpu = Get-OrchestratorProcessTreeCpuTime -RootPid ([int]$RunInfo['Process'].Id)
            if ($RunInfo.ContainsKey('CpuSeconds') -and $RunInfo.ContainsKey('CpuSampledUtc')) {
                $elapsed = ($nowUtc - [datetime]$RunInfo['CpuSampledUtc']).TotalMinutes
                if ($elapsed -gt 0) { $RunInfo['CpuSecondsPerMinute'] = [math]::Round([math]::Max(0, $cpu - [double]$RunInfo['CpuSeconds']) / $elapsed, 2) }
            }
            $RunInfo['CpuSeconds'] = $cpu
            $RunInfo['CpuSampledUtc'] = $nowUtc
        }
        catch { }
    }
    $limit = 60
    if ($script:Manifest -and $script:Manifest.JobsByName.ContainsKey($JobName) -and $script:Manifest.JobsByName[$JobName].PSObject.Properties['MaxSilentMinutes']) { $limit = [int]$script:Manifest.JobsByName[$JobName].MaxSilentMinutes }
    $silent = [math]::Round([math]::Max(0, ($nowUtc - [datetime]$RunInfo['LastActivityUtc']).TotalMinutes), 1)
    $RunInfo['SilentMinutes'] = $silent
    $RunInfo['MaxSilentMinutes'] = $limit
    $wasStalled = $RunInfo.ContainsKey('Stalled') -and [bool]$RunInfo['Stalled']
    $stalled = $limit -gt 0 -and $silent -ge $limit
    $RunInfo['Stalled'] = $stalled
    if ($stalled -and -not $wasStalled) {
        $cpuText = if ($RunInfo.ContainsKey('CpuSecondsPerMinute')) { '; process tree CPU {0} s, +{1} s per minute' -f $RunInfo['CpuSeconds'], $RunInfo['CpuSecondsPerMinute'] } elseif ($RunInfo.ContainsKey('CpuSeconds')) { '; process tree CPU {0} s' -f $RunInfo['CpuSeconds'] } else { '' }
        Write-OrchestratorLog -Message ("Job {0}: stalled, no write to its log for {1} minutes (limit {2}){3}. Not stopped: the administrator decides (GUI Operations, Stop selected job)." -f $JobName, $silent, $limit, $cpuText) -Level WARN
        if (-not ($RunInfo.ContainsKey('StallAlertSent') -and [bool]$RunInfo['StallAlertSent'])) {
            # Once per run, also after an orchestrator restart (persisted with the running state).
            $RunInfo['StallAlertSent'] = $true
            $state = Get-JobState -JobName $JobName
            if ($null -ne $state.Running) { $state.Running['StallAlertSent'] = $true }
            Save-OrchestratorState
            if (-not (Send-JobStalledEmail -JobName $JobName -RunInfo $RunInfo)) { Write-OrchestratorLog -Message ("Job {0}: stalled alert email was not sent; the alert stays in this log and in the GUI." -f $JobName) -Level WARN }
        }
    }
    elseif ($wasStalled -and -not $stalled) {
        Write-OrchestratorLog -Message ("Job {0}: log activity resumed (stalled alert cleared)." -f $JobName)
    }
}

function Sync-RunningJobConcurrencyLease {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)]$RunInfo,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    if ([string]::IsNullOrWhiteSpace([string]$RunInfo.ConcurrencyLeasePath) -or
        [string]::IsNullOrWhiteSpace([string]$RunInfo.ConcurrencyLeaseId)) {
        return
    }

    $window = Get-RunningJobTimeoutWindow -JobName $JobName -RunInfo $RunInfo -Now $Now
    try {
        $leaseParameters = @{
            LeasePath = [string]$RunInfo.ConcurrencyLeasePath
            LeaseId = [string]$RunInfo.ConcurrencyLeaseId
            OwnerServer = $env:COMPUTERNAME
            SafeUntilUtc = $window.LeaseSafeUntilUtc
        }
        $refreshed = Set-SmartM365OrchestratorConcurrencyLease @leaseParameters
        if (-not $refreshed) {
            Write-OrchestratorRuntimeUpdateWarning -Key ("concurrency-refresh:{0}:ownership" -f $JobName) -Message ("Job {0}: ConcurrencyKey lease could not be refreshed because ownership changed or the lease no longer exists." -f $JobName) -Now $Now
        }
    }
    catch {
        Write-OrchestratorRuntimeUpdateWarning -Key ("concurrency-refresh:{0}:{1}" -f $JobName, $_.Exception.Message) -Message ("Job {0}: ConcurrencyKey lease refresh failed: {1}" -f $JobName, $_.Exception.Message) -Now $Now
    }
}

function Update-OrchestratorJobStopRequests {
    $requests = @()
    try { $requests = @(Get-SmartM365OrchestratorJobStopRequests -SharedDataFolderPath $script:Settings.SharedDataFolderPath -Server $env:COMPUTERNAME) }
    catch { Write-OrchestratorLog -Message ("Job stop request scan failed: {0}" -f $_.Exception.Message) -Level ERROR; return }
    foreach ($entry in $requests) {
        try {
        $request = $entry.Document
        $name = [string]$request.JobName
        $reason = [string]$request.Reason
        $requestedAt = ConvertTo-SmartM365OrchestratorJobStopUtc $request.RequestedAtUtc
        $start = ConvertTo-SmartM365OrchestratorJobStopUtc $request.StartTime
        $valid = $request.SchemaVersion -eq 1 -and [string]$request.Server -ieq $env:COMPUTERNAME -and
            [string]$request.Tenant -eq $Tenant -and $name -and $reason -and [int]$request.ProcessId -gt 0 -and
            $null -ne $requestedAt -and $null -ne $start -and
            ([datetimeoffset]::UtcNow - $requestedAt).TotalHours -le 24 -and
            ($requestedAt - [datetimeoffset]::UtcNow).TotalMinutes -le 5
        if (-not $valid) {
            try { Set-SmartM365OrchestratorJobStopRequestStatus -Path $entry.Path -Status Rejected -Detail 'Invalid or expired job stop request.' }
            catch { Write-OrchestratorLog -Message ("Job stop rejection could not be saved: {0}" -f $_.Exception.Message) -Level ERROR }
            continue
        }
        if (-not $script:RunningJobs.ContainsKey($name)) {
            $lastState = Get-JobState -JobName $name
            $result = if ([string]$lastState.LastOperatorStopRequestId -eq [string]$request.RequestId -and [string]$lastState.LastStatus -eq 'Cancelled') { 'Stopped' } else { 'AlreadyExited' }
            try { Set-SmartM365OrchestratorJobStopRequestStatus -Path $entry.Path -Status $result -Detail 'The selected process is no longer running.' }
            catch { Write-OrchestratorLog -Message ("Job stop result could not be saved: {0}" -f $_.Exception.Message) -Level ERROR }
            continue
        }
        $info = $script:RunningJobs[$name]
        if ($info.ContainsKey('RecoveryPending') -and $info.RecoveryPending) { continue }
        $sameRun = $null -ne $info.Process -and [int]$info.Process.Id -eq [int]$request.ProcessId -and
            (ConvertTo-SmartM365OrchestratorJobStopUtc $info.StartTime).Ticks -eq $start.Ticks
        if (-not $sameRun) {
            try { Set-SmartM365OrchestratorJobStopRequestStatus -Path $entry.Path -Status Rejected -Detail 'The process identity no longer matches the selected run.' }
            catch { Write-OrchestratorLog -Message ("Job stop rejection could not be saved: {0}" -f $_.Exception.Message) -Level ERROR }
            continue
        }
        if ($info.ContainsKey('OperatorStopRequested') -and $info.OperatorStopRequested) {
            if ([string]$info.OperatorStopRequestId -ne [string]$request.RequestId) {
                try { Set-SmartM365OrchestratorJobStopRequestStatus -Path $entry.Path -Status Rejected -Detail 'A stop request is already in progress for this run.' }
                catch { Write-OrchestratorLog -Message ("Job stop rejection could not be saved: {0}" -f $_.Exception.Message) -Level ERROR }
            }
            continue
        }
        $intent = @{
            OperatorStopRequested = $true
            OperatorStopRequestId = [string]$request.RequestId
            OperatorStopRequestPath = [string]$entry.Path
            OperatorStopBy = ('{0} on {1}' -f $request.RequestedBy, $request.RequestedFrom)
            OperatorStopReason = $reason
        }
        $state = Get-JobState -JobName $name
        foreach ($key in @('OperatorStopRequested', 'OperatorStopRequestId', 'OperatorStopRequestPath', 'OperatorStopBy', 'OperatorStopReason')) {
            $state.Running[$key] = $intent[$key]
        }
        Save-OrchestratorState
        if (-not (Test-OrchestratorStatePersistenceReady)) { continue }
        foreach ($key in $intent.Keys) { $info[$key] = $intent[$key] }
        try { Set-SmartM365OrchestratorJobStopRequestStatus -Path $entry.Path -Status Stopping -Detail ("Accepted by {0}; process stop pending." -f $env:COMPUTERNAME) }
        catch { Write-OrchestratorLog -Message ("Job {0}: stop acknowledgement could not be saved: {1}" -f $name, $_.Exception.Message) -Level ERROR }
        }
        catch {
            Write-OrchestratorLog -Message ("Job stop request {0} could not be processed: {1}" -f $entry.Path, $_.Exception.Message) -Level ERROR
            try { Set-SmartM365OrchestratorJobStopRequestStatus -Path $entry.Path -Status Rejected -Detail 'Malformed job stop request.' }
            catch { }
        }
    }
}

function Update-RunningJobs {
    param([Parameter(Mandatory = $true)][datetime]$Now)

    foreach ($name in @($script:RunningJobs.Keys)) {
        $info = $script:RunningJobs[$name]
        if ($info.ContainsKey('RecoveryPending') -and $info.RecoveryPending) {
            Restore-RunningJobs -JobNames @($name)
            continue
        }
        $process = $info.Process
        $exited = $false
        try {
            $process.Refresh()
            $exited = $process.HasExited
        }
        catch {
            Write-OrchestratorRuntimeUpdateWarning -Key ("process-probe:{0}" -f $name) -Message ("Job {0}: process exit could not be confirmed; supervision and concurrency protection are retained." -f $name) -Now $Now
            Sync-RunningJobConcurrencyLease -JobName $name -RunInfo $info -Now $Now
            continue
        }

        if ($exited) {
            $exitCode = $null
            try { $exitCode = $process.ExitCode } catch { }
            $endTime = $Now
            try { $endTime = $process.ExitTime } catch { }
            if ($null -eq $exitCode -and $info.ContainsKey('RunId') -and $info.ContainsKey('ResultPath')) {
                $resultRecord = @{ RunId = $info.RunId; ResultPath = $info.ResultPath; Pid = $process.Id }
                $completedResult = Get-CompletedJobResult -JobName $name -Record $resultRecord -ExpectedStart ([datetime]$info.StartTime)
                if ($null -ne $completedResult) { $exitCode = $completedResult.ExitCode; $endTime = $completedResult.CompletedAt }
            }
            $statusHint = if ($info.ContainsKey('TimeoutRequested') -and $info.TimeoutRequested) { 'TimedOut' } else { 'Exited' }
            if ($statusHint -eq 'TimedOut') { $exitCode = $null }
            Complete-JobRun -JobName $name -RunInfo $info -StatusHint $statusHint -ExitCode $exitCode -EndTime $endTime
            continue
        }

        if ($info.ContainsKey('OperatorStopRequested') -and $info.OperatorStopRequested) {
            Sync-RunningJobConcurrencyLease -JobName $name -RunInfo $info -Now $Now
            if (-not (Test-OrchestratorStatePersistenceReady)) { continue }
            $identity = $null
            $expectedName = if ([string]::IsNullOrWhiteSpace([string]$info['ProcessName'])) { 'pwsh' } else { [string]$info['ProcessName'] }
            try { $identity = Test-ProcessMatchesRecord -RecordedPid $process.Id -ExpectedStartTime ([datetime]$info.StartTime) -ExpectedProcessName $expectedName }
            catch { Write-OrchestratorLog -Message ("Job {0}: stop deferred because process identity could not be verified: {1}" -f $name, $_.Exception.Message) -Level ERROR; continue }
            if ($null -eq $identity) {
                Write-OrchestratorLog -Message ("Job {0}: stop deferred because PID {1} no longer matches its recorded process ({2}, started {3})." -f $name, $process.Id, $expectedName, ([datetime]$info.StartTime).ToString('yyyy-MM-dd HH:mm:ss')) -Level ERROR
                continue
            }
            if ([math]::Abs(($identity.StartTime.ToUniversalTime() - ([datetime]$info.StartTime).ToUniversalTime()).TotalSeconds) -gt 1) {
                Write-OrchestratorLog -Message ("Job {0}: stop deferred because the process start time differs from the selected run." -f $name) -Level ERROR
                continue
            }
            Write-OrchestratorLog -Message ("Job {0}: operator {1} requested stop of PID {2}; reason: {3}" -f $name, $info.OperatorStopBy, $process.Id, $info.OperatorStopReason) -Level WARN
            Stop-ProcessTree -TargetPid $process.Id
            try { $process.WaitForExit(30000) | Out-Null } catch { }
            $stillRunning = $true
            try { $process.Refresh(); $stillRunning = -not $process.HasExited } catch { }
            if ($stillRunning) {
                Write-OrchestratorLog -Message ("Job {0}: PID {1} is still running after the operator stop request; supervision is retained." -f $name, $process.Id) -Level ERROR
                continue
            }
            Complete-JobRun -JobName $name -RunInfo $info -StatusHint Cancelled -ExitCode $null -EndTime (Get-Date) -ErrorText ("Stopped by {0}: {1}" -f $info.OperatorStopBy, $info.OperatorStopReason)
            continue
        }

        $timeoutWindow = Get-RunningJobTimeoutWindow -JobName $name -RunInfo $info -Now $Now
        $timeoutRequested = $info.ContainsKey('TimeoutRequested') -and $info.TimeoutRequested
        if ($timeoutRequested -or ($timeoutWindow.TimeoutMinutes -gt 0 -and $Now.ToUniversalTime() -gt $timeoutWindow.TimeoutUtc)) {
            if (-not $timeoutRequested) {
                $info['TimeoutRequested'] = $true
                $state = Get-JobState -JobName $name
                if ($null -ne $state.Running) { $state.Running['TimeoutRequested'] = $true }
                Save-OrchestratorState
            }
            Sync-RunningJobConcurrencyLease -JobName $name -RunInfo $info -Now $Now
            if (-not (Test-OrchestratorStatePersistenceReady)) {
                Write-OrchestratorRuntimeUpdateWarning -Key ("timeout-state:{0}" -f $name) -Message ("Job {0}: timeout termination is deferred until running state can be persisted; supervision is retained." -f $name) -Now $Now
                continue
            }
            $elapsedMinutes = [int][math]::Floor(($Now.ToUniversalTime() - $timeoutWindow.StartUtc).TotalMinutes)
            Write-OrchestratorLog -Message ("Job {0}: timeout after {1} minutes (limit {2}); killing the process tree of PID {3}." -f $name, $elapsedMinutes, $timeoutWindow.TimeoutMinutes, $process.Id) -Level ERROR
            Stop-ProcessTree -TargetPid $process.Id
            try { $process.WaitForExit(30000) | Out-Null } catch { }
            $processStillRunning = $true
            try { $process.Refresh(); $processStillRunning = -not $process.HasExited } catch { }
            if ($processStillRunning) {
                Write-OrchestratorLog -Message ("Job {0}: exit of PID {1} is not confirmed after timeout kill request; retaining supervision and concurrency protection. Review the job log and launcher." -f $name, $process.Id) -Level WARN
                continue
            }
            else {
                Write-OrchestratorLog -Message ("Job {0}: timeout kill confirmed for PID {1}." -f $name, $process.Id) -Level WARN
            }
            Complete-JobRun -JobName $name -RunInfo $info -StatusHint 'TimedOut' -ExitCode $null -EndTime (Get-Date)
            continue
        }

        try { Update-RunningJobActivity -JobName $name -RunInfo $info -Now $Now }
        catch { Write-OrchestratorRuntimeUpdateWarning -Key ("job-activity:{0}" -f $name) -Message ("Job {0}: stalled-job check failed; supervision is unchanged: {1}" -f $name, $_.Exception.Message) -Now $Now }
        Sync-RunningJobConcurrencyLease -JobName $name -RunInfo $info -Now $Now
    }
}

function Restore-RunningJobs {
    param([string[]]$JobNames = @())
    $stateChanged = $false
    foreach ($jobName in @($script:State.Jobs.Keys)) {
        if ($JobNames.Count -gt 0 -and $JobNames -notcontains $jobName) { continue }
        $state = $script:State.Jobs[$jobName]
        if ($null -eq $state.Running) { continue }
        $record = $state.Running
        $expectedStart = ConvertFrom-StateTime -Text ([string]$record.StartTime)
        $recordedPid = [int]$record.Pid
        $expectedProcessName = 'pwsh'
        if ($record.ContainsKey('ProcessName') -and $record.ProcessName) { $expectedProcessName = [string]$record.ProcessName }
        $process = $null
        $identityUncertain = $false
        try {
            if ($null -eq $expectedStart) { throw 'Recorded process start time is invalid.' }
            $process = Test-ProcessMatchesRecord -RecordedPid $recordedPid -ExpectedStartTime $expectedStart -ExpectedProcessName $expectedProcessName
        }
        catch { $identityUncertain = $true }

        $runInfo = @{
            StartTime = $expectedStart
            Occurrence = ConvertFrom-StateTime -Text ([string]$record.ScheduledOccurrence)
            LogPath = [string]$record.LogPath
            RunId = if ($record.ContainsKey('RunId')) { [string]$record.RunId } else { '' }
            ResultPath = if ($record.ContainsKey('ResultPath')) { [string]$record.ResultPath } else { '' }
            Attempt = [int]$record.Attempt
            TimeoutMinutes = [int]$record.TimeoutMinutes
            TimeoutRequested = $record.ContainsKey('TimeoutRequested') -and [bool]$record.TimeoutRequested
            OperatorStopRequested = $record.ContainsKey('OperatorStopRequested') -and [bool]$record.OperatorStopRequested
            OperatorStopRequestId = if ($record.ContainsKey('OperatorStopRequestId')) { [string]$record.OperatorStopRequestId } else { '' }
            OperatorStopBy = if ($record.ContainsKey('OperatorStopBy')) { [string]$record.OperatorStopBy } else { '' }
            OperatorStopReason = if ($record.ContainsKey('OperatorStopReason')) { [string]$record.OperatorStopReason } else { '' }
            OperatorStopRequestPath = if ($record.ContainsKey('OperatorStopRequestPath')) { [string]$record.OperatorStopRequestPath } else { '' }
            ClaimPath = if ($record.ContainsKey('ClaimPath')) { [string]$record.ClaimPath } else { '' }
            ConcurrencyLeasePath = if ($record.ContainsKey('ConcurrencyLeasePath')) { [string]$record.ConcurrencyLeasePath } else { '' }
            ConcurrencyLeaseId = if ($record.ContainsKey('ConcurrencyLeaseId')) { [string]$record.ConcurrencyLeaseId } else { '' }
            PipelineBatchId = if ($record.ContainsKey('PipelineBatchId')) { [string]$record.PipelineBatchId } else { '' }
            PipelineStatusPath = if ($record.ContainsKey('PipelineStatusPath')) { [string]$record.PipelineStatusPath } else { '' }
            RecoveryRun = $record.ContainsKey('RecoveryRun') -and [bool]$record.RecoveryRun
            StallAlertSent = $record.ContainsKey('StallAlertSent') -and [bool]$record.StallAlertSent
            # Needed by the operator stop identity check; missing before 1.5.72, so every stop of a
            # re-adopted job was deferred as a start-time mismatch.
            ProcessName = $expectedProcessName
        }
        if ($null -eq $runInfo.StartTime) { $runInfo.StartTime = Get-Date }
        if ($null -eq $runInfo.Occurrence) { $runInfo.Occurrence = $runInfo.StartTime }

        if ($identityUncertain) {
            $runInfo['RecordedPid'] = $recordedPid
            $runInfo['Process'] = $null
            $runInfo['RecoveryPending'] = $true
            $script:RunningJobs[$jobName] = $runInfo
            $now = Get-Date
            Write-OrchestratorRuntimeUpdateWarning -Key ("recovery-identity:{0}" -f $jobName) -Message ("Job {0}: recorded process identity is inaccessible or invalid; retaining running state and retrying inspection on later ticks." -f $jobName) -Now $now
            Sync-RunningJobConcurrencyLease -JobName $jobName -RunInfo $runInfo -Now $now
            continue
        }

        if ($null -ne $process -and [string]::IsNullOrWhiteSpace([string]$runInfo.ClaimPath)) {
            $manifestJob = @(
                $script:Manifest.OrderedJobs |
                    Where-Object { [string]$_.Name -eq $jobName } |
                    Select-Object -First 1
            )
            if ($manifestJob.Count -gt 0 -and [string]$manifestJob[0].AssignmentMode -eq 'Elected') {
                $job = $manifestJob[0]
                $planId = if ($null -ne $script:ElectionPlan -and -not [string]::IsNullOrWhiteSpace([string]$script:ElectionPlan.PlanId)) {
                    [string]$script:ElectionPlan.PlanId
                }
                else {
                    'recovery-without-plan'
                }
                try {
                    $claim = Enter-SmartM365OrchestratorOccurrenceClaim `
                        -ClaimsRootPath $script:Settings.ElectionClaimsPath `
                        -JobName $jobName `
                        -Occurrence $runInfo.Occurrence `
                        -OwnerServer $env:COMPUTERNAME `
                        -PlanId $planId `
                        -SafeMinutes ($job.TimeoutMinutes + $script:Settings.ElectionClaimGraceMinutes) `
                        -HeartbeatRootPath $script:Settings.SharedDataFolderPath `
                        -HeartbeatStaleMinutes $script:Settings.PeerHeartbeatStaleMinutes
                    if ($claim.Acquired) {
                        $runInfo.ClaimPath = [string]$claim.ClaimPath
                        $record['ClaimPath'] = $runInfo.ClaimPath
                        Set-SmartM365OrchestratorOccurrenceClaim `
                            -ClaimPath $runInfo.ClaimPath `
                            -OwnerServer $env:COMPUTERNAME `
                            -Status Running `
                            -Attempt $runInfo.Attempt `
                            -SafeMinutes ($job.TimeoutMinutes + $script:Settings.ElectionClaimGraceMinutes) | Out-Null
                        $stateChanged = $true
                        Write-OrchestratorLog -Message ("Job {0}: restored missing occurrence claim for re-adopted PID {1}." -f $jobName, $recordedPid)
                    }
                    else {
                        Write-OrchestratorLog -Message ("Job {0}: could not restore the occurrence claim for re-adopted PID {1}; claim refused: {2}. The process remains supervised, but a duplicate occurrence may already exist." -f $jobName, $recordedPid, $claim.Reason) -Level ERROR
                    }
                }
                catch {
                    Write-OrchestratorLog -Message ("Job {0}: failed to restore the occurrence claim for re-adopted PID {1}: {2}. The process remains supervised." -f $jobName, $recordedPid, $_.Exception.Message) -Level ERROR
                }
            }
        }

        if ($null -ne $process) {
            $manifestJobForLease = @(
                $script:Manifest.OrderedJobs |
                    Where-Object { [string]$_.Name -eq $jobName } |
                    Select-Object -First 1
            )
            $jobForLease = if ($manifestJobForLease.Count -gt 0) { $manifestJobForLease[0] } else { $null }
            $concurrencyKey = if ($null -ne $jobForLease) { [string]$jobForLease.ConcurrencyKey } else { $jobName }
            $configuredTimeout = if ($null -ne $jobForLease) { [int]$jobForLease.TimeoutMinutes } else { [int]$runInfo.TimeoutMinutes }
            if ([int]$runInfo.TimeoutMinutes -ne $configuredTimeout) {
                $runInfo.TimeoutMinutes = $configuredTimeout
                $record['TimeoutMinutes'] = $configuredTimeout
                $stateChanged = $true
            }
            $timeoutWindow = Get-RunningJobTimeoutWindow -JobName $jobName -RunInfo $runInfo
            $remainingSafeMinutes = [int][math]::Ceiling([math]::Max(1, ($timeoutWindow.LeaseSafeUntilUtc - [datetime]::UtcNow).TotalMinutes))

            $leaseIsCurrent = $false
            if (-not [string]::IsNullOrWhiteSpace([string]$runInfo.ConcurrencyLeasePath) -and
                -not [string]::IsNullOrWhiteSpace([string]$runInfo.ConcurrencyLeaseId) -and
                (Get-SmartM365JsonReadPath ([string]$runInfo.ConcurrencyLeasePath) -Optional)) {
                try {
                    $currentLease = (Read-SmartM365JsonDocument ([string]$runInfo.ConcurrencyLeasePath)).Document
                    $leaseIsCurrent = [string]$currentLease.LeaseId -eq [string]$runInfo.ConcurrencyLeaseId -and
                        [string]$currentLease.OwnerServer -eq $env:COMPUTERNAME.ToUpperInvariant()
                }
                catch { $leaseIsCurrent = $false }
            }

            if (-not $leaseIsCurrent) {
                try {
                    $leaseParameters = @{
                        LeasesRootPath = $script:Settings.ConcurrencyLeasesPath
                        ConcurrencyKey = $concurrencyKey
                        JobName = $jobName
                        Occurrence = $runInfo.Occurrence
                        OwnerServer = $env:COMPUTERNAME
                        SafeMinutes = $remainingSafeMinutes
                        HeartbeatRootPath = $script:Settings.SharedDataFolderPath
                        HeartbeatStaleMinutes = $script:Settings.PeerHeartbeatStaleMinutes
                    }
                    $lease = Enter-SmartM365OrchestratorConcurrencyLease @leaseParameters
                    if ($lease.Acquired) {
                        $runInfo.ConcurrencyLeasePath = [string]$lease.LeasePath
                        $runInfo.ConcurrencyLeaseId = [string]$lease.Lease.LeaseId
                        $record['ConcurrencyLeasePath'] = $runInfo.ConcurrencyLeasePath
                        $record['ConcurrencyLeaseId'] = $runInfo.ConcurrencyLeaseId
                        $leaseIsCurrent = $true
                        $stateChanged = $true
                        Write-OrchestratorLog -Message ("Job {0}: restored ConcurrencyKey '{1}' lease for re-adopted PID {2}." -f $jobName, $concurrencyKey, $recordedPid)
                    }
                    else {
                        Write-OrchestratorLog -Message ("Job {0}: could not restore ConcurrencyKey '{1}' lease for re-adopted PID {2}: {3}. The process remains supervised." -f $jobName, $concurrencyKey, $recordedPid, $lease.Reason) -Level ERROR
                    }
                }
                catch {
                    Write-OrchestratorLog -Message ("Job {0}: failed to restore ConcurrencyKey '{1}' lease for re-adopted PID {2}: {3}. The process remains supervised." -f $jobName, $concurrencyKey, $recordedPid, $_.Exception.Message) -Level ERROR
                }
            }

            if ($leaseIsCurrent) {
                try {
                    $refreshParameters = @{
                        LeasePath = [string]$runInfo.ConcurrencyLeasePath
                        LeaseId = [string]$runInfo.ConcurrencyLeaseId
                        OwnerServer = $env:COMPUTERNAME
                        SafeUntilUtc = $timeoutWindow.LeaseSafeUntilUtc
                    }
                    $leaseRefreshed = Set-SmartM365OrchestratorConcurrencyLease @refreshParameters
                    if ($leaseRefreshed) {
                        Write-OrchestratorLog -Message ("Job {0}: ConcurrencyKey '{1}' lease aligned with timeout deadline {2} for re-adopted PID {3}." -f $jobName, $concurrencyKey, $timeoutWindow.TimeoutUtc.ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss'), $recordedPid)
                    }
                    else {
                        Write-OrchestratorLog -Message ("Job {0}: ConcurrencyKey '{1}' lease could not be aligned because ownership changed. The process remains supervised." -f $jobName, $concurrencyKey) -Level ERROR
                    }
                }
                catch {
                    Write-OrchestratorLog -Message ("Job {0}: ConcurrencyKey '{1}' lease alignment failed for re-adopted PID {2}: {3}. The process remains supervised." -f $jobName, $concurrencyKey, $recordedPid, $_.Exception.Message) -Level ERROR
                }
            }
        }
        if ($null -ne $process) {
            $runInfo['Process'] = $process
            $script:RunningJobs[$jobName] = $runInfo
            Write-OrchestratorLog -Message ("Job {0}: re-adopted running PID {1} (started {2}); supervision resumed with the original timeout window." -f $jobName, $recordedPid, $expectedStart.ToString('yyyy-MM-dd HH:mm:ss'))
        }
        else {
            $statusHint = if ($runInfo.OperatorStopRequested) { 'Cancelled' } elseif ($runInfo.TimeoutRequested) { 'TimedOut' } else { 'Interrupted' }
            $completedResult = Get-CompletedJobResult -JobName $jobName -Record $record -ExpectedStart $expectedStart
            if ($null -ne $completedResult -and -not $runInfo.TimeoutRequested) {
                Write-OrchestratorLog -Message ("Job {0}: recovered completed exit code {1} for recorded PID {2}." -f $jobName, $completedResult.ExitCode, $recordedPid)
                Complete-JobRun -JobName $jobName -RunInfo $runInfo -StatusHint Exited -ExitCode $completedResult.ExitCode -EndTime $completedResult.CompletedAt
            }
            else {
                Write-OrchestratorLog -Message ("Job {0}: recorded PID {1} is gone or does not match; the run is marked {2}." -f $jobName, $recordedPid, $statusHint) -Level WARN
                Complete-JobRun -JobName $jobName -RunInfo $runInfo -StatusHint $statusHint -ExitCode $null -EndTime (Get-Date) -ErrorText 'The orchestrator restart found no matching process or valid completion result for this run.'
            }
        }
    }

    if ($stateChanged) {
        Save-OrchestratorState
    }
}

# ==========================================================
# Launch phase (due occurrences, retries, forced, dependencies)
# ==========================================================
function Set-OrchestratorPipelineJobStatus {
    param(
        [Parameter(Mandatory = $true)][string]$BatchId,
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][string]$Status,
        [int]$Attempt = 0,
        [string]$Detail = '',
        [string]$NotBeforeUtc = '',
        [switch]$AllowRunningCancellation
    )

    try {
        Set-SmartM365OrchestratorPipelineJobStatus -SharedDataFolderPath $script:Settings.SharedDataFolderPath -BatchId $BatchId -JobName $JobName -Status $Status -Attempt $Attempt -OwnerServer $env:COMPUTERNAME -Detail $Detail -NotBeforeUtc $NotBeforeUtc -AllowRunningCancellation:$AllowRunningCancellation | Out-Null
    }
    catch {
        Write-OrchestratorLog -Message ("Pipeline {0}, job {1}: shared status could not be set to {2}: {3}" -f $BatchId, $JobName, $Status, $_.Exception.Message) -Level ERROR
    }
}

function Repair-OrchestratorPipelineOrphanStatus {
    # A pipeline job status stays Starting/Running when its final shared write failed (for example
    # a transient "Access to the path is denied" on the share): the batch then stays active forever
    # and every later request is refused. The server that wrote the status reconciles it once it no
    # longer supervises the job, from the recorded result of that exact occurrence.
    param(
        [Parameter(Mandatory = $true)]$Run,
        [Parameter(Mandatory = $true)][datetime]$Occurrence,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $orphans = @($Run.Jobs | Where-Object { [string]$_.Status -in @('Starting', 'Running') -and [string]$_.OwnerServer -ieq $env:COMPUTERNAME })
    if ($orphans.Count -eq 0) { return }
    $terminalStatuses = @('Success', 'CompletedWithWarnings', 'Failed', 'TimedOut', 'Interrupted', 'Cancelled')
    $occurrenceText = $Occurrence.ToString('yyyy-MM-dd HH:mm:ss')
    $runRows = $null
    foreach ($jobStatus in $orphans) {
        $name = [string]$jobStatus.JobName
        # Any supervised run of this job (the pipeline one or a scheduled one) keeps the status as is.
        if ($script:RunningJobs.ContainsKey($name)) { continue }
        $state = Get-JobState -JobName $name
        if ($null -ne $state.Running) { continue }

        if ($null -ne $state.PendingRetry -and $state.PendingRetry.ContainsKey('PipelineBatchId') -and [string]$state.PendingRetry.PipelineBatchId -eq [string]$Run.BatchId) {
            $notBefore = ConvertFrom-StateTime -Text ([string]$state.PendingRetry.NotBefore)
            $notBeforeUtc = if ($null -ne $notBefore) { $notBefore.ToUniversalTime().ToString('o') } else { '' }
            Set-OrchestratorPipelineJobStatus -BatchId $Run.BatchId -JobName $name -Status RetryScheduled -Attempt ([int]$state.PendingRetry.Attempt) -NotBeforeUtc $notBeforeUtc -Detail 'Reconciled: the retry was scheduled but its shared status had not been recorded.'
            Write-OrchestratorLog -Message ("Pipeline {0}, job {1}: orphan {2} status reconciled to RetryScheduled from the local retry state." -f $Run.BatchId, $name, $jobStatus.Status) -Level WARN
            continue
        }

        $manifestJob = if ($script:Manifest.JobsByName.ContainsKey($name)) { $script:Manifest.JobsByName[$name] } else { $null }
        $finalStatus = ''
        $source = ''
        if ($null -ne $manifestJob -and [string]$manifestJob.AssignmentMode -eq 'Elected') {
            try {
                $record = Get-SmartM365OrchestratorOccurrenceClaim -ClaimsRootPath $script:Settings.ElectionClaimsPath -JobName $name -Occurrence $Occurrence
                if ($null -ne $record -and $null -ne $record.Claim -and [string]$record.Claim.Status -in $terminalStatuses) {
                    $finalStatus = [string]$record.Claim.Status
                    $source = 'shared occurrence claim'
                }
            }
            catch {
                Write-OrchestratorRuntimeUpdateWarning -Key ("pipeline-orphan-claim:{0}:{1}" -f $Run.BatchId, $name) -Message ("Pipeline {0}, job {1}: occurrence claim could not be read for reconciliation: {2}" -f $Run.BatchId, $name, $_.Exception.Message) -Now $Now
            }
        }
        if (-not $finalStatus) {
            if ($null -eq $runRows) {
                $hours = [int][math]::Min(8760, [math]::Max(1, [math]::Ceiling(($Now - $Occurrence).TotalHours) + 2))
                $runRows = @(Get-OrchestratorJobRunsForWindow -Now $Now -Hours $hours | Where-Object { [string]$_.Server -ieq $env:COMPUTERNAME })
            }
            $row = @($runRows | Where-Object { [string]$_.JobName -eq $name -and [string]$_.ScheduledTime -eq $occurrenceText -and [string]$_.Status -in $terminalStatuses } | Sort-Object EndTime -Descending | Select-Object -First 1)
            if ($row.Count) {
                $finalStatus = [string]$row[0].Status
                $source = "job-run history (ended $($row[0].EndTime))"
            }
        }
        if (-not $finalStatus) {
            # No recorded result: interrupted only once the run can no longer be alive anywhere.
            $timeoutMinutes = if ($null -ne $manifestJob) { [int]$manifestJob.TimeoutMinutes } else { 1440 }
            $updated = ConvertFrom-StateTime -Text ([string]$jobStatus.UpdatedAtUtc)
            if ($null -eq $updated -or $Now.ToUniversalTime() -le $updated.ToUniversalTime().AddMinutes([math]::Max(1, $timeoutMinutes) + [int]$script:Settings.ElectionClaimGraceMinutes)) {
                Write-OrchestratorRuntimeUpdateWarning -Level INFO -Key ("pipeline-orphan-wait:{0}:{1}" -f $Run.BatchId, $name) -Message ("Pipeline {0}, job {1}: status {2} is not supervised here and no result is recorded yet; waiting for the timeout window before marking it Interrupted." -f $Run.BatchId, $name, $jobStatus.Status) -Now $Now
                continue
            }
            $finalStatus = 'Interrupted'
            $source = 'no supervised process and no recorded result after the timeout window'
        }
        Set-OrchestratorPipelineJobStatus -BatchId $Run.BatchId -JobName $name -Status $finalStatus -Attempt ([int]$jobStatus.Attempt) -Detail ("Reconciled from {0}; the final shared status had not been recorded." -f $source) -AllowRunningCancellation:($finalStatus -eq 'Cancelled')
        Write-OrchestratorLog -Message ("Pipeline {0}, job {1}: orphan {2} status reconciled to {3} from {4}." -f $Run.BatchId, $name, $jobStatus.Status, $finalStatus, $source) -Level WARN
    }
}

function Update-OrchestratorPipelineRequests {
    $pending = @{}
    # Terminal requests are skipped once seen (pipeline module cache); the heartbeat stays fresh
    # while the remaining requests are read on a slow share.
    $activeRuns = @(Get-SmartM365OrchestratorActivePipelineRuns -SharedDataFolderPath $script:Settings.SharedDataFolderPath -OnProgress { Update-OrchestratorHeartbeatDuringLongOperation })
    if ($activeRuns.Count -eq 0) {
        $script:PipelinePending = $pending
        return
    }
    # FIFO queue: only the oldest active request is processed; the next one starts when it ends.
    $run = @($activeRuns | Sort-Object CreatedAtUtc, BatchId | Select-Object -First 1)[0]
    if ($activeRuns.Count -gt 1) {
        Write-OrchestratorRuntimeUpdateWarning -Level INFO -Key ("pipeline-queue:{0}:{1}" -f $run.BatchId, $activeRuns.Count) -Message ("Pipeline {0} is processed; {1} request(s) queued behind it: {2}." -f $run.BatchId, ($activeRuns.Count - 1), (@($activeRuns | Where-Object { $_.BatchId -ne $run.BatchId } | ForEach-Object BatchId) -join ', '))
    }

    $batchJobNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($batchJob in @($run.Jobs)) { [void]$batchJobNames.Add([string]$batchJob.JobName) }
    $script:PipelineBatchJobNames = @{ ([string]$run.BatchId) = $batchJobNames }
    if ([string]$run.Tenant -ne [string]$Tenant) {
        foreach ($jobStatus in @($run.Jobs | Where-Object { $_.Status -notin @('Success', 'CompletedWithWarnings', 'Failed', 'TimedOut', 'Interrupted', 'BlockedDependencyFailed', 'BlockedDependencyTimeout', 'BlockedPrerequisite', 'Rejected', 'MissingStatus', 'Cancelled') })) {
            Set-OrchestratorPipelineJobStatus -BatchId $run.BatchId -JobName $jobStatus.JobName -Status Rejected -Detail ("Request tenant '{0}' does not match resident tenant '{1}'." -f $run.Tenant, $Tenant)
        }
        $script:PipelinePending = $pending
        return
    }

    $occurrenceValue = $run.Request.OccurrenceUtc
    $occurrence = if ($occurrenceValue -is [datetime]) { ([datetime]$occurrenceValue).ToLocalTime() } else { [datetime]::Parse([string]$occurrenceValue, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToLocalTime() }
    try { Repair-OrchestratorPipelineOrphanStatus -Run $run -Occurrence $occurrence -Now (Get-Date) }
    catch { Write-OrchestratorRuntimeUpdateWarning -Key ("pipeline-orphan:{0}:{1}" -f $run.BatchId, $_.Exception.Message) -Message ("Pipeline {0}: orphan status reconciliation failed: {1}" -f $run.BatchId, $_.Exception.Message) -Now (Get-Date) }

    if ($run.PSObject.Properties['CancellationRequested'] -and $run.CancellationRequested) {
        # Finish a partially published cancellation; running/orphan results still reconcile above.
        foreach ($jobStatus in @($run.Jobs | Where-Object Status -in @('Pending', 'RetryScheduled'))) {
            Set-OrchestratorPipelineJobStatus -BatchId $run.BatchId -JobName $jobStatus.JobName -Status Cancelled -Detail 'Operator cancellation; no remaining attempt will launch.'
        }
        $script:PipelinePending = $pending
        return
    }

    $currentManifestHash = (Get-FileHash -LiteralPath $script:Settings.JobsManifestPath -Algorithm SHA256 -ErrorAction Stop).Hash
    if (-not [string]::IsNullOrWhiteSpace([string]$run.ManifestHash) -and [string]$run.ManifestHash -ne $currentManifestHash) {
        foreach ($jobStatus in @($run.Jobs | Where-Object { $_.Status -in @('Pending', 'RetryScheduled') })) {
            Set-OrchestratorPipelineJobStatus -BatchId $run.BatchId -JobName $jobStatus.JobName -Status Rejected -Detail 'The effective jobs manifest changed after pipeline submission; submit a new validated request.'
        }
        $script:PipelinePending = $pending
        return
    }

    $createdUtc = [datetime]::Parse([string]$run.CreatedAtUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime()
    # A queued request starts when it becomes the oldest active one: its wait timeouts count from then.
    $activatedText = [string]$run.ActivatedAtUtc
    if ([string]::IsNullOrWhiteSpace($activatedText)) {
        try { $activatedText = Set-SmartM365OrchestratorPipelineActivation -SharedDataFolderPath $script:Settings.SharedDataFolderPath -BatchId $run.BatchId -ActivatedBy $env:COMPUTERNAME }
        catch {
            Write-OrchestratorRuntimeUpdateWarning -Key ("pipeline-activation:{0}" -f $run.BatchId) -Message ("Pipeline {0}: activation time could not be recorded; wait timeouts count from creation until it is: {1}" -f $run.BatchId, $_.Exception.Message) -Now (Get-Date)
            $activatedText = ''
        }
    }
    $activatedUtc = if ([string]::IsNullOrWhiteSpace($activatedText)) { $createdUtc } else { [datetime]::Parse($activatedText, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime() }
    $recoveryRun = $run.Request.PSObject.Properties['RecoveryProtocol'] -and [int]$run.Request.RecoveryProtocol -eq 1
    foreach ($jobStatus in @($run.Jobs)) {
        if ($jobStatus.Status -notin @('Pending', 'RetryScheduled')) { continue }
        $name = [string]$jobStatus.JobName
        if (-not $script:Manifest.JobsByName.ContainsKey($name)) {
            Set-OrchestratorPipelineJobStatus -BatchId $run.BatchId -JobName $name -Status Rejected -Detail 'The selected job is absent from the effective manifest.'
            continue
        }
        $job = $script:Manifest.JobsByName[$name]
        if (-not $job.Enabled -or [string]$job.AssignmentMode -eq 'Manual') {
            Set-OrchestratorPipelineJobStatus -BatchId $run.BatchId -JobName $name -Status Rejected -Detail 'The selected job became disabled or manual after validation.'
            continue
        }
        if ($jobStatus.Status -eq 'RetryScheduled' -and -not [string]::IsNullOrWhiteSpace([string]$jobStatus.NotBeforeUtc)) {
            $retryNotBeforeUtc = [datetime]::Parse([string]$jobStatus.NotBeforeUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime()
            if ([datetime]::UtcNow -lt $retryNotBeforeUtc) { continue }
        }
        $pending[$name] = @{
            BatchId = [string]$run.BatchId
            Occurrence = $occurrence
            CreatedAtUtc = $createdUtc
            ActivatedAtUtc = $activatedUtc
            StatusPath = [string]$jobStatus.Path
            Attempt = [int]$jobStatus.Attempt
            Recovery = [bool]$recoveryRun
        }
    }
    $script:PipelinePending = $pending
}

function Get-OrchestratorPipelineWaitStartUtc {
    # Pipeline wait timeouts count from activation; retries and older entries fall back to creation.
    param([Parameter(Mandatory = $true)]$PipelineInfo)
    if ($PipelineInfo.ContainsKey('ActivatedAtUtc') -and $null -ne $PipelineInfo.ActivatedAtUtc) { return [datetime]$PipelineInfo.ActivatedAtUtc }
    return [datetime]$PipelineInfo.CreatedAtUtc
}

function Get-OrchestratorEffectiveDependencyMode {
    param([Parameter(Mandatory)]$Job,[Parameter(Mandatory)][string]$DependencyName)
    if ($Job.PSObject.Properties['LatestOccurrenceDependencies'] -and
        $DependencyName -in @($Job.LatestOccurrenceDependencies)) { return 'LatestOccurrence' }
    return [string]$Job.DependencyMode
}

function Get-OrchestratorExternalDependencyStatus {
    # Dependency that is not part of a pipeline request (-Job without -IncludeDependencies): apply
    # the requested job's scheduled dependency rule, so a request never consumes stale data.
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][string]$DependencyName,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $script:DependencyWaitReason.Remove($DependencyName)
    if (-not $script:Manifest.JobsByName.ContainsKey($DependencyName)) { return 'Failed' }
    $dependencyJob = $script:Manifest.JobsByName[$DependencyName]
    # The scheduled gate ignores disabled and manual dependencies.
    if (-not $dependencyJob.Enabled -or [string]$dependencyJob.AssignmentMode -eq 'Manual') { return 'Ready' }

    $dependencyMode = Get-OrchestratorEffectiveDependencyMode -Job $Job -DependencyName $DependencyName
    if ($dependencyMode -eq 'FreshSuccess') {
        $maxAgeHours = Get-OrchestratorDependencyMaxAge -DependencyJob $dependencyJob -OverrideHours ([int]$Job.DependencyMaxAgeHours) -Now $Now
        try {
            # A request starts now: a dependency that should already have finished must not be running.
            if ([string]$dependencyJob.AssignmentMode -eq 'Elected') {
                $activity = Get-OrchestratorDependencyActivity -DependencyJob $dependencyJob -DownstreamOccurrence $Now -Now $Now
                if ($activity.State -ne 'Clear') {
                    $script:DependencyWaitReason[$DependencyName] = Get-OrchestratorDependencyActivityText -Activity $activity
                    return 'Waiting'
                }
            }
            if ((Get-OrchestratorDependencyFreshStatus -DependencyJob $dependencyJob -MaxAgeHours $maxAgeHours -Now $Now) -eq 'Ready') { return 'Ready' }
            $script:DependencyWaitReason[$DependencyName] = "no successful run in the last $maxAgeHours h"
        }
        catch {
            $script:DependencyWaitReason[$DependencyName] = 'freshness could not be read'
            Write-OrchestratorRuntimeUpdateWarning -Key ("external-fresh-dependency:{0}:{1}" -f $Job.Name, $DependencyName) -Message ("Job {0}: freshness of external dependency {1} could not be read; waiting: {2}" -f $Job.Name, $DependencyName, $_.Exception.Message) -Now $Now
        }
        return 'Waiting'
    }
    if ($script:Settings.DistributedSchedulingEnabled -and [string]$dependencyJob.AssignmentMode -eq 'Elected') {
        $sharedStatus = Get-OrchestratorSharedDependencyStatus -Job $dependencyJob -Now $Now
        if ($sharedStatus -eq 'Ready') { return 'Ready' }
        if ($sharedStatus -eq 'Failed' -and -not $dependencyJob.ContinueOnError) { return 'Failed' }
        $script:DependencyWaitReason[$DependencyName] = 'latest scheduled run not completed'
        return 'Waiting'
    }
    # Legacy dependencies are only known by their own server; elsewhere the scheduled gate ignores them.
    if (-not (Test-JobAllowedOnServer -Job $dependencyJob)) { return 'Ready' }
    if ($script:RunningJobs.ContainsKey($DependencyName)) {
        $script:DependencyWaitReason[$DependencyName] = 'Running on {0} since {1}' -f $env:COMPUTERNAME, ([datetime]$script:RunningJobs[$DependencyName].StartTime).ToString('yyyy-MM-dd HH:mm')
        return 'Waiting'
    }
    $dependencyState = Get-JobState -JobName $DependencyName
    if ($null -ne $dependencyState.PendingRetry) { $script:DependencyWaitReason[$DependencyName] = 'retry pending'; return 'Waiting' }
    if ([string]$dependencyState.LastStatus -in @('Success', 'CompletedWithWarnings')) { return 'Ready' }
    if ([string]$dependencyState.LastStatus -in @('Failed', 'TimedOut', 'Interrupted', 'Cancelled') -and -not $dependencyJob.ContinueOnError) { return 'Failed' }
    $script:DependencyWaitReason[$DependencyName] = 'no successful run yet'
    return 'Waiting'
}

function Get-OrchestratorDependencyActivityText {
    # 'Running on SERVER since yyyy-MM-dd HH:mm' when the active claim names them, else its detail.
    param([Parameter(Mandatory = $true)]$Activity)
    $owner = if ($Activity.PSObject.Properties['OwnerServer']) { [string]$Activity.OwnerServer } else { '' }
    if ([string]::IsNullOrWhiteSpace($owner)) { return [string]$Activity.Detail }
    $since = [datetimeoffset]::MinValue
    $sinceText = if ([datetimeoffset]::TryParse([string]$Activity.ClaimedAtUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$since)) { ' since ' + $since.LocalDateTime.ToString('yyyy-MM-dd HH:mm') } else { '' }
    return '{0} on {1}{2}' -f $Activity.Status, $owner, $sinceText
}

function Get-OrchestratorPipelineDependencyWaitText {
    # Operator text of a request job that waits: each blocking dependency with its reason.
    param([Parameter(Mandatory = $true)][string[]]$BlockingDependencies)
    $parts = foreach ($entry in @($BlockingDependencies)) {
        # The pipeline gate marks dependencies that are not part of the request.
        $dependency = $entry -replace ' \(outside request\)$', ''
        $reason = if ($script:DependencyWaitReason.ContainsKey($dependency)) { [string]$script:DependencyWaitReason[$dependency] } else { 'not finished' }
        if ($dependency -ne $entry) { $reason = 'outside request: ' + $reason }
        '{0} ({1})' -f $dependency, $reason
    }
    return 'Waiting for {0} dependenc{1}: {2}.' -f @($parts).Count, $(if (@($parts).Count -eq 1) { 'y' } else { 'ies' }), (@($parts) -join '; ')
}

function Set-OrchestratorPipelineDependencyWait {
    # Records the wait for the heartbeat and writes it to the request job when it changes. A
    # scheduled retry keeps its RetryScheduled status and NotBeforeUtc.
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)]$PipelineInfo,
        [Parameter(Mandatory = $true)][string]$Text,
        [int]$Attempt = 0,
        [switch]$IsRetry,
        [Parameter(Mandatory = $true)][datetime]$Now
    )
    $batchId = [string]$PipelineInfo.BatchId
    $previous = if ($script:PipelineWaitState.ContainsKey($JobName)) { $script:PipelineWaitState[$JobName] } else { $null }
    if ($null -ne $previous -and $previous.BatchId -eq $batchId -and $previous.Text -eq $Text) { return }
    $firstSeen = if ($null -ne $previous -and $previous.BatchId -eq $batchId) { $previous.FirstSeen } else { $Now }
    $script:PipelineWaitState[$JobName] = [pscustomobject]@{ BatchId = $batchId; FirstSeen = $firstSeen; Text = $Text }
    if (-not $IsRetry) { Set-OrchestratorPipelineJobStatus -BatchId $batchId -JobName $JobName -Status Pending -Attempt $Attempt -Detail $Text }
}

function Get-OrchestratorPipelineDependencyStatus {
    param([Parameter(Mandatory = $true)][string]$BatchId, [Parameter(Mandatory = $true)][string]$JobName)
    $path = Get-SmartM365OrchestratorPipelineJobStatusPath -SharedDataFolderPath $script:Settings.SharedDataFolderPath -BatchId $BatchId -JobName $JobName
    $script:DependencyWaitReason.Remove($JobName)
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return 'MissingStatus' }
    try { $document = Get-Content -LiteralPath $path -Raw -ErrorAction Stop | ConvertFrom-Json -Depth 20 -ErrorAction Stop }
    catch { return 'MissingStatus' }
    $owner = if ($document.PSObject.Properties['OwnerServer']) { [string]$document.OwnerServer } else { '' }
    $script:DependencyWaitReason[$JobName] = if ($owner) { 'in request: {0} on {1}' -f $document.Status, $owner } else { 'in request: {0}' -f $document.Status }
    return [string]$document.Status
}

function Test-JobSelected {
    param([Parameter(Mandatory = $true)][string]$JobName)

    if ($Skip.Count -gt 0 -and $Skip -contains $JobName) { return $false }
    if ($Only.Count -gt 0 -and $Only -notcontains $JobName) { return $false }
    return $true
}

function Get-JobEffectiveAllowedServers {
    param([Parameter(Mandatory = $true)]$Job)

    $list = @($Job.AllowedServers)
    if ($list.Count -eq 0) { $list = @($script:Settings.DefaultAllowedServers) }
    return $list
}

function Get-ElectedJobOwner {
    param([Parameter(Mandatory = $true)][string]$JobName)

    if ($null -eq $script:ElectionPlan) { return '' }
    $assignment = @($script:ElectionPlan.Assignments | Where-Object { [string]$_.JobName -eq $JobName } | Select-Object -First 1)
    if ($assignment.Count -eq 0) { return '' }
    return [string]$assignment[0].OwnerServer
}

function Update-OrchestratorElectedOwnership {
    param([Parameter(Mandatory = $true)][datetime]$Now)

    # A missing plan is not evidence of an ownership change. Retain the previous
    # boundary through a transient share failure, but never launch without a plan.
    if ($null -eq $script:ElectionPlan) { return }
    $owned = @{}
    foreach ($job in $script:Manifest.OrderedJobs) {
        if ($job.AssignmentMode -ne 'Elected' -or (Get-ElectedJobOwner -JobName $job.Name) -ne $env:COMPUTERNAME) { continue }
        $owned[$job.Name] = if ($script:ElectedOwnershipSince.ContainsKey($job.Name)) {
            $script:ElectedOwnershipSince[$job.Name]
        } else { $Now }
    }
    # An unchanged owner keeps its boundary even when the plan ID changes. Loss
    # of ownership removes it, so a later reassignment gets a fresh boundary.
    $script:ElectedOwnershipSince = $owned
}

function Get-ManualJobMissingCapabilities {
    # A forced Manual job runs only where this server's effective capabilities (after launch
    # prerequisite blocks) cover its RequiredCapabilities; unknown capabilities fail closed.
    param([Parameter(Mandatory = $true)]$Job)
    $ready = if ($null -ne $script:ServerCapabilities) { @($script:ServerCapabilities.ReadyCapabilities) } else { @() }
    return @(@($Job.RequiredCapabilities) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) -and [string]$_ -notin $ready } | ForEach-Object { [string]$_ })
}

function Test-OrchestratorLocalServerActive {
    # Cluster ServerStates (1.5.76): an Inactive server keeps running as a resident but launches no job.
    # Without explicit states (older cluster document, local configuration) every server is Active.
    # -ServerName checks a peer with the same rule (peer job monitoring); default = this server.
    param([string]$ServerName = '')
    $settings = if (Test-Path -LiteralPath 'variable:script:Settings') { $script:Settings } else { $null }
    if ($null -eq $settings -or -not $settings.PSObject.Properties['ServerStates']) { return $true }
    $states = $settings.ServerStates
    $localServerName = if ([string]::IsNullOrWhiteSpace($ServerName)) { ([string]$env:COMPUTERNAME).ToUpperInvariant() } else { $ServerName.Trim().ToUpperInvariant() }
    if ($states -is [hashtable] -and $states.ContainsKey($localServerName)) { return ([string]$states[$localServerName] -eq 'Active') }
    return -not ($settings.PSObject.Properties['ServerStatesExplicit'] -and [bool]$settings.ServerStatesExplicit)
}

function Get-OrchestratorLocalServerState {
    if (Test-OrchestratorLocalServerActive) { return 'Active' }
    return 'Inactive'
}

function Test-JobAllowedOnServer {
    param(
        [Parameter(Mandatory = $true)]$Job,
        [switch]$AllowManual
    )

    # An Inactive server takes no job at all: elected, pinned, legacy, manual (-Force), pipeline or adopted retry.
    if (-not (Test-OrchestratorLocalServerActive)) { return $false }
    switch ([string]$Job.AssignmentMode) {
        'Manual' { return ([bool]$AllowManual -and @(Get-ManualJobMissingCapabilities -Job $Job).Count -eq 0) }
        'Elected' {
            # A retry adopted from the server where the job failed may run here (Invoke-RetryHandoffAdoption).
            if ($script:State -is [hashtable] -and $script:State['Jobs'] -is [hashtable] -and $script:State['Jobs'].ContainsKey([string]$Job.Name)) {
                $adopted = $script:State['Jobs'][[string]$Job.Name]['PendingRetry']
                if ($adopted -is [hashtable] -and $adopted.ContainsKey('HandoffFrom') -and $adopted['HandoffFrom']) { return $true }
            }
            $owner = Get-ElectedJobOwner -JobName $Job.Name
            return (-not [string]::IsNullOrWhiteSpace($owner) -and $owner -eq $env:COMPUTERNAME)
        }
        default {
            # Legacy and Pinned retain the original allowlist behavior.
            $list = Get-JobEffectiveAllowedServers -Job $Job
            if ($list.Count -eq 0) { return $true }
            return ($list -contains $env:COMPUTERNAME)
        }
    }
}

function Get-OrchestratorDurationMedians {
    $result = @{}
    try {
        $rows = @(Get-OrchestratorJobRunsForWindow -Now (Get-Date) -Hours ($script:Settings.ElectionHistoryDays * 24) | Where-Object { $_.Status -eq 'Success' -and [double]$_.DurationSec -gt 0 })
        foreach ($group in @($rows | Group-Object JobName)) {
            $values = @($group.Group | ForEach-Object { [double]$_.DurationSec / 60.0 } | Sort-Object)
            if ($values.Count -eq 0) { continue }
            $middle = [int][math]::Floor($values.Count / 2)
            $median = if (($values.Count % 2) -eq 1) { $values[$middle] } else { ($values[$middle - 1] + $values[$middle]) / 2.0 }
            $result[[string]$group.Name] = [math]::Max(0.1, $median)
        }
    }
    catch {
        Write-OrchestratorLog -Message ("Election duration history could not be read; manifest estimates will be used: {0}" -f $_.Exception.Message) -Level WARN
    }
    return $result
}

function Update-OrchestratorServerCapabilities {
    param([switch]$ForceRefresh)

    if (-not $script:Settings.DistributedSchedulingEnabled) { return }
    $nowUtc = [datetime]::UtcNow
    $refreshMinutes = if ($script:CapabilityFailureRetryMinutes -gt 0) { [math]::Min($script:Settings.CapabilityRefreshMinutes, $script:CapabilityFailureRetryMinutes) } else { $script:Settings.CapabilityRefreshMinutes }
    if (-not $ForceRefresh -and $script:LastCapabilityRefreshUtc -ne [datetime]::MinValue -and
        $nowUtc -lt $script:LastCapabilityRefreshUtc.AddMinutes($refreshMinutes)) { return }

    $script:LastCapabilityRefreshUtc = $nowUtc
    try {
        $capabilities = Get-SmartM365OrchestratorServerCapability `
            -ServerName $env:COMPUTERNAME `
            -SharedDataFolderPath $script:Settings.SharedDataFolderPath `
            -TenantId $global:TenantId `
            -AppId $global:AppId `
            -CertificateThumbprint $global:Thumbprint `
            -Organization $script:Settings.ExchangeOnlineOrganization `
            -ProbeMode $script:Settings.CapabilityProbeMode `
            -ProbeTimeoutSeconds $script:Settings.CapabilityProbeTimeoutSeconds `
            -DataPathChecks @(Get-OrchestratorTenantDataPathCheck) `
            -PathTimeoutSeconds $script:Settings.PrerequisitePathTimeoutSeconds `
            -CertificateExpiryWarningDays $script:Settings.CertificateExpiryWarningDays `
            -OnProgress { Update-OrchestratorHeartbeatDuringLongOperation }
        $capabilities | Add-Member -NotePropertyName ElectionWeight -NotePropertyValue $script:Settings.ElectionWeight -Force
        $localJobPolicy = if ($script:Settings.ServerJobPolicies.ContainsKey($env:COMPUTERNAME)) { $script:Settings.ServerJobPolicies[$env:COMPUTERNAME] } else { $null }
        $capabilities | Add-Member -NotePropertyName ServerJobPolicy -NotePropertyValue $localJobPolicy -Force
        $capabilities | Add-Member -NotePropertyName ServerState -NotePropertyValue (Get-OrchestratorLocalServerState) -Force
        # Launch-time prerequisite blocks stay applied until their own re-check passes.
        $script:ServerCapabilitiesBase = $capabilities
        # Retry a failed capability used by an enabled elected job sooner, without
        # declaring it ready until a real probe succeeds. Missing components are not transient.
        $required = @($script:Manifest.OrderedJobs | Where-Object { $_.Enabled -and $_.AssignmentMode -eq 'Elected' } | ForEach-Object { @($_.RequiredCapabilities) } | Where-Object { $_ } | Sort-Object -Unique)
        $failed = @($capabilities.Results | Where-Object { -not $_.Ready -and -not $_.ComponentMissing -and $_.Name -in $required })
        if ($failed.Count -gt 0) {
            $script:CapabilityFailureRetryMinutes = if ($script:CapabilityFailureRetryMinutes -le 0) { 10 } else { [math]::Min(30, $script:CapabilityFailureRetryMinutes + 10) }
            Write-OrchestratorLog -Message ("Required capability probe failed ({0}); retry in {1} minutes." -f (($failed.Name) -join ', '), $script:CapabilityFailureRetryMinutes) -Level WARN
        }
        else { $script:CapabilityFailureRetryMinutes = 0 }
        Publish-OrchestratorEffectiveCapability
        $readyText = if (@($script:ServerCapabilities.ReadyCapabilities).Count -gt 0) { @($script:ServerCapabilities.ReadyCapabilities) -join ', ' } else { 'none' }
        $jobPolicyText = if ($null -ne $localJobPolicy) { 'only jobs requiring ' + (@($localJobPolicy.OnlyJobsRequiring) -join ', ') } else { 'none' }
        Write-OrchestratorLog -Message ("Automatic server capabilities refreshed: ready={0}; probeMode={1}; weight={2}; jobPolicy={3}; serverState={4}; file={5}." -f $readyText, $capabilities.ProbeMode, $script:Settings.ElectionWeight, $jobPolicyText, (Get-OrchestratorLocalServerState), $script:Settings.CapabilitiesPath)
        foreach ($probe in @($capabilities.Results | Where-Object { -not $_.Ready })) {
            # A component that is simply not installed here is expected on servers that do not host it.
            if ($probe.PSObject.Properties['ComponentMissing'] -and [bool]$probe.ComponentMissing) {
                Write-OrchestratorLog -Message ("Capability {0} not available on this server (component not installed): {1}" -f $probe.Name, $probe.Detail)
            }
            else { Write-OrchestratorLog -Message ("Capability {0} unavailable: {1}" -f $probe.Name, $probe.Detail) -Level WARN }
        }
        foreach ($block in @($script:ServerCapabilities.PrerequisiteBlocks)) {
            Write-OrchestratorLog -Message ("Launch prerequisite block kept until its re-check passes: {0}: {1}" -f $block.Name, $block.Detail) -Level WARN
        }
    }
    catch {
        $script:ServerCapabilities = $null
        $script:ServerCapabilitiesBase = $null
        $script:CapabilityFailureRetryMinutes = if ($script:CapabilityFailureRetryMinutes -le 0) { 10 } else { [math]::Min(30, $script:CapabilityFailureRetryMinutes + 10) }
        Write-OrchestratorLog -Message ("Automatic capability detection failed; elected jobs fail closed: {0}" -f $_.Exception.Message) -Level ERROR
    }
}

# ==========================================================
# Launch prerequisites (application certificate, shares)
# ==========================================================
function Get-OrchestratorPrerequisiteBlockTable {
    # Persisted with the state: a recycle keeps the blocks published until a re-check passes.
    if (-not $script:State.ContainsKey('PrerequisiteBlocks') -or $script:State.PrerequisiteBlocks -isnot [hashtable]) {
        $script:State.PrerequisiteBlocks = @{}
    }
    return $script:State.PrerequisiteBlocks
}

function Get-OrchestratorTenantDataPathCheck {
    return @(foreach ($root in @($script:Settings.TenantDataRoots)) {
            [pscustomobject]@{ Name = [string]$root.Name; Path = [string]$root.Path; Access = 'ReadWrite'; PathType = 'Container'; Capability = 'SharedRuntime' }
        })
}

function Get-OrchestratorJobPrerequisitePathCheck {
    param([Parameter(Mandatory = $true)]$Job)

    $checks = [System.Collections.Generic.List[object]]::new()
    $checks.Add([pscustomobject]@{ Name = 'Job script'; Path = (Resolve-OrchestratorJobPath -Path $Job.ScriptPath); Access = 'Read'; PathType = 'Leaf'; Capability = '' })
    if ($null -ne (Get-OrchestratorJobLaunchDefinition -Job $Job)) {
        # The catalog engine replaces the launcher: check the module instead.
        $checks.Add([pscustomobject]@{ Name = 'Launch module'; Path = $script:LaunchModulePath; Access = 'Read'; PathType = 'Leaf'; Capability = '' })
    }
    elseif ($Job.PSObject.Properties['LauncherPath'] -and -not [string]::IsNullOrWhiteSpace([string]$Job.LauncherPath)) {
        $checks.Add([pscustomobject]@{ Name = 'Job launcher'; Path = (Resolve-OrchestratorJobPath -Path ([string]$Job.LauncherPath)); Access = 'Read'; PathType = 'Leaf'; Capability = '' })
    }
    foreach ($dataCheck in @(Get-OrchestratorTenantDataPathCheck)) { $checks.Add($dataCheck) }
    if ($Job.PSObject.Properties['RequiredPaths']) {
        foreach ($requiredPath in @($Job.RequiredPaths)) {
            $resolved = Resolve-OrchestratorJobPath -Path (Resolve-OrchestratorJobArguments -Arguments ([string]$requiredPath.Path))
            $checks.Add([pscustomobject]@{ Name = 'Required path'; Path = $resolved; Access = [string]$requiredPath.Access; PathType = [string]$requiredPath.PathType; Capability = '' })
        }
    }
    return $checks.ToArray()
}

function Test-OrchestratorJobLaunchPrerequisite {
    param(
        [Parameter(Mandatory = $true)]$Job,
        [datetime]$NowUtc = [datetime]::UtcNow
    )

    try { $pathChecks = Get-OrchestratorJobPrerequisitePathCheck -Job $Job }
    catch {
        return [pscustomobject]@{
            Ready = $false
            Certificate = $null
            Failures = @([pscustomobject]@{
                    Key = 'JobPaths|' + $Job.Name; Kind = 'JobPaths'; Name = 'Job paths'; Path = ''; Access = 'Read'; PathType = 'Leaf'
                    Capabilities = @(); JobSpecific = $true; Detail = ("Job paths could not be resolved: {0}" -f $_.Exception.Message)
                })
        }
    }
    return Test-SmartM365OrchestratorLaunchPrerequisite -RequiredCapabilities @($Job.RequiredCapabilities) -CertificateThumbprint ([string]$global:Thumbprint) -PathChecks $pathChecks -Cache $script:PrerequisiteCache -CacheMinutes $script:Settings.PrerequisiteCacheMinutes -PathTimeoutSeconds $script:Settings.PrerequisitePathTimeoutSeconds -CertificateExpiryWarningDays $script:Settings.CertificateExpiryWarningDays -ServerName $env:COMPUTERNAME -NowUtc $NowUtc
}

function Register-OrchestratorPrerequisiteFailure {
    # Returns $true when the published capabilities must change.
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][object[]]$Failures,
        [datetime]$NowUtc = [datetime]::UtcNow
    )

    $blocks = Get-OrchestratorPrerequisiteBlockTable
    $changed = $false
    foreach ($failure in $Failures) {
        $key = [string]$failure.Key
        if (-not $blocks.ContainsKey($key)) {
            $blocks[$key] = @{
                Key = $key; Kind = [string]$failure.Kind; Name = [string]$failure.Name; Path = [string]$failure.Path
                Access = [string]$failure.Access; PathType = [string]$failure.PathType
                Capabilities = @($failure.Capabilities | ForEach-Object { [string]$_ }); JobSpecific = [bool]$failure.JobSpecific
                Jobs = @(); Detail = [string]$failure.Detail; SinceUtc = $NowUtc.ToString('o'); LastCheckedUtc = $NowUtc.ToString('o')
                AlertSentUtc = ''; AlertAttemptUtc = ''; AlertDetail = ''
            }
            if (@($blocks[$key].Capabilities).Count -gt 0) { $changed = $true }
            $withdrawn = if (@($blocks[$key].Capabilities).Count -gt 0) { @($blocks[$key].Capabilities) -join ', ' } else { 'none (job-specific)' }
            Write-OrchestratorLog -Message ("Launch prerequisite missing on {0}: {1} Capabilities withdrawn: {2}." -f $env:COMPUTERNAME, $failure.Detail, $withdrawn) -Level ERROR
        }
        $entry = $blocks[$key]
        $entry.Detail = [string]$failure.Detail
        $entry.LastCheckedUtc = $NowUtc.ToString('o')
        if ($JobName -notin @($entry.Jobs)) {
            $entry.Jobs = @(@($entry.Jobs) + $JobName | Sort-Object -Unique)
            if ($entry.JobSpecific) { $changed = $true }
        }
    }
    return $changed
}

function Publish-OrchestratorEffectiveCapability {
    # Probed capabilities minus the prerequisites that failed at launch time; the election plan
    # reads this file, so a withdrawn capability or job is reassigned to another eligible server.
    if ($null -eq $script:ServerCapabilitiesBase) { return }
    $blocks = @((Get-OrchestratorPrerequisiteBlockTable).Values)
    $blockedCapabilities = @($blocks | ForEach-Object { @($_.Capabilities) } | Where-Object { $_ } | Sort-Object -Unique)
    $blockedJobs = @($blocks | Where-Object { $_.JobSpecific } | ForEach-Object { @($_.Jobs) } | Where-Object { $_ } | Sort-Object -Unique)
    $effective = [ordered]@{}
    foreach ($property in $script:ServerCapabilitiesBase.PSObject.Properties) { $effective[$property.Name] = $property.Value }
    $effective.ReadyCapabilities = @($script:ServerCapabilitiesBase.ReadyCapabilities | Where-Object { $_ -notin $blockedCapabilities })
    $effective.BlockedJobs = $blockedJobs
    $effective.PrerequisiteBlocks = @($blocks | Sort-Object { [string]$_.Key } | ForEach-Object {
            [pscustomobject]@{ Name = [string]$_.Name; Kind = [string]$_.Kind; Path = [string]$_.Path; Capabilities = @($_.Capabilities); Jobs = @($_.Jobs); Detail = [string]$_.Detail; SinceUtc = [string]$_.SinceUtc }
        })
    $script:ServerCapabilities = [pscustomobject]$effective
    $script:LastElectionPlanRefreshUtc = [datetime]::MinValue
    Write-FileAtomically -Path $script:Settings.CapabilitiesPath -Content ($script:ServerCapabilities | ConvertTo-Json -Depth 10)
}

function Test-OrchestratorLaunchPrerequisiteGate {
    # Runs before any lease or claim: a blocked occurrence is not consumed and stays due.
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][datetime]$Occurrence,
        [Parameter(Mandatory = $true)][string]$Reason,
        [int]$Attempt = 0,
        [switch]$IsForced,
        [AllowNull()]$PipelineInfo = $null,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    if (-not $script:Settings.LaunchPrerequisiteChecksEnabled) { return $true }
    $name = [string]$Job.Name
    $nowUtc = $Now.ToUniversalTime()
    $check = Test-OrchestratorJobLaunchPrerequisite -Job $Job -NowUtc $nowUtc
    if ($check.Ready) {
        [void]$script:PrerequisiteBlockedOccurrences.Remove($name)
        return $true
    }

    $failures = @($check.Failures)
    if (Register-OrchestratorPrerequisiteFailure -JobName $name -Failures $failures -NowUtc $nowUtc) {
        try { Publish-OrchestratorEffectiveCapability }
        catch { Write-OrchestratorLog -Message ("Withdrawn capabilities could not be published: {0}" -f $_.Exception.Message) -Level WARN }
    }
    $detail = ($failures | ForEach-Object { [string]$_.Detail }) -join ' '
    $outcome = if ($IsForced) { '-Force request refused.' }
    elseif ($Job.AssignmentMode -eq 'Elected') { 'The capability or job is withdrawn from this server so the election can reassign the occurrence to another eligible server.' }
    else { 'The occurrence stays due and is retried here when the prerequisite check cache expires.' }
    $occurrenceKey = $Occurrence.ToUniversalTime().ToString('o')
    if (-not $script:PrerequisiteBlockedOccurrences.ContainsKey($name) -or $script:PrerequisiteBlockedOccurrences[$name] -ne $occurrenceKey) {
        $script:PrerequisiteBlockedOccurrences[$name] = $occurrenceKey
        try { Add-JobRunCsvRow -JobName $name -ScheduledTime $Occurrence -StartTime $null -EndTime $Now -DurationSec 0 -ExitCode $null -Status 'BlockedPrerequisite' -RetryCount $Attempt -LogPath '' }
        catch { Write-OrchestratorLog -Message ("Job {0}: BlockedPrerequisite run row could not be written: {1}" -f $name, $_.Exception.Message) -Level WARN }
        Write-OrchestratorLog -Message ("Job {0}: {1} occurrence {2} not launched on {3} (BlockedPrerequisite): {4} {5}" -f $name, $Reason, $Occurrence.ToString('yyyy-MM-dd HH:mm'), $env:COMPUTERNAME, $detail, $outcome) -Level ERROR
        if ($null -ne $PipelineInfo -and $Reason -eq 'pipeline') {
            Set-OrchestratorPipelineJobStatus -BatchId ([string]$PipelineInfo.BatchId) -JobName $name -Status Pending -Attempt $Attempt -Detail ("Waiting for launch prerequisites on {0}: {1}" -f $env:COMPUTERNAME, $detail)
        }
    }
    if ($IsForced) { $script:ForcedPending = @($script:ForcedPending | Where-Object { $_ -ne $name }) }
    if ($null -ne $PipelineInfo) {
        $waitTimeout = [int]$Job.DependencyWaitTimeoutMinutes
        if ($waitTimeout -le 0) { $waitTimeout = [int]$script:Settings.DependencyWaitTimeoutMinutes }
        $waitMinutes = [int]([datetime]::UtcNow - (Get-OrchestratorPipelineWaitStartUtc -PipelineInfo $PipelineInfo)).TotalMinutes
        if ($waitTimeout -gt 0 -and $waitMinutes -ge $waitTimeout) {
            Set-OrchestratorPipelineJobStatus -BatchId ([string]$PipelineInfo.BatchId) -JobName $name -Status BlockedPrerequisite -Attempt $Attempt -Detail ("Launch prerequisites still missing on {0} after {1} min: {2}" -f $env:COMPUTERNAME, $waitMinutes, $detail)
        }
    }
    return $false
}

function Send-OrchestratorPrerequisiteAlert {
    param(
        [Parameter(Mandatory = $true)][datetime]$NowUtc,
        [AllowEmptyCollection()][object[]]$Recovered = @()
    )

    $server = [string]$env:COMPUTERNAME
    $blocks = Get-OrchestratorPrerequisiteBlockTable
    $nowOffset = [datetimeoffset]$NowUtc
    $due = @($blocks.Values | Where-Object {
            $attempt = ConvertTo-OrchestratorUtcTime -Value $_.AlertAttemptUtc
            $sent = ConvertTo-OrchestratorUtcTime -Value $_.AlertSentUtc
            if ($null -ne $attempt -and ($null -eq $sent -or $attempt -gt $sent) -and ($nowOffset - $attempt).TotalMinutes -lt 30) { $false }
            else { $null -eq $sent -or [string]$_.AlertDetail -ne [string]$_.Detail -or ($nowOffset - $sent).TotalHours -ge $script:Settings.PrerequisiteAlertRepeatHours }
        })
    if ($due.Count -gt 0) {
        $cell = "style='padding:5px;border:1px solid #DDDDDD;'"
        $rows = foreach ($entry in @($blocks.Values | Sort-Object { [string]$_.Key })) {
            $capabilities = if (@($entry.Capabilities).Count -gt 0) { @($entry.Capabilities) -join ', ' } else { 'job-specific' }
            "<tr><td $cell>{0}</td><td $cell>{1}</td><td $cell>{2}</td><td $cell>{3}</td><td $cell>{4}</td></tr>" -f (ConvertTo-HtmlText -Text $entry.Name), (ConvertTo-HtmlText -Text $capabilities), (ConvertTo-HtmlText -Text (@($entry.Jobs) -join ', ')), (ConvertTo-HtmlText -Text $entry.SinceUtc), (ConvertTo-HtmlText -Text $entry.Detail)
        }
        $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:#D13438;'>Orchestrator launch prerequisites missing</h2>
<p>Server <b>$(ConvertTo-HtmlText -Text $server)</b> did not launch job(s) for tenant <b>$(ConvertTo-HtmlText -Text $Tenant)</b> because a prerequisite is missing. No occurrence was consumed: elected jobs are reassigned to another eligible server when one exists, other jobs stay due on this server.</p>
<table style='border-collapse:collapse;width:100%;'><thead><tr><th $cell>Prerequisite</th><th $cell>Withdrawn capabilities</th><th $cell>Jobs</th><th $cell>Since (UTC)</th><th $cell>Details</th></tr></thead><tbody>$($rows -join '')</tbody></table>
<p>Check the application certificate (store, expiry, private key permission for the service account) and the shares used by the scripts and the tenant data roots.</p>
<p style='color:#5F6B7A;'>Sent by $ScriptName v$ScriptVersion on $(ConvertTo-HtmlText -Text $server).</p>
</body></html>
"@
        $sentNow = [bool](Send-OrchestratorMail -Subject "[SmartM365 Orchestrator][$Tenant] Launch prerequisites missing on $server" -HtmlBody $body -IsError)
        foreach ($entry in $due) {
            $entry.AlertAttemptUtc = $NowUtc.ToString('o')
            if ($sentNow) { $entry.AlertSentUtc = $NowUtc.ToString('o'); $entry.AlertDetail = [string]$entry.Detail }
        }
    }

    $recoveredAlerted = @($Recovered | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.AlertSentUtc) })
    if ($recoveredAlerted.Count -gt 0) {
        $items = ($recoveredAlerted | ForEach-Object { '<li>{0}: {1}</li>' -f (ConvertTo-HtmlText -Text $_.Name), (ConvertTo-HtmlText -Text (@($_.Jobs) -join ', ')) }) -join ''
        $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:#107C10;'>Orchestrator launch prerequisites recovered</h2>
<p>Server <b>$(ConvertTo-HtmlText -Text $server)</b> verified again the following prerequisite(s) for tenant <b>$(ConvertTo-HtmlText -Text $Tenant)</b>; its capabilities are published again.</p>
<ul>$items</ul>
<p style='color:#5F6B7A;'>Sent by $ScriptName v$ScriptVersion on $(ConvertTo-HtmlText -Text $server).</p>
</body></html>
"@
        $null = Send-OrchestratorMail -Subject "[SmartM365 Orchestrator][$Tenant] Launch prerequisites recovered on $server" -HtmlBody $body
    }
}

function Update-OrchestratorCertificateExpiryWarning {
    param([Parameter(Mandatory = $true)][datetime]$NowUtc)

    if ($script:Settings.CertificateExpiryWarningDays -le 0 -or [string]::IsNullOrWhiteSpace([string]$global:Thumbprint)) { return }
    $certificate = Get-SmartM365OrchestratorCachedCertificateReadiness -Thumbprint ([string]$global:Thumbprint) -Cache $script:PrerequisiteCache -CacheMinutes $script:Settings.PrerequisiteCacheMinutes -ExpiryWarningDays $script:Settings.CertificateExpiryWarningDays -NowUtc $NowUtc
    $script:LastCertificateReadiness = $certificate
    if (-not $certificate.Ready -or -not $certificate.ExpiresSoon) { return }
    if (-not $script:State.ContainsKey('CertificateExpiryWarning') -or $script:State.CertificateExpiryWarning -isnot [hashtable]) {
        $script:State.CertificateExpiryWarning = @{ LastSentDate = ''; LastAttemptUtc = '' }
    }
    $warning = $script:State.CertificateExpiryWarning
    $today = $NowUtc.ToLocalTime().ToString('yyyy-MM-dd')
    if ([string]$warning.LastSentDate -eq $today) { return }
    $lastAttempt = ConvertTo-OrchestratorUtcTime -Value $warning.LastAttemptUtc
    if ($null -ne $lastAttempt -and (([datetimeoffset]$NowUtc) - $lastAttempt).TotalMinutes -lt 30) { return }
    $warning.LastAttemptUtc = $NowUtc.ToString('o')

    $notAfter = (ConvertTo-OrchestratorUtcTime -Value $certificate.NotAfterUtc).ToString('yyyy-MM-dd HH:mm')
    $message = "Application certificate expires in {0} day(s), on {1} UTC (warning threshold {2} days), on {3}. Renew it and install it with its private key for the service account on every orchestrator server before that date." -f $certificate.DaysRemaining, $notAfter, $script:Settings.CertificateExpiryWarningDays, $env:COMPUTERNAME
    Write-OrchestratorLog -Message $message -Level WARN
    $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2 style='color:#FF8C00;'>Orchestrator application certificate expires soon</h2>
<p>Tenant <b>$(ConvertTo-HtmlText -Text $Tenant)</b>: $(ConvertTo-HtmlText -Text $message)</p>
<p>Once expired, Graph, Exchange Online and Teams jobs are no longer launched on this server.</p>
<p style='color:#5F6B7A;'>Sent by $ScriptName v$ScriptVersion on $(ConvertTo-HtmlText -Text $env:COMPUTERNAME).</p>
</body></html>
"@
    if (Send-OrchestratorMail -Subject "[SmartM365 Orchestrator][$Tenant] Application certificate expires in $($certificate.DaysRemaining) day(s) ($env:COMPUTERNAME)" -HtmlBody $body -IsError) {
        $warning.LastSentDate = $today
    }
}

function Invoke-OrchestratorPrerequisiteMonitoring {
    # Re-checks recorded blocks (throttled by the cache duration), republishes recovered
    # capabilities, sends deduplicated alerts and the certificate expiry warning.
    param([Parameter(Mandatory = $true)][datetime]$Now)

    $nowUtc = $Now.ToUniversalTime()
    $nowOffset = [datetimeoffset]$nowUtc
    $blocks = Get-OrchestratorPrerequisiteBlockTable
    $recovered = [System.Collections.Generic.List[object]]::new()
    $throttleMinutes = [math]::Max(1, [int]$script:Settings.PrerequisiteCacheMinutes)
    foreach ($key in @($blocks.Keys)) {
        $entry = $blocks[$key]
        $lastChecked = ConvertTo-OrchestratorUtcTime -Value $entry.LastCheckedUtc
        if ($null -ne $lastChecked -and ($nowOffset - $lastChecked).TotalMinutes -lt $throttleMinutes) { continue }
        $knownJobs = @($entry.Jobs | Where-Object { $script:Manifest.JobsByName.ContainsKey([string]$_) })
        $ready = $false
        $detail = ''
        if ($entry.JobSpecific -and $knownJobs.Count -eq 0) { $ready = $true }
        elseif ($entry.Kind -eq 'Certificate') {
            $certificate = Get-SmartM365OrchestratorCachedCertificateReadiness -Thumbprint ([string]$global:Thumbprint) -Cache $script:PrerequisiteCache -CacheMinutes $script:Settings.PrerequisiteCacheMinutes -ExpiryWarningDays $script:Settings.CertificateExpiryWarningDays -NowUtc $nowUtc
            $ready = [bool]$certificate.Ready
            $detail = [string]$certificate.Detail
        }
        elseif ($entry.Kind -eq 'Path') {
            $capability = if (@($entry.Capabilities).Count -gt 0) { [string]@($entry.Capabilities)[0] } else { '' }
            $pathCheck = [pscustomobject]@{ Name = $entry.Name; Path = $entry.Path; Access = $entry.Access; PathType = $entry.PathType; Capability = $capability }
            $result = Test-SmartM365OrchestratorLaunchPrerequisite -PathChecks @($pathCheck) -Cache $script:PrerequisiteCache -CacheMinutes $script:Settings.PrerequisiteCacheMinutes -PathTimeoutSeconds $script:Settings.PrerequisitePathTimeoutSeconds -ServerName $env:COMPUTERNAME -NowUtc $nowUtc
            $ready = [bool]$result.Ready
            if (-not $ready) { $detail = [string]$result.Failures[0].Detail }
        }
        else {
            $ready = $true
            foreach ($jobName in $knownJobs) {
                try { $null = Get-OrchestratorJobPrerequisitePathCheck -Job $script:Manifest.JobsByName[[string]$jobName] }
                catch { $ready = $false; $detail = ("Job paths could not be resolved: {0}" -f $_.Exception.Message) }
            }
        }
        $entry.LastCheckedUtc = $nowUtc.ToString('o')
        if ($ready) {
            [void]$blocks.Remove($key)
            $recovered.Add($entry)
            foreach ($jobName in @($entry.Jobs)) { [void]$script:PrerequisiteBlockedOccurrences.Remove([string]$jobName) }
            $target = if ($entry.Path) { $entry.Path } else { $entry.Kind }
            $jobsText = if (@($entry.Jobs).Count -gt 0) { @($entry.Jobs) -join ', ' } else { 'none' }
            Write-OrchestratorLog -Message ("Launch prerequisite recovered on {0}: {1} ({2}); affected jobs: {3}." -f $env:COMPUTERNAME, $entry.Name, $target, $jobsText)
        }
        elseif ($detail) { $entry.Detail = $detail }
    }
    if ($recovered.Count -gt 0) {
        try { Publish-OrchestratorEffectiveCapability }
        catch { Write-OrchestratorLog -Message ("Recovered capabilities could not be published: {0}" -f $_.Exception.Message) -Level WARN }
    }
    Send-OrchestratorPrerequisiteAlert -NowUtc $nowUtc -Recovered $recovered.ToArray()
    Update-OrchestratorCertificateExpiryWarning -NowUtc $nowUtc
}

function New-OrchestratorPrerequisiteSummaryHtml {
    # Certificate expiry and open launch blocks of every server, from their published capabilities.
    $cell = "style='padding:5px;border:1px solid #DDDDDD;'"
    $servers = @($script:Settings.ExpectedOrchestratorServers + $env:COMPUTERNAME | ForEach-Object { ([string]$_).ToUpperInvariant() } | Where-Object { $_ } | Sort-Object -Unique)
    $rows = foreach ($serverName in $servers) {
        $certificateText = 'unknown'
        $blocksText = 'none'
        try {
            $path = Join-Path -Path (Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath $serverName) -ChildPath 'Orchestrator-Capabilities.json'
            if (Get-SmartM365JsonReadPath $path -Optional) {
                $document = (Read-SmartM365JsonDocument $path).Document
                if ($document.PSObject.Properties['CertificateStatus'] -and $null -ne $document.CertificateStatus) {
                    $status = $document.CertificateStatus
                    $notAfter = ConvertTo-OrchestratorUtcTime -Value $status.NotAfterUtc
                    $certificateText = if ($status.Ready -and $null -ne $notAfter) {
                        "valid until {0} UTC ({1} day(s){2})" -f $notAfter.ToString('yyyy-MM-dd'), $status.DaysRemaining, $(if ($status.ExpiresSoon) { ', renew soon' } else { '' })
                    } else { [string]$status.Reason }
                }
                if ($document.PSObject.Properties['PrerequisiteBlocks'] -and @($document.PrerequisiteBlocks).Count -gt 0) {
                    $blocksText = (@($document.PrerequisiteBlocks) | ForEach-Object { '{0}: {1}' -f $_.Name, $_.Detail }) -join ' | '
                }
            }
        }
        catch { $certificateText = 'capabilities unreadable: ' + $_.Exception.Message }
        "<tr><td $cell>{0}</td><td $cell>{1}</td><td $cell>{2}</td></tr>" -f (ConvertTo-HtmlText -Text $serverName), (ConvertTo-HtmlText -Text $certificateText), (ConvertTo-HtmlText -Text $blocksText)
    }
    return "<table style='border-collapse:collapse;width:100%;'><thead><tr><th $cell>Server</th><th $cell>Application certificate</th><th $cell>Open launch prerequisite blocks</th></tr></thead><tbody>$($rows -join '')</tbody></table>"
}

function Test-OrchestratorTransientReadError {
    # Sharing violation, lock or torn read on the share: worth a short retry. Any other error is final.
    param([AllowNull()][Exception]$Exception)
    for ($current = $Exception; $null -ne $current; $current = $current.InnerException) {
        if ($current -is [System.IO.IOException]) { return $true }
        if ($current.Data.Contains('SmartM365JsonInvalidSyntax')) { return $true }
    }
    return $false
}

function Read-OrchestratorSharedJsonDocument {
    # Shared heartbeat, capability and plan files are replaced while peers read them (1.5.79):
    # a sharing violation is retried briefly instead of being taken as a missing server or plan.
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [int[]]$RetryDelaysMilliseconds = @(250, 500, 1000)
    )
    $attempt = 0
    while ($true) {
        try { return (Read-SmartM365JsonDocument $Path).Document }
        catch {
            if ($attempt -ge $RetryDelaysMilliseconds.Count -or -not (Test-OrchestratorTransientReadError -Exception $_.Exception)) { throw }
            Start-Sleep -Milliseconds $RetryDelaysMilliseconds[$attempt]
            $attempt++
        }
    }
}

function Get-OrchestratorElectionExclusionMinutes {
    # A server leaves the election plan only once its heartbeat is clearly older than the peer
    # stale threshold (1.5.79): a slow share or a long tick must not reshuffle every job.
    $stale = [int]$script:Settings.PeerHeartbeatStaleMinutes
    $configured = if ($script:Settings.PSObject.Properties['ElectionServerExclusionMinutes']) { [int]$script:Settings.ElectionServerExclusionMinutes } else { 15 }
    return [math]::Max($stale, $configured)
}

function Get-LiveOrchestratorServerCapabilities {
    $nowUtc = [datetime]::UtcNow
    if (-not (Test-Path -LiteralPath 'variable:script:LiveCapabilityCache') -or $script:LiveCapabilityCache -isnot [hashtable]) { $script:LiveCapabilityCache = @{} }
    $exclusionMinutes = Get-OrchestratorElectionExclusionMinutes
    $servers = @($script:Settings.ExpectedOrchestratorServers + $env:COMPUTERNAME | Sort-Object -Unique)
    $results = @()
    foreach ($server in $servers) {
        $serverName = ([string]$server).ToUpperInvariant()
        if ($serverName -eq $env:COMPUTERNAME -and $null -ne $script:ServerCapabilities) {
            $results += $script:ServerCapabilities
            continue
        }
        try {
            $serverFolder = Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath $serverName
            $capabilityPath = Join-Path -Path $serverFolder -ChildPath 'Orchestrator-Capabilities.json'; $selectedPeerPath = Get-SmartM365JsonReadPath $capabilityPath -Optional; if ($selectedPeerPath) { $capabilityPath = $selectedPeerPath }
            $heartbeatPath = Join-Path -Path $serverFolder -ChildPath 'Orchestrator-Heartbeat.json'; $selectedPeerPath = Get-SmartM365JsonReadPath $heartbeatPath -Optional; if ($selectedPeerPath) { $heartbeatPath = $selectedPeerPath }
            if (-not (Test-Path -LiteralPath $capabilityPath -PathType Leaf) -or -not (Test-Path -LiteralPath $heartbeatPath -PathType Leaf)) {
                $script:LiveCapabilityCache.Remove($serverName)
                continue
            }
            $capabilities = Read-OrchestratorSharedJsonDocument -Path $capabilityPath
            $heartbeat = Read-OrchestratorSharedJsonDocument -Path $heartbeatPath
            $capabilityAge = ($nowUtc - ([datetime]$capabilities.GeneratedAtUtc).ToUniversalTime()).TotalMinutes
            $heartbeatUtc = ([datetime]$heartbeat.Timestamp).ToUniversalTime()
            $heartbeatAge = ($nowUtc - $heartbeatUtc).TotalMinutes
            # A planned recycle keeps its assignments so a short restart does not reshuffle the plan.
            $maxHeartbeatAge = if ($heartbeat.PSObject.Properties['Lifecycle'] -and [string]$heartbeat.Lifecycle -eq 'Recycling') { [math]::Max((Get-OrchestratorPeerRecycleGrace), $exclusionMinutes) } else { $exclusionMinutes }
            if ($capabilityAge -gt $script:Settings.CapabilityMaxAgeMinutes -or $heartbeatAge -gt $maxHeartbeatAge) {
                $script:LiveCapabilityCache.Remove($serverName)
                continue
            }
            $script:LiveCapabilityCache[$serverName] = [pscustomobject]@{ Capabilities = $capabilities; HeartbeatUtc = $heartbeatUtc }
            $results += $capabilities
        }
        catch {
            # A read that still fails after the retries keeps the last known state of the server
            # until its last good heartbeat is older than the exclusion window.
            $cached = $script:LiveCapabilityCache[$serverName]
            if ($null -ne $cached -and ($nowUtc - $cached.HeartbeatUtc).TotalMinutes -le $exclusionMinutes) {
                Write-OrchestratorRuntimeUpdateWarning -Key ("capability-read-cached:{0}:{1}" -f $serverName, $_.Exception.Message) -Message ("Server {0} kept in the election from its last known state; its capability or heartbeat file cannot be read: {1}" -f $serverName, $_.Exception.Message) -Level INFO
                $results += $cached.Capabilities
                continue
            }
            $script:LiveCapabilityCache.Remove($serverName)
            Write-OrchestratorRuntimeUpdateWarning -Key ("capability-read:{0}:{1}" -f $serverName, $_.Exception.Message) -Message ("Server {0} excluded from election because its capability or heartbeat file is invalid: {1}" -f $serverName, $_.Exception.Message)
        }
    }
    return @($results)
}

function Read-SharedElectionPlan {
    # Returns the shared plan, or the last plan read successfully when the file cannot be read
    # (1.5.79). $script:SharedElectionPlanReadFailed tells the planner not to rewrite it then.
    $script:SharedElectionPlanReadFailed = $false
    if (-not $script:Settings.DistributedSchedulingEnabled) { return $null }
    try {
        if (-not (Get-SmartM365JsonReadPath $script:Settings.ElectionPlanPath -Optional)) { return $null }
        $plan = Read-OrchestratorSharedJsonDocument -Path $script:Settings.ElectionPlanPath
        $script:LastReadElectionPlan = $plan
        return $plan
    }
    catch {
        $script:SharedElectionPlanReadFailed = $true
        $lastKnown = if (Test-Path -LiteralPath 'variable:script:LastReadElectionPlan') { $script:LastReadElectionPlan } else { $null }
        if ($null -ne $lastKnown) {
            Write-OrchestratorRuntimeUpdateWarning -Key ("plan-read-cached:{0}" -f $_.Exception.Message) -Message ("Shared election plan cannot be read; the last known plan {0} is kept: {1}" -f [string]$lastKnown.PlanId, $_.Exception.Message) -Level INFO
            return $lastKnown
        }
        Write-OrchestratorRuntimeUpdateWarning -Key ("plan-read:{0}" -f $_.Exception.Message) -Message ("Shared election plan cannot be read; elected jobs fail closed: {0}" -f $_.Exception.Message)
        return $null
    }
}

function Read-SharedElectionRebalanceRequest {
    if (-not $script:Settings.DistributedSchedulingEnabled) { return $null }
    if (-not (Get-SmartM365JsonReadPath $script:Settings.ElectionRebalanceRequestPath -Optional)) { return $null }
    try {
        $request = (Read-SmartM365JsonDocument $script:Settings.ElectionRebalanceRequestPath).Document
        if (-not $request.PSObject.Properties['RequestId'] -or [string]::IsNullOrWhiteSpace([string]$request.RequestId)) {
            throw 'RequestId is missing.'
        }
        return $request
    }
    catch {
        Write-OrchestratorRuntimeUpdateWarning -Key ("rebalance-request-read:{0}" -f $_.Exception.Message) -Message ("Shared election rebalance request cannot be read and will be ignored: {0}" -f $_.Exception.Message)
        return $null
    }
}

function Test-OrchestratorElectionRebalanceRequestPending {
    param(
        [AllowNull()]$Request,
        [AllowNull()]$Plan
    )

    if ($null -eq $Request -or -not $Request.PSObject.Properties['RequestId']) { return $false }
    $requestId = [string]$Request.RequestId
    if ([string]::IsNullOrWhiteSpace($requestId)) { return $false }
    if ($null -eq $Plan -or -not $Plan.PSObject.Properties['AppliedRebalanceRequestId']) { return $true }
    return ([string]$Plan.AppliedRebalanceRequestId -cne $requestId)
}

function Get-OrchestratorElectionPlanAssignmentSignature {
    param([AllowNull()]$Plan)

    if ($null -eq $Plan) { return '' }
    $parts = [System.Collections.Generic.List[string]]::new()
    if ($Plan.PSObject.Properties['Assignments']) {
        foreach ($assignment in @($Plan.Assignments | Sort-Object JobName, OwnerServer, GroupKey)) {
            $parts.Add(("A|{0}|{1}|{2}" -f [string]$assignment.JobName, ([string]$assignment.OwnerServer).ToUpperInvariant(), [string]$assignment.GroupKey))
        }
    }
    if ($Plan.PSObject.Properties['UnassignedGroups']) {
        foreach ($group in @($Plan.UnassignedGroups | Sort-Object GroupKey)) {
            $parts.Add(("U|{0}" -f [string]$group.GroupKey))
        }
    }
    return $parts -join "`n"
}

function Test-OrchestratorElectionPlanAssignmentsEqual {
    param(
        [AllowNull()]$Left,
        [AllowNull()]$Right
    )

    if ($null -eq $Left -or $null -eq $Right) { return $false }
    return (Get-OrchestratorElectionPlanAssignmentSignature -Plan $Left) -ceq (Get-OrchestratorElectionPlanAssignmentSignature -Plan $Right)
}

function Get-OrchestratorReportMailDispatcher {
    # One server sends the shared report mail queue (1.5.93): the first Active live server by name.
    # Live means what the election uses: a valid capability document and a fresh heartbeat. An
    # Inactive server never sends the queue; a stopped, stale or deactivated dispatcher is replaced
    # by the next one at the following tick. Without distributed scheduling an Active server sends it.
    $local = ([string]$env:COMPUTERNAME).ToUpperInvariant()
    if (-not $script:Settings.DistributedSchedulingEnabled) {
        if (Test-OrchestratorLocalServerActive) { return $local }
        return ''
    }
    $candidates = @(
        @(Get-LiveOrchestratorServerCapabilities) |
            ForEach-Object { ([string]$_.ServerName).Trim().ToUpperInvariant() } |
            Where-Object { $_ -and (Test-OrchestratorLocalServerActive -ServerName $_) } |
            Sort-Object -Unique
    )
    if ($candidates.Count -eq 0) { return '' }
    return [string]$candidates[0]
}

function Invoke-OrchestratorReportMailQueue {
    # Sends the queued report emails only on the dispatcher. Each queued message keeps its own
    # exclusive lock and Sending/Sent state, so a short overlap during a change of dispatcher
    # cannot send a message twice.
    $local = ([string]$env:COMPUTERNAME).ToUpperInvariant()
    $fallback = $false
    try { $dispatcher = Get-OrchestratorReportMailDispatcher }
    catch {
        # Peer documents unreadable: an Active server keeps sending rather than leaving the queue unattended.
        $fallback = $true
        $dispatcher = if (Test-OrchestratorLocalServerActive) { $local } else { '' }
        $script:ReportMailDispatcherError = $_.Exception.Message
    }
    $previous = Get-Variable -Name ReportMailDispatcher -Scope Script -ValueOnly -ErrorAction SilentlyContinue
    $previousFallback = [bool](Get-Variable -Name ReportMailDispatcherFallback -Scope Script -ValueOnly -ErrorAction SilentlyContinue)
    if ($null -eq $previous -or [string]$previous -ne $dispatcher -or $previousFallback -ne $fallback) {
        if ($fallback) {
            $detail = if ($dispatcher) { 'this Active server sends it until the peers are readable again' } else { 'this Inactive server does not send it' }
            Write-OrchestratorLog -Message ("Report mail queue dispatcher could not be determined ({0}); {1}." -f $script:ReportMailDispatcherError, $detail) -Level WARN
        }
        elseif ($dispatcher -eq $local) { Write-OrchestratorLog -Message 'Report mail queue dispatcher: this server (first Active live server); it sends the queued report emails.' }
        elseif ($dispatcher) { Write-OrchestratorLog -Message ("Report mail queue dispatcher: {0}; this server does not send the queued report emails." -f $dispatcher) }
        else { Write-OrchestratorLog -Message 'Report mail queue dispatcher: none, no Active live server; queued report emails wait.' -Level WARN }
        $script:ReportMailDispatcher = $dispatcher
        $script:ReportMailDispatcherFallback = $fallback
    }
    if ($dispatcher -ne $local) { return }
    $mailQueue = Invoke-SmartM365DeferredMail
    if ($mailQueue) { Write-OrchestratorLog -Message ('Report mail queue: ' + ($mailQueue | ConvertTo-Json -Compress)) }
}

function Get-OrchestratorInactiveServers {
    if (-not $script:Settings.PSObject.Properties['ServerStates']) { return @() }
    $states = $script:Settings.ServerStates
    if ($states -isnot [hashtable]) { return @() }
    return @($states.Keys | Where-Object { [string]$states[$_] -ne 'Active' } | Sort-Object)
}

function Update-OrchestratorElectionPlan {
    param([switch]$ForceRefresh)

    if (-not $script:Settings.DistributedSchedulingEnabled) { return }
    $electedJobs = @($script:Manifest.OrderedJobs | Where-Object { $_.Enabled -and $_.AssignmentMode -eq 'Elected' })
    if ($electedJobs.Count -eq 0) { $script:ElectionPlan = $null; return }

    $nowUtc = [datetime]::UtcNow
    $sharedPlan = Read-SharedElectionPlan
    $rebalanceRequest = Read-SharedElectionRebalanceRequest
    $pendingRebalanceRequest = Test-OrchestratorElectionRebalanceRequestPending -Request $rebalanceRequest -Plan $sharedPlan
    if (-not $ForceRefresh -and -not $script:ElectionRebalanceRequested -and -not $pendingRebalanceRequest -and $null -ne $sharedPlan) {
        try {
            if ($nowUtc -lt ([datetime]$sharedPlan.GeneratedAtUtc).ToUniversalTime().AddSeconds($script:Settings.ElectionPlanRefreshSeconds)) {
                $script:ElectionPlan = $sharedPlan
                return
            }
        }
        catch {
            $sharedPlan = $null
        }
    }

    $lockStream = $null
    try {
        $lockStream = [System.IO.File]::Open($script:Settings.ElectionPlanLockPath, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        $sharedPlan = Read-SharedElectionPlan
        if ((Test-Path -LiteralPath 'variable:script:SharedElectionPlanReadFailed') -and $script:SharedElectionPlanReadFailed) {
            # Never replan from a plan we could not read: a newer one may exist. Keep the last
            # known plan (or fail closed without one) and try again at the next tick.
            $script:ElectionPlan = $sharedPlan
            return
        }
        $rebalanceRequest = Read-SharedElectionRebalanceRequest
        $pendingRebalanceRequest = Test-OrchestratorElectionRebalanceRequestPending -Request $rebalanceRequest -Plan $sharedPlan
        $capabilities = @(Get-LiveOrchestratorServerCapabilities)
        if ($capabilities.Count -eq 0) { throw 'No live server has a valid capability document and heartbeat.' }
        $weights = @{}
        $jobPolicies = @{}
        foreach ($serverCapability in $capabilities) {
            $serverName = ([string]$serverCapability.ServerName).ToUpperInvariant()
            $weight = 1.0
            if ($serverCapability.PSObject.Properties['ElectionWeight'] -and [double]$serverCapability.ElectionWeight -gt 0) { $weight = [double]$serverCapability.ElectionWeight }
            $weights[$serverName] = $weight
            if ($serverCapability.PSObject.Properties['ServerJobPolicy'] -and $null -ne $serverCapability.ServerJobPolicy) {
                $jobPolicies[$serverName] = $serverCapability.ServerJobPolicy
            }
            elseif ($script:Settings.ServerJobPolicies.ContainsKey($serverName)) {
                $jobPolicies[$serverName] = $script:Settings.ServerJobPolicies[$serverName]
            }
        }

        $inactiveServers = @(Get-OrchestratorInactiveServers)
        $preserveOwners = -not $script:ElectionRebalanceRequested -and -not $pendingRebalanceRequest -and
            (Test-SmartM365OrchestratorCanPreserveOwners -PreviousPlan $sharedPlan -ServerCapabilities $capabilities -InactiveServers $inactiveServers)
        $plan = Get-SmartM365OrchestratorElectionPlan -Jobs $script:Manifest.OrderedJobs -ServerCapabilities $capabilities -ServerWeights $weights -ServerJobPolicies $jobPolicies -DurationMinutesByJob (Get-OrchestratorDurationMedians) -PreviousPlan $sharedPlan -PreservePreviousOwners:$preserveOwners -InactiveServers $inactiveServers -NowUtc $nowUtc
        $assignmentsChanged = -not (Test-OrchestratorElectionPlanAssignmentsEqual -Left $sharedPlan -Right $plan)
        $rebalanceRequestedBy = '<unknown>'
        if ($null -ne $rebalanceRequest) {
            $plan | Add-Member -NotePropertyName AppliedRebalanceRequestId -NotePropertyValue ([string]$rebalanceRequest.RequestId) -Force
            $appliedAtUtc = if ($pendingRebalanceRequest) { $nowUtc.ToString('o') } elseif ($null -ne $sharedPlan -and $sharedPlan.PSObject.Properties['AppliedRebalanceAtUtc']) { [string]$sharedPlan.AppliedRebalanceAtUtc } else { $nowUtc.ToString('o') }
            $plan | Add-Member -NotePropertyName AppliedRebalanceAtUtc -NotePropertyValue $appliedAtUtc -Force
            if ($rebalanceRequest.PSObject.Properties['RequestedBy'] -and -not [string]::IsNullOrWhiteSpace([string]$rebalanceRequest.RequestedBy)) {
                $rebalanceRequestedBy = [string]$rebalanceRequest.RequestedBy
                $plan | Add-Member -NotePropertyName RebalanceRequestedBy -NotePropertyValue $rebalanceRequestedBy -Force
            }
        }
        if (-not $assignmentsChanged -and -not $pendingRebalanceRequest -and -not $script:ElectionRebalanceRequested -and $null -ne $sharedPlan -and $sharedPlan.PSObject.Properties['PlanId'] -and -not [string]::IsNullOrWhiteSpace([string]$sharedPlan.PlanId)) {
            $plan.PlanId = [string]$sharedPlan.PlanId
        }

        Write-FileAtomically -Path $script:Settings.ElectionPlanPath -Content ($plan | ConvertTo-Json -Depth 10)
        $script:ElectionPlan = $plan
        $script:LastElectionPlanRefreshUtc = $nowUtc
        $script:ElectionRebalanceRequested = $false

        if ($pendingRebalanceRequest) {
            Write-OrchestratorLog -Message ("Election rebalance request {0} from {1} was applied; assignmentsChanged={2}; planId={3}." -f [string]$rebalanceRequest.RequestId, $rebalanceRequestedBy, $assignmentsChanged, $plan.PlanId)
        }

        if ($assignmentsChanged) {
            $ownerSummary = @(
                foreach ($serverLoad in @($plan.ServerLoads | Sort-Object ServerName)) {
                    $serverName = [string]$serverLoad.ServerName
                    $assignmentCount = @($plan.Assignments | Where-Object { [string]$_.OwnerServer -eq $serverName }).Count
                    "{0}:{1} jobs/{2:N1} min-day" -f $serverName, $assignmentCount, [double]$serverLoad.LoadMinutesPerDay
                }
            ) -join '; '
            Write-OrchestratorLog -Message ("Election plan {0} changed from {1} live capable servers; assignments={2}; unassignedGroups={3}; owners={4}." -f $plan.PlanId, $capabilities.Count, @($plan.Assignments).Count, @($plan.UnassignedGroups).Count, $ownerSummary)
            foreach ($group in @($plan.UnassignedGroups)) {
                Write-OrchestratorLog -Message ("Election left group {0} unassigned: {1}" -f $group.GroupKey, $group.Reason) -Level ERROR
            }
            Write-ServerAllowlistSummary
        }
    }
    catch [System.IO.IOException] {
        $script:ElectionPlan = Read-SharedElectionPlan
        try {
            if ((Test-Path -LiteralPath $script:Settings.ElectionPlanLockPath -PathType Leaf) -and
                ([datetime]::UtcNow - (Get-Item -LiteralPath $script:Settings.ElectionPlanLockPath).LastWriteTimeUtc).TotalMinutes -gt 5) {
                Remove-Item -LiteralPath $script:Settings.ElectionPlanLockPath -Force -ErrorAction Stop
                Write-OrchestratorLog -Message 'Removed a stale election planner lock older than five minutes.' -Level WARN
            }
        }
        catch {
            Write-OrchestratorRuntimeUpdateWarning -Key ("plan-lock:{0}" -f $_.Exception.Message) -Message ("Stale election planner lock could not be recovered: {0}" -f $_.Exception.Message)
        }
    }
    catch {
        $script:ElectionPlan = Read-SharedElectionPlan
        Write-OrchestratorLog -Message ("Election plan refresh failed; elected jobs fail closed if no previous plan is readable: {0}" -f $_.Exception.Message) -Level ERROR
    }
    finally {
        if ($null -ne $lockStream) {
            $lockStream.Dispose()
            Remove-Item -LiteralPath $script:Settings.ElectionPlanLockPath -Force -ErrorAction SilentlyContinue
        }
    }
}
function Write-ServerAllowlistSummary {
    if (-not (Test-OrchestratorLocalServerActive)) {
        # A chosen state, not a fault: INFO, once per instance and again only after the server was Active (1.5.77).
        if (-not $script:InactiveSummaryLogged) {
            Write-OrchestratorLog -Message ("Server inactive: no job will be launched on {0} (cluster ServerStates). Heartbeat, peer monitoring, maintenance, disk space guard, its own mails and mirror copy keep running, but it never sends the shared report mail queue; set the server Active in the Orchestrator GUI to give it jobs." -f $env:COMPUTERNAME)
            $script:InactiveSummaryLogged = $true
        }
        return
    }
    $script:InactiveSummaryLogged = $false
    $blocked = @($script:Manifest.OrderedJobs | Where-Object { -not (Test-JobAllowedOnServer -Job $_) } | ForEach-Object { $_.Name })
    if ($blocked.Count -gt 0) {
        Write-OrchestratorLog -Message ("Jobs not owned by this server under the active assignment policy ({0}): {1}" -f $env:COMPUTERNAME, ($blocked -join ', '))
    }
}

function Get-OrchestratorPeerOccurrenceClaimState {
    # Read-only view of the shared claim of an occurrence owned by another server:
    # Terminal (peer finished it), Active (peer runs it within SafeUntilUtc) or None.
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][datetime]$Occurrence,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $none = [pscustomobject]@{ State = 'None'; Claim = $null }
    $record = $null
    try { $record = Get-SmartM365OrchestratorOccurrenceClaim -ClaimsRootPath $script:Settings.ElectionClaimsPath -JobName $JobName -Occurrence $Occurrence }
    catch { return $none }
    if ($null -eq $record -or $null -eq $record.Claim) { return $none }
    $claim = $record.Claim
    if (-not $claim.PSObject.Properties['OwnerServer'] -or [string]$claim.OwnerServer -ieq $env:COMPUTERNAME) { return $none }

    if ([string]$claim.Status -in @('Success', 'CompletedWithWarnings', 'Failed', 'TimedOut', 'Interrupted', 'Cancelled')) {
        return [pscustomobject]@{ State = 'Terminal'; Claim = $claim }
    }
    $safeUntilUtc = if ($claim.PSObject.Properties['SafeUntilUtc']) { ConvertTo-OrchestratorUtcTime -Value $claim.SafeUntilUtc } else { $null }
    if ($null -ne $safeUntilUtc -and ([datetimeoffset]$Now).ToUniversalTime() -le $safeUntilUtc) {
        return [pscustomobject]@{ State = 'Active'; Claim = $claim }
    }
    return $none
}

function Set-OccurrenceHandledByPeer {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][datetime]$Occurrence,
        [Parameter(Mandatory = $true)]$Claim
    )

    $claimStatus = [string]$Claim.Status
    if ($claimStatus -notin @('Success', 'CompletedWithWarnings', 'Failed', 'TimedOut', 'Interrupted', 'Cancelled')) {
        throw "Claim status '$claimStatus' is not terminal."
    }
    $claimEnd = Get-Date
    if ($Claim.PSObject.Properties['UpdatedAtUtc']) {
        $parsedEnd = [datetime]::MinValue
        if ([datetime]::TryParse([string]$Claim.UpdatedAtUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsedEnd)) {
            $claimEnd = $parsedEnd.ToLocalTime()
        }
    }

    $state = Get-JobState -JobName $JobName
    $state.LastScheduledOccurrence = ConvertTo-StateTime -Value $Occurrence
    $state.LastRunStart = $null
    $state.LastRunEnd = ConvertTo-StateTime -Value $claimEnd
    $state.LastStatus = $claimStatus
    $state.LastExitCode = $null
    $state.RetryCount = if ($Claim.PSObject.Properties['Attempt']) { [int]$Claim.Attempt } else { 0 }
    $state.Running = $null
    $state.PendingRetry = $null
    Save-OrchestratorState

    $claimOwner = if ($Claim.PSObject.Properties['OwnerServer']) { [string]$Claim.OwnerServer } else { 'another server' }
    Write-OrchestratorLog -Message ("Job {0}: occurrence {1} synchronized from terminal shared claim owned by {2} with status {3}; no duplicate local launch is needed." -f $JobName, $Occurrence.ToString('yyyy-MM-dd HH:mm'), $claimOwner, $claimStatus)
}

function Set-OccurrenceSkipped {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][datetime]$Occurrence,
        [Parameter(Mandatory = $true)][string]$Reason
    )

    $state = Get-JobState -JobName $JobName
    $state.LastScheduledOccurrence = ConvertTo-StateTime -Value $Occurrence
    $state.LastStatus = 'Skipped'
    Save-OrchestratorState

    Add-JobRunCsvRow -JobName $JobName -ScheduledTime $Occurrence -StartTime $null -EndTime $null -DurationSec $null -ExitCode $null -Status 'Skipped' -RetryCount 0 -LogPath ''
    Write-OrchestratorLog -Message ("Job {0}: occurrence {1} skipped ({2})." -f $JobName, $Occurrence.ToString('yyyy-MM-dd HH:mm'), $Reason) -Level WARN
}

function Set-OccurrenceBlocked {
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][datetime]$Occurrence,
        [Parameter(Mandatory = $true)][ValidateSet('BlockedDependencyFailed', 'BlockedDependencyTimeout')][string]$Status,
        [Parameter(Mandatory = $true)][string]$Reason
    )

    $state = Get-JobState -JobName $JobName
    $handled = ConvertFrom-StateTime -Text ([string]$state.LastScheduledOccurrence)
    if ($null -eq $handled -or $Occurrence -gt $handled) { $state.LastScheduledOccurrence = ConvertTo-StateTime -Value $Occurrence }
    $state.LastStatus = $Status
    $state.PendingRetry = $null
    Save-OrchestratorState

    Add-JobRunCsvRow -JobName $JobName -ScheduledTime $Occurrence -StartTime $null -EndTime (Get-Date) -DurationSec 0 -ExitCode $null -Status $Status -RetryCount 0 -LogPath ''
    Write-OrchestratorLog -Message ("Job {0}: occurrence {1} blocked with status {2} ({3})." -f $JobName, $Occurrence.ToString('yyyy-MM-dd HH:mm'), $Status, $Reason) -Level ERROR
}
function Initialize-NewJobStates {
    # New jobs (no state yet) start fast-forwarded: an occurrence from before the job
    # existed is not a missed occurrence.
    $now = Get-Date
    foreach ($job in $script:Manifest.OrderedJobs) {
        if ($script:State.Jobs.ContainsKey($job.Name)) { continue }
        $state = Get-JobState -JobName $job.Name
        $latest = Get-LatestPastOccurrence -Job $job -Now $now
        if ($null -ne $latest) { $state.LastScheduledOccurrence = ConvertTo-StateTime -Value $latest }
        Write-OrchestratorLog -Message ("Job {0}: initialized state (fast-forwarded to {1})." -f $job.Name, $(if ($null -ne $latest) { $latest.ToString('yyyy-MM-dd HH:mm') } else { 'no past occurrence' }))
    }
    # A renamed job without a run of its own keeps the last run of its former name (1.5.97).
    try {
        $renameTemplatePath = Join-Path -Path $PSScriptRoot -ChildPath 'Orchestrator-Jobs.json.template'
        if (Test-Path -LiteralPath $renameTemplatePath -PathType Leaf) {
            $renameTemplate = Read-SmartM365OrchestratorJson -Path $renameTemplatePath
            foreach ($line in @(Copy-SmartM365OrchestratorRenamedJobHistory -StateJobs $script:State.Jobs -Template $renameTemplate)) {
                Write-OrchestratorLog -Message ("Renamed job history carried over: {0}." -f $line)
            }
        }
    }
    catch { Write-OrchestratorLog -Message ("Renamed job history could not be carried over: {0}" -f $_.Exception.Message) -Level WARN }
    Save-OrchestratorState

}

function Update-OrchestratorMaintenance {
    param([switch]$Initialize, [datetime]$Now = (Get-Date))
    try {
        $control = if ($Initialize) {
            Initialize-SmartM365OrchestratorMaintenance -SharedDataFolderPath $script:Settings.SharedDataFolderPath
        } else { Get-SmartM365OrchestratorMaintenanceState -SharedDataFolderPath $script:Settings.SharedDataFolderPath }
        $cutoff = if ($control.Enabled) { $Now } elseif ($control.ResumeAfterUtc) { ([datetimeoffset]::Parse($control.ResumeAfterUtc)).LocalDateTime } else { $null }
        $changed = $false
        if ($null -ne $cutoff) {
            foreach ($job in $script:Manifest.OrderedJobs) {
                $state = Get-JobState -JobName $job.Name
                $latest = Get-LatestPastOccurrence -Job $job -Now $cutoff
                $handled = ConvertFrom-StateTime -Text ([string]$state.LastScheduledOccurrence)
                if ($null -ne $latest -and ($null -eq $handled -or $latest -gt $handled)) {
                    # Scheduling cursor only: never invent a successful execution or replace Running.
                    $state.LastScheduledOccurrence = ConvertTo-StateTime -Value $latest
                    $catchUpDetail = if ($control.CatchUpAll) { 'confirmed catch-up queue retained' } else { 'no catch-up' }
                    Write-OrchestratorLog -Message ("Job {0}: automatic occurrences through {1} suspended by maintenance revision {2}; {3}." -f $job.Name, $latest.ToString('yyyy-MM-dd HH:mm'), $control.Revision, $catchUpDetail)
                    $changed = $true
                }
                if (-not $control.Enabled -and $null -ne $state.PendingRetry -and
                    (-not $state.PendingRetry.ContainsKey('PipelineBatchId') -or -not $state.PendingRetry.PipelineBatchId)) {
                    $retryOccurrence = ConvertFrom-StateTime -Text ([string]$state.PendingRetry.ScheduledOccurrence)
                    if ($null -ne $retryOccurrence -and $retryOccurrence -le $cutoff) {
                        Write-OrchestratorLog -Message ("Job {0}: suspended automatic retry discarded on maintenance resume; original failure remains in run history." -f $job.Name)
                        $state.PendingRetry = $null; $changed = $true
                    }
                }
            }
        }
        if ($changed) { Save-OrchestratorState }
        if (-not $script:StatePersistenceHealthy) { throw 'Maintenance scheduling cursor could not be persisted.' }
        if (-not $script:MaintenanceHealthy -or $null -eq $script:MaintenanceControl -or $script:MaintenanceControl.Revision -ne $control.Revision) {
            Write-OrchestratorLog -Message ("Maintenance control applied: revision={0}; enabled={1}; catchUpAll={2}; reason={3}." -f $control.Revision, $control.Enabled, $control.CatchUpAll, $control.Reason)
        }
        $script:MaintenanceControl = $control
        $script:MaintenanceHealthy = $true; $script:MaintenanceError = ''
    }
    catch {
        $script:MaintenanceHealthy = $false; $script:MaintenanceError = $_.Exception.Message
        Write-OrchestratorRuntimeUpdateWarning -Key ('maintenance:' + $_.Exception.Message) -Message ("Maintenance control unavailable; new launches paused, existing jobs remain supervised: {0}" -f $_.Exception.Message) -Now $Now
    }
    if ($script:MaintenanceHealthy) {
        try {
            $notification=Invoke-SmartM365OrchestratorMaintenanceNotification -SharedDataFolderPath $script:Settings.SharedDataFolderPath -Initialize:$Initialize -Now $Now -SendAction {
                param($transition)
                $action=if($transition.Enabled){'enabled'}else{'disabled'}
                $summary=[ordered]@{Tenant=$Tenant;Revision=$transition.Revision;ChangedAtUtc=$transition.ChangedAtUtc;ChangedBy=$transition.ChangedBy;Server=$transition.ChangedFromServer;Reason=$transition.Reason}
                $body=New-SmartM365EmailBody -Title "Orchestrator maintenance $action" -Category 'SmartInventory maintenance' -Message 'Maintenance controls job launches; review Operations for the current launch policy.' -SummaryData $summary
                Send-OrchestratorMail -Subject "Orchestrator maintenance $action" -HtmlBody $body -MailPurpose Maintenance
            }
            if($notification.Sent -gt 0){Write-OrchestratorLog -Message ("Maintenance notification(s) sent: {0}." -f $notification.Sent)}
            elseif($notification.Status -eq 'RetryPending'){Write-OrchestratorLog -Message 'Maintenance notification is pending transport retry; maintenance control is unchanged.' -Level WARN}
        }
        catch { Write-OrchestratorLog -Message ("Maintenance notification failed; control is unchanged: {0}" -f $_.Exception.Message) -Level WARN }
    }
}

# ==========================================================
# Daily server acceptance (1.5.81)
# ==========================================================
function Get-OrchestratorAcceptanceScriptPath {
    return Join-Path -Path $script:SmartInventoryRoot -ChildPath 'Maintenance\SmartM365-OrchestratorServerAcceptance.ps1'
}

function Get-OrchestratorAcceptanceDailyOffsetMinutes {
    # Servers are staggered by 5 minutes in the order of ExpectedOrchestratorServers (sorted).
    $servers = @($script:Settings.ExpectedOrchestratorServers | ForEach-Object { ([string]$_).Trim().ToUpperInvariant() } | Where-Object { $_ } | Sort-Object -Unique)
    $index = [array]::IndexOf([string[]]$servers, ([string]$env:COMPUTERNAME).ToUpperInvariant())
    if ($index -lt 0) { return 0 }
    return ($index * 5) % 60
}

function Get-OrchestratorAcceptanceLastResultUtc {
    # GeneratedAtUtc of the published service account result; MinValue when absent or unreadable.
    $path = Join-Path -Path (Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath ([string]$env:COMPUTERNAME).ToUpperInvariant()) -ChildPath 'Orchestrator-Acceptance.json'
    try {
        $selected = Get-SmartM365JsonReadPath $path -Optional
        if ($selected) { $path = $selected }
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return [datetime]::MinValue }
        $document = Read-SmartM365OrchestratorJson $path
        $parsed = [datetimeoffset]::MinValue
        if ($document.PSObject.Properties['GeneratedAtUtc'] -and [datetimeoffset]::TryParse([string]$document.GeneratedAtUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsed)) { return $parsed.UtcDateTime }
    }
    catch { Write-OrchestratorLog -Message ("Daily server acceptance: published result not readable, a catch-up run is allowed: {0}" -f $_.Exception.Message) }
    return [datetime]::MinValue
}

function Test-OrchestratorAcceptanceDailyDue {
    <# 'Daily' once the local daily time (plus the server offset) is reached and no run started since;
       'CatchUp' at the first check after startup when the published result is older than 24 hours
       (and no run started in the last 6 hours); '' otherwise. #>
    param(
        [Parameter(Mandatory = $true)][datetime]$Now,
        [Parameter(Mandatory = $true)][string]$DailyTime,
        [int]$OffsetMinutes = 0,
        [datetime]$LastStartUtc = [datetime]::MinValue,
        [datetime]$LastResultUtc = [datetime]::MinValue,
        [switch]$StartupCheck
    )
    $time = [datetime]::ParseExact($DailyTime, 'HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    $scheduled = $Now.Date.AddHours($time.Hour).AddMinutes($time.Minute + $OffsetMinutes)
    $lastStartLocal = if ($LastStartUtc -eq [datetime]::MinValue) { [datetime]::MinValue } else { [datetime]::SpecifyKind($LastStartUtc, [DateTimeKind]::Utc).ToLocalTime() }
    if ($Now -ge $scheduled -and $lastStartLocal -lt $scheduled) { return 'Daily' }
    $nowUtc = $Now.ToUniversalTime()
    if ($StartupCheck -and ($LastResultUtc -eq [datetime]::MinValue -or ($nowUtc - $LastResultUtc).TotalHours -gt 24) -and
        ($LastStartUtc -eq [datetime]::MinValue -or ($nowUtc - $LastStartUtc).TotalHours -ge 6)) { return 'CatchUp' }
    return ''
}

function Get-OrchestratorAcceptanceDailyRecord {
    if ($script:State -is [hashtable] -and $script:State['AcceptanceDaily'] -is [System.Collections.IDictionary]) { return $script:State['AcceptanceDaily'] }
    return $null
}

function Update-OrchestratorAcceptanceDaily {
    # Runs the server acceptance test once a day on every resident, Active or Inactive, outside the
    # election and MaxConcurrency, under the account of the orchestrator (the result that validates).
    param([Parameter(Mandatory = $true)][datetime]$Now)

    if (-not $script:Settings.AcceptanceDailyEnabled) { return }
    $record = Get-OrchestratorAcceptanceDailyRecord
    $lastStartUtc = [datetime]::MinValue
    if ($null -ne $record -and $record['LastStartUtc']) { $lastStartUtc = ([datetimeoffset]::Parse([string]$record['LastStartUtc'], [Globalization.CultureInfo]::InvariantCulture)).UtcDateTime }

    if ($null -ne $record -and $record['Pid']) {
        $alive = $false
        try {
            $process = Get-Process -Id ([int]$record['Pid']) -ErrorAction Stop
            $expectedStart = ([datetimeoffset]::Parse([string]$record['ProcessStartUtc'], [Globalization.CultureInfo]::InvariantCulture)).UtcDateTime
            $alive = [math]::Abs(($process.StartTime.ToUniversalTime() - $expectedStart).TotalSeconds) -le 5
        }
        catch { $alive = $false }
        $elapsedMinutes = ($Now.ToUniversalTime() - $lastStartUtc).TotalMinutes
        if ($alive -and $elapsedMinutes -lt [int]$script:Settings.AcceptanceDailyTimeoutMinutes) { return }
        if ($alive) {
            Stop-ProcessTree -TargetPid ([int]$record['Pid'])
            Write-OrchestratorLog -Message ("Daily server acceptance stopped after {0} minutes (limit {1}); log: {2}" -f [math]::Round($elapsedMinutes), $script:Settings.AcceptanceDailyTimeoutMinutes, $record['LogPath']) -Level WARN
        }
        else {
            $exitCodePath = [string]$record['LogPath'] + '.exitcode'
            $exitText = if (Test-Path -LiteralPath $exitCodePath -PathType Leaf) { ([IO.File]::ReadAllText($exitCodePath)).Trim() } else { '' }
            $level = if ($exitText -eq '0') { 'INFO' } else { 'WARN' }
            $meaning = switch ($exitText) { '0' { 'PASS or WARN' } '1' { 'at least one FAIL' } '' { 'exit code unknown' } default { 'unexpected exit code' } }
            Write-OrchestratorLog -Message ("Daily server acceptance finished: exit code {0} ({1}); duration {2} min; log: {3}" -f $(if ($exitText) { $exitText } else { '?' }), $meaning, [math]::Round($elapsedMinutes, 1), $record['LogPath']) -Level $level
        }
        $script:State['AcceptanceDaily'] = @{ LastStartUtc = [string]$record['LastStartUtc']; LastLogPath = [string]$record['LogPath'] }
        Save-OrchestratorState
        return
    }

    $startupCheck = -not $script:AcceptanceDailyStartupChecked
    $script:AcceptanceDailyStartupChecked = $true
    $lastResultUtc = if ($startupCheck) { Get-OrchestratorAcceptanceLastResultUtc } else { [datetime]::MinValue }
    $reason = Test-OrchestratorAcceptanceDailyDue -Now $Now -DailyTime ([string]$script:Settings.AcceptanceDailyTime) -OffsetMinutes (Get-OrchestratorAcceptanceDailyOffsetMinutes) -LastStartUtc $lastStartUtc -LastResultUtc $lastResultUtc -StartupCheck:$startupCheck
    if (-not $reason) { return }

    $scriptPath = Get-OrchestratorAcceptanceScriptPath
    $startUtc = $Now.ToUniversalTime()
    if (-not (Test-Path -LiteralPath $scriptPath -PathType Leaf)) {
        Write-OrchestratorLog -Message ("Daily server acceptance not started: script not found: {0}" -f $scriptPath) -Level WARN
        $script:State['AcceptanceDaily'] = @{ LastStartUtc = $startUtc.ToString('o') }
        Save-OrchestratorState
        return
    }
    # Same code-integrity gate as job launches (Audit or Enforce, script and Core module).
    $authenticode = Invoke-OrchestratorAuthenticodeValidation -Job ([pscustomobject]@{ Name = 'Orchestrator-ServerAcceptance (daily)'; PowerShellEdition = 'PowerShell7' }) -ScriptFullPath $scriptPath
    if (-not $authenticode.Allowed) {
        Write-OrchestratorLog -Message ("Daily server acceptance not started: {0}" -f $authenticode.Summary) -Level ERROR
        $script:State['AcceptanceDaily'] = @{ LastStartUtc = $startUtc.ToString('o') }
        Save-OrchestratorState
        return
    }
    $logFolder = $script:Settings.JobLogFolderPath
    if (-not (Test-Path -LiteralPath $logFolder)) { New-Item -ItemType Directory -Path $logFolder -Force | Out-Null }
    $logPath = Join-Path -Path $logFolder -ChildPath ("Acceptance-{0}_{1}.log" -f $env:COMPUTERNAME, $Now.ToString('yyyyMMdd_HHmmss'))
    $enginePath = Get-PwshPath
    # The wrapper keeps the exit code in <log>.exitcode, so a recycled orchestrator still reports it.
    $command = "`$ErrorActionPreference = 'Continue'; " +
        "`$PSDefaultParameterValues['Out-File:Encoding'] = 'utf8'; " +
        "& '" + $enginePath.Replace("'", "''") + "' -NoProfile -ExecutionPolicy Bypass -File '" + $scriptPath.Replace("'", "''") + "' -Tenant '" + ([string]$Tenant).Replace("'", "''") + "' *>> '" + $logPath.Replace("'", "''") + "'; " +
        "`$code = if (`$null -ne `$LASTEXITCODE) { [int]`$LASTEXITCODE } else { 1 }; " +
        "[IO.File]::WriteAllText('" + ($logPath + '.exitcode').Replace("'", "''") + "', [string]`$code); exit `$code"
    $encodedCommand = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command))
    try {
        $process = Start-Process -FilePath $enginePath -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', $encodedCommand) -WindowStyle Hidden -PassThru
        $processStartUtc = $startUtc
        try { $processStartUtc = $process.StartTime.ToUniversalTime() } catch { Write-Verbose 'Acceptance process start time not readable.' }
        $script:State['AcceptanceDaily'] = @{ Pid = $process.Id; ProcessStartUtc = $processStartUtc.ToString('o'); LastStartUtc = $startUtc.ToString('o'); LogPath = $logPath }
        Write-OrchestratorLog -Message ("Daily server acceptance started ({0}): PID {1}, tenant {2}, limit {3} min; log: {4}" -f $(if ($reason -eq 'CatchUp') { 'catch-up, published result older than 24 h' } else { 'daily' }), $process.Id, $Tenant, $script:Settings.AcceptanceDailyTimeoutMinutes, $logPath)
    }
    catch {
        $script:State['AcceptanceDaily'] = @{ LastStartUtc = $startUtc.ToString('o') }
        Write-OrchestratorLog -Message ("Daily server acceptance could not start: {0}" -f $_.Exception.Message) -Level WARN
    }
    Save-OrchestratorState
}

function Get-OrchestratorDiskSpaceThresholds {
    # Local defaults are repaired here; the central cluster configuration is validated before use.
    $block = [math]::Min(49, [math]::Max(1, [int]$script:Settings.DiskSpaceBlockFreePercent))
    $resume = [math]::Min(50, [math]::Max($block + 1, [int]$script:Settings.DiskSpaceResumeFreePercent))
    $warning = [math]::Min(50, [math]::Max($resume, [int]$script:Settings.DiskSpaceWarningFreePercent))
    return [pscustomobject]@{ Block = $block; Resume = $resume; Warning = $warning }
}

function Update-OrchestratorDiskSpaceGuard {
    # Measures the DATA share every DiskSpaceCheckMinutes. Below the block threshold no new job is
    # launched on this server (scheduled, retry, Pipeline, -Force) until the resume threshold is
    # reached; running jobs, supervision, housekeeping and SharePoint uploads continue.
    param([Parameter(Mandatory = $true)][datetime]$Now)

    if (-not $script:Settings.DiskSpaceGuardEnabled) {
        if ($null -ne $script:DiskSpaceGuard) {
            Write-OrchestratorLog -Message 'Disk space guard disabled by configuration; launches no longer wait for disk space.' -Level WARN
            $script:DiskSpaceGuard = $null
            [void]$script:State.Remove('DiskSpaceGuard')
        }
        return
    }
    if ($null -ne $script:DiskSpaceGuard -and $script:LastDiskSpaceCheckAt -ne [datetime]::MinValue -and
        ($Now - $script:LastDiskSpaceCheckAt).TotalMinutes -lt [int]$script:Settings.DiskSpaceCheckMinutes) { return }
    $script:LastDiskSpaceCheckAt = $Now

    $previous = $script:DiskSpaceGuard
    # After a restart the persisted decision keeps an existing pause until the resume threshold.
    if ($null -eq $previous -and $script:State -is [hashtable] -and $script:State['DiskSpaceGuard'] -is [System.Collections.IDictionary]) { $previous = [pscustomobject]$script:State['DiskSpaceGuard'] }
    $thresholds = Get-OrchestratorDiskSpaceThresholds
    $measurement = Get-SmartM365OrchestratorVolumeFreeSpace -Path ([string]$script:Settings.DiskSpaceDataPath) -TimeoutSeconds ([int]$script:Settings.DiskSpaceCheckTimeoutSeconds)
    $decision = Get-SmartM365OrchestratorDiskSpaceDecision -Measurement $measurement -PreviousState $previous -BlockFreePercent $thresholds.Block -ResumeFreePercent $thresholds.Resume -WarningFreePercent $thresholds.Warning -NowUtc $Now.ToUniversalTime()
    $script:DiskSpaceGuard = $decision
    $script:State['DiskSpaceGuard'] = @{
        State = [string]$decision.State; Blocked = [bool]$decision.Blocked; SinceUtc = [string]$decision.SinceUtc
        FreePercent = $decision.FreePercent; FreeGB = $decision.FreeGB; TotalGB = $decision.TotalGB; MeasuredAtUtc = [string]$decision.MeasuredAtUtc
        UnknownSinceUtc = [string]$decision.UnknownSinceUtc
    }

    $previousState = if ($null -ne $previous -and $previous.PSObject.Properties['State']) { [string]$previous.State } else { '' }
    $wasBlocked = $null -ne $previous -and $previous.PSObject.Properties['Blocked'] -and [bool]$previous.Blocked
    if ($decision.State -ne $previousState) {
        if ($decision.Blocked -and -not $wasBlocked) {
            Write-OrchestratorLog -Message ("Disk space guard: new launches paused on {0}. {1}" -f $env:COMPUTERNAME, $decision.Detail) -Level ERROR
        }
        elseif ($wasBlocked -and -not $decision.Blocked) {
            Write-OrchestratorLog -Message ("Disk space guard: launches resumed on {0}. {1}" -f $env:COMPUTERNAME, $decision.Detail)
        }
        else {
            $level = if ($decision.State -eq 'OK') { 'INFO' } else { 'WARN' }
            Write-OrchestratorLog -Message ("Disk space guard ({0}, path {1}): {2}" -f $decision.State, $decision.Path, $decision.Detail) -Level $level
        }
    }
    elseif ($decision.State -eq 'Unknown' -or ($decision.Blocked -and [string]$decision.Error)) {
        Write-OrchestratorRuntimeUpdateWarning -Key ('disk-space:' + [string]$decision.Error) -Message ("Disk space guard: {0}" -f $decision.Detail) -Now $Now
    }
    try { Send-OrchestratorDiskSpaceAlert -Now $Now -Resumed:($wasBlocked -and -not $decision.Blocked) }
    catch { Write-OrchestratorLog -Message ("Disk space alert failed; the guard itself is unchanged: {0}" -f $_.Exception.Message) -Level WARN }
}

function Send-OrchestratorDiskSpaceAlert {
    # One mail per transition for the whole cluster: every server measures the same DATA share, so
    # the last alert sent is shared in Orchestrator-DiskSpaceAlert.json under a lock. Pause alerts
    # repeat every DiskSpaceAlertRepeatHours; the resume mail comes from a server that resumed.
    param([Parameter(Mandatory = $true)][datetime]$Now, [switch]$Resumed)

    $guard = $script:DiskSpaceGuard
    if ($null -eq $guard) { return }
    $nowUtc = $Now.ToUniversalTime()
    $wanted = switch ([string]$guard.State) {
        'Low' { 'Low' }
        'Warning' { 'Warning' }
        'Unknown' {
            $since = ConvertTo-OrchestratorUtcTime -Value ([string]$guard.UnknownSinceUtc)
            if ($null -ne $since -and ([datetimeoffset]$nowUtc - $since).TotalMinutes -ge 30) { 'Unknown' } else { '' }
        }
        default { 'OK' }
    }
    if (-not $Resumed -and $wanted -eq '') { return }

    $alertPath = Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath 'Orchestrator-DiskSpaceAlert.json'
    $lockPath = Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath 'Orchestrator-DiskSpaceAlert.lock'
    $lock = Enter-OrchestratorSharePointMirrorLock -Path $lockPath -StaleMinutes 10
    if ($null -eq $lock) { return }
    try {
        $last = $null
        try {
            $selected = Get-SmartM365JsonReadPath $alertPath -Optional
            if ($selected) { $last = (Read-SmartM365JsonDocument -Path $selected).Document }
        }
        catch { Write-OrchestratorRuntimeUpdateWarning -Key ('disk-space-alert-read:' + $_.Exception.Message) -Message ("Disk space alert state unreadable; it restarts empty: {0}" -f $_.Exception.Message) -Now $Now }
        $lastKind = if ($null -ne $last -and $last.PSObject.Properties['Kind']) { [string]$last.Kind } else { '' }
        $lastSent = if ($null -ne $last -and $last.PSObject.Properties['SentAtUtc']) { ConvertTo-OrchestratorUtcTime -Value ([string]$last.SentAtUtc) } else { $null }

        $send = ''
        $record = ''
        if ($Resumed -and $lastKind -eq 'Low') { $send = 'Resumed'; $record = if ($wanted -in @('Warning', 'Unknown')) { $wanted } else { 'OK' } }
        elseif ($wanted -eq 'Low') {
            $repeatDue = $null -eq $lastSent -or ([datetimeoffset]$nowUtc - $lastSent).TotalHours -ge [int]$script:Settings.DiskSpaceAlertRepeatHours
            if ($lastKind -ne 'Low' -or $repeatDue) { $send = 'Low'; $record = 'Low' }
        }
        elseif ($wanted -eq 'Warning' -and $lastKind -notin @('Warning', 'Low')) { $send = 'Warning'; $record = 'Warning' }
        elseif ($wanted -eq 'Unknown' -and $lastKind -notin @('Unknown', 'Low')) { $send = 'Unknown'; $record = 'Unknown' }
        elseif ($wanted -eq 'OK' -and $lastKind -in @('Warning', 'Unknown')) {
            # Re-arm silently, with a margin so that servers measuring around the warning level do not alternate mails.
            if ($null -ne $guard.FreePercent -and [double]$guard.FreePercent -ge ([double]$guard.WarningFreePercent + 2)) { $record = 'OK' }
        }
        if (-not $send -and -not $record) { return }

        $sent = $true
        if ($send) {
            $title = switch ($send) {
                'Low' { 'DATA disk space low: new launches paused' }
                'Resumed' { 'DATA disk space recovered: launches resumed' }
                'Warning' { 'DATA disk space warning' }
                default { 'DATA disk space unknown' }
            }
            $message = switch ($send) {
                'Low' { 'New inventory launches (scheduled, retries, Pipeline requests, -Force) are paused on every server that sees this level. Running jobs continue. Free space on the DATA share to resume.' }
                'Resumed' { 'Free space on the DATA share reached the resume threshold; scheduled launches and queued requests resume.' }
                'Warning' { 'Free space on the DATA share is below the warning level. Launches continue but will pause at the block threshold.' }
                default { 'The free space of the DATA share could not be measured for 30 minutes. Launches continue; check the share and the file server.' }
            }
            $summary = [ordered]@{
                Tenant = $Tenant; Server = $env:COMPUTERNAME; State = [string]$guard.State
                FreePercent = $guard.FreePercent; FreeGB = $guard.FreeGB; TotalGB = $guard.TotalGB
                Thresholds = ('pause below {0} %, resume at {1} %, warning below {2} %' -f $guard.BlockFreePercent, $guard.ResumeFreePercent, $guard.WarningFreePercent)
                Detail = [string]$guard.Detail
            }
            $body = New-SmartM365EmailBody -Title $title -Category 'SmartInventory disk space' -Message $message -SummaryData $summary
            $sent = [bool](Send-OrchestratorMail -Subject ("[SmartM365 Orchestrator][$Tenant] $title") -HtmlBody $body -IsError:($send -in @('Low', 'Unknown')))
            if (-not $sent) { Write-OrchestratorLog -Message ("Disk space alert '{0}' not sent; it is retried at the next check." -f $send) -Level WARN; return }
            Write-OrchestratorLog -Message ("Disk space alert sent: {0}." -f $send)
        }
        $document = [ordered]@{ Kind = $record; SentAtUtc = if ($send) { $nowUtc.ToString('o') } elseif ($null -ne $lastSent) { $lastSent.UtcDateTime.ToString('o') } else { '' }; Server = $env:COMPUTERNAME; LastMail = if ($send) { $send } else { '' } }
        try { Write-FileAtomically -Path $alertPath -Content ($document | ConvertTo-Json -Depth 3) }
        catch { Write-OrchestratorLog -Message ("Disk space alert state could not be saved; another server may repeat the mail: {0}" -f $_.Exception.Message) -Level WARN }
    }
    finally { Exit-OrchestratorSharePointMirrorLock -LockStream $lock -Path $lockPath }
}

function Invoke-MissedRunCatchUp {
    # Startup only: apply MissedRunPolicy=Skip by fast-forwarding past occurrences.
    # RunOnce jobs keep their due occurrence and are caught up by the launch phase.
    if (-not $script:MaintenanceHealthy -or $script:MaintenanceControl.Enabled) { return }
    $now = Get-Date
    foreach ($job in $script:Manifest.OrderedJobs) {
        if (-not $job.Enabled) { continue }
        if (-not (Test-JobAllowedOnServer -Job $job)) { continue }
        if ($job.Schedule.MissedRunPolicy -ne 'Skip') { continue }
        $state = Get-JobState -JobName $job.Name
        if ($script:RunningJobs.ContainsKey($job.Name)) { continue }
        $lastOccurrence = ConvertFrom-StateTime -Text ([string]$state.LastScheduledOccurrence)
        $due = Get-DueOccurrence -Job $job -LastOccurrence $lastOccurrence -Now $now
        if ($null -ne $due) {
            Set-OccurrenceSkipped -JobName $job.Name -Occurrence $due -Reason 'missed occurrence, MissedRunPolicy=Skip'
        }
    }
}

function Test-OrchestratorLocalConcurrencyBlocked {
    # Cross-job overlap guard. Jobs sharing a ConcurrencyKey are serialized,
    # including jobs launched earlier in the same scheduler tick. A scheduled wait is
    # logged once per occurrence because dependencies are not evaluated meanwhile.
    param(
        [Parameter(Mandatory = $true)]$Job,
        [Parameter(Mandatory = $true)][datetime]$Occurrence,
        [string[]]$LaunchedThisTick = @(),
        [switch]$IsForced,
        [Parameter(Mandatory = $true)][datetime]$Now
    )

    $name = [string]$Job.Name
    $blockingConcurrencyJobs = @(
        foreach ($runningName in $script:RunningJobs.Keys) {
            if ($runningName -eq $name -or -not $script:Manifest.JobsByName.ContainsKey($runningName)) { continue }
            $runningJob = $script:Manifest.JobsByName[$runningName]
            if ($runningJob.ConcurrencyKey -eq $Job.ConcurrencyKey) { $runningName }
        }
        foreach ($launchedName in $LaunchedThisTick) {
            if ($launchedName -eq $name -or -not $script:Manifest.JobsByName.ContainsKey($launchedName)) { continue }
            $launchedJob = $script:Manifest.JobsByName[$launchedName]
            if ($launchedJob.ConcurrencyKey -eq $Job.ConcurrencyKey) { $launchedName }
        }
    ) | Sort-Object -Unique
    if ($blockingConcurrencyJobs.Count -eq 0) { return $false }

    if ($IsForced) {
        Write-OrchestratorRuntimeUpdateWarning -Key ("concurrency:{0}:{1}" -f $name, ($blockingConcurrencyJobs -join ',')) -Message ("Job {0}: forced launch deferred because ConcurrencyKey '{1}' is already held by {2}." -f $name, $Job.ConcurrencyKey, ($blockingConcurrencyJobs -join ', ')) -Now $Now
    }
    else {
        Write-OrchestratorRuntimeUpdateWarning -Level INFO -Key ("concurrency-local:{0}:{1}" -f $name, $Occurrence.ToUniversalTime().ToString('o')) -Message ("Job {0}: occurrence {1} waits because ConcurrencyKey '{2}' is held by {3} on this server; its dependencies are evaluated once the key is released." -f $name, $Occurrence.ToString('yyyy-MM-dd HH:mm'), $Job.ConcurrencyKey, ($blockingConcurrencyJobs -join ', ')) -Now $Now
    }
    return $true
}

function Get-OrchestratorRetryOfferPath {
    param([Parameter(Mandatory = $true)][string]$JobName)
    return Join-Path -Path (Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath 'RetryOffers') -ChildPath (($JobName -replace '[^A-Za-z0-9._-]', '_') + '.json')
}

function Write-OrchestratorRetryOffer {
    # Advisory only: the shared occurrence claim (RetryScheduled, compare-and-swap on takeover)
    # decides who runs the retry.
    param(
        [Parameter(Mandatory = $true)][string]$JobName,
        [Parameter(Mandatory = $true)][hashtable]$PendingRetry,
        [Parameter(Mandatory = $true)][string]$ClaimPath
    )
    $offer = [ordered]@{
        SchemaVersion = 1; OfferId = [guid]::NewGuid().ToString('N'); JobName = $JobName; FailedServer = $env:COMPUTERNAME.ToUpperInvariant()
        OccurrenceUtc = (ConvertFrom-StateTime -Text ([string]$PendingRetry.ScheduledOccurrence)).ToUniversalTime().ToString('o')
        Attempt = [int]$PendingRetry.Attempt; NotBeforeUtc = (ConvertFrom-StateTime -Text ([string]$PendingRetry.NotBefore)).ToUniversalTime().ToString('o')
        ClaimPath = $ClaimPath; PipelineBatchId = [string]$PendingRetry.PipelineBatchId; PipelineStatusPath = [string]$PendingRetry.PipelineStatusPath
        CreatedAtUtc = [datetime]::UtcNow.ToString('o'); Recovery = $PendingRetry.ContainsKey('Recovery') -and [bool]$PendingRetry.Recovery
    }
    $path = Get-OrchestratorRetryOfferPath -JobName $JobName
    [void](New-Item -ItemType Directory -Path (Split-Path -Path $path -Parent) -Force -ErrorAction Stop)
    $null = Write-SmartM365JsonBytesAtomically -Path $path -Bytes ([Text.UTF8Encoding]::new($false).GetBytes(($offer | ConvertTo-Json -Depth 4))) -Validate { param($document) if (-not $document.PSObject.Properties['OfferId']) { throw 'OfferId missing.' } }
    return [string]$offer.OfferId
}

function Get-OrchestratorRetryOffers {
    $folder = Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath 'RetryOffers'
    if (-not (Test-Path -LiteralPath $folder -PathType Container)) { return @() }
    $offers = [System.Collections.Generic.List[object]]::new()
    $paths = @(Get-ChildItem -LiteralPath $folder -File -ErrorAction Stop | Where-Object { $_.Name -match '\.json(?:\.txt)?$' } | ForEach-Object { (Get-SmartM365JsonNames $_.FullName).Legacy } | Sort-Object -Unique)
    foreach ($path in $paths) {
        try {
            $document = (Read-SmartM365JsonDocument $path).Document
            if ($document.PSObject.Properties['OfferId'] -and $document.PSObject.Properties['JobName']) { $offers.Add($document) }
        }
        catch { Write-OrchestratorRuntimeUpdateWarning -Key ("retry-offer-read:{0}" -f $path) -Message ("Retry offer {0} could not be read; ignored: {1}" -f $path, $_.Exception.Message) -Now (Get-Date) }
    }
    return @($offers)
}

function Remove-OrchestratorRetryOffer {
    # Removes the offer only while it is still the expected one (a newer offer for the job stays).
    param([Parameter(Mandatory = $true)][string]$JobName, [string]$OfferId = '')
    $path = Get-OrchestratorRetryOfferPath -JobName $JobName
    if (-not (Get-SmartM365JsonReadPath -Path $path -Optional)) { return }
    if (-not [string]::IsNullOrWhiteSpace($OfferId)) {
        $current = $null
        try { $current = (Read-SmartM365JsonDocument $path).Document } catch { $current = $null }
        if ($null -ne $current -and [string]$current.OfferId -ne $OfferId) { return }
    }
    $names = Get-SmartM365JsonNames $path
    foreach ($candidate in @($names.Preferred, $names.Legacy)) { Remove-Item -LiteralPath $candidate -Force -ErrorAction SilentlyContinue }
}

function Test-OrchestratorRetryHandoffEligible {
    # Same rules as the election for this server: ready capabilities and Graph roles, no
    # job-specific prerequisite block, and the server job policy.
    param([Parameter(Mandatory = $true)]$Job)
    $capabilities = $script:ServerCapabilities
    if ($null -eq $capabilities) { return $false }
    if ($capabilities.PSObject.Properties['BlockedJobs'] -and [string]$Job.Name -in @($capabilities.BlockedJobs | ForEach-Object { [string]$_ })) { return $false }
    $match = Test-SmartM365OrchestratorCapabilityMatch -ServerCapabilities $capabilities -RequiredCapabilities @($Job.RequiredCapabilities) -RequiredGraphAppRoles @($Job.RequiredGraphAppRoles)
    if (-not $match.Eligible) { return $false }
    $serverName = $env:COMPUTERNAME.ToUpperInvariant()
    $policy = if ($capabilities.PSObject.Properties['ServerJobPolicy'] -and $null -ne $capabilities.ServerJobPolicy) { $capabilities.ServerJobPolicy } elseif ($script:Settings.ServerJobPolicies.ContainsKey($serverName)) { $script:Settings.ServerJobPolicies[$serverName] } else { $null }
    if ($null -eq $policy) { return $true }
    $only = @(if ($policy -is [System.Collections.IDictionary]) { if ($policy.Contains('OnlyJobsRequiring')) { $policy['OnlyJobsRequiring'] } } elseif ($policy.PSObject.Properties['OnlyJobsRequiring']) { $policy.OnlyJobsRequiring })
    $only = @($only | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
    $jobCapabilities = @($Job.RequiredCapabilities | ForEach-Object { [string]$_ })
    return @($only | Where-Object { $_ -notin $jobCapabilities }).Count -eq 0
}

function Invoke-RetryHandoffAdoption {
    # A free, eligible server adopts a retry offered by the server where the job failed. The
    # adopted retry then goes through the normal launch gates; the claim takeover is atomic.
    param([Parameter(Mandatory = $true)][datetime]$Now)
    if (-not $script:Settings.DistributedSchedulingEnabled -or $null -eq $script:ElectionPlan) { return }
    # An Inactive server never adopts a retry: it stays offered to the active servers.
    if (-not (Test-OrchestratorLocalServerActive)) { return }
    $self = $env:COMPUTERNAME.ToUpperInvariant()
    foreach ($offer in @(Get-OrchestratorRetryOffers)) {
        $name = [string]$offer.JobName
        # ConvertFrom-Json may already return these values as DateTime.
        $occurrenceTime = ConvertTo-OrchestratorUtcTime -Value $offer.OccurrenceUtc
        $notBeforeTime = ConvertTo-OrchestratorUtcTime -Value $offer.NotBeforeUtc
        if ($null -eq $occurrenceTime -or $null -eq $notBeforeTime) { continue }
        $occurrenceUtc = $occurrenceTime.UtcDateTime
        # A maintenance resume may have discarded the scheduled retry on its original
        # owner. Do not re-adopt the same old offer on another server afterwards.
        $isPipelineRetry = -not [string]::IsNullOrWhiteSpace([string]$offer.PipelineBatchId)
        if (-not $isPipelineRetry -and $null -ne $script:MaintenanceControl -and
            $script:MaintenanceControl.PSObject.Properties['ResumeAfterUtc'] -and $script:MaintenanceControl.ResumeAfterUtc) {
            $resumeCutoff = ConvertTo-OrchestratorUtcTime -Value $script:MaintenanceControl.ResumeAfterUtc
            if ($null -eq $resumeCutoff) { continue }
            if ($occurrenceTime.UtcDateTime -le $resumeCutoff.UtcDateTime) { continue }
        }
        $claimRecord = $null
        try { $claimRecord = Get-SmartM365OrchestratorOccurrenceClaim -ClaimsRootPath $script:Settings.ElectionClaimsPath -JobName $name -Occurrence $occurrenceUtc }
        catch { continue }
        $stillOffered = $null -ne $claimRecord -and [string]$claimRecord.Claim.Status -eq 'RetryScheduled' -and [string]$claimRecord.Claim.OwnerServer -eq [string]$offer.FailedServer
        if (-not $stillOffered) {
            # Taken, finished or cancelled: any server cleans the stale offer.
            Remove-OrchestratorRetryOffer -JobName $name -OfferId ([string]$offer.OfferId)
            continue
        }
        if ([string]$offer.FailedServer -eq $self) { continue }
        if ($script:RunningJobs.Count -ge $script:Settings.MaxConcurrency) { return }
        if (-not $script:Manifest.JobsByName.ContainsKey($name)) { continue }
        $job = $script:Manifest.JobsByName[$name]
        if ([string]$job.AssignmentMode -ne 'Elected' -or -not (Test-JobSelected -JobName $name) -or $script:RunningJobs.ContainsKey($name)) { continue }
        $state = Get-JobState -JobName $name
        if ($null -ne $state.PendingRetry) { continue }
        $notBeforeUtc = $notBeforeTime.UtcDateTime
        if ($Now.ToUniversalTime() -lt $notBeforeUtc) { continue }
        if ($null -ne $script:MaintenanceControl -and $script:MaintenanceControl.Enabled -and -not $isPipelineRetry) { continue }
        if (-not (Test-OrchestratorRetryHandoffEligible -Job $job)) { continue }
        $state.PendingRetry = @{
            NotBefore = ConvertTo-StateTime -Value $notBeforeUtc
            Attempt = [int]$offer.Attempt
            ScheduledOccurrence = ConvertTo-StateTime -Value $occurrenceUtc
            PipelineBatchId = [string]$offer.PipelineBatchId
            PipelineStatusPath = [string]$offer.PipelineStatusPath
            Recovery = $offer.PSObject.Properties['Recovery'] -and [bool]$offer.Recovery
            HandoffFrom = [string]$offer.FailedServer
            HandoffOfferId = [string]$offer.OfferId
        }
        Save-OrchestratorState
        Write-OrchestratorLog -Message ("Job {0}: retry attempt {1} offered by {2} after its failure there is adopted by this server; the shared claim decides who runs it." -f $name, $offer.Attempt, $offer.FailedServer)
    }
}

function Invoke-LaunchPhase {
    param([Parameter(Mandatory = $true)][datetime]$Now)

    if (-not $script:MaintenanceHealthy) { return }
    $diskSpaceGuard = if (Test-Path -LiteralPath 'variable:script:DiskSpaceGuard') { $script:DiskSpaceGuard } else { $null }
    if (-not (Test-Path -LiteralPath 'variable:script:DiskSpaceDeferredForced') -or $null -eq $script:DiskSpaceDeferredForced) { $script:DiskSpaceDeferredForced = @{} }
    if ($null -ne $diskSpaceGuard -and [bool]$diskSpaceGuard.Blocked) {
        # Low DATA disk space: nothing new starts; forced runs stay queued and start once it recovers.
        foreach ($forcedName in @($script:ForcedPending)) {
            if ($script:DiskSpaceDeferredForced.ContainsKey($forcedName)) { continue }
            $script:DiskSpaceDeferredForced[$forcedName] = $true
            Write-OrchestratorLog -Message ("Job {0}: -Force deferred until DATA disk space recovers. {1}" -f $forcedName, $diskSpaceGuard.Detail) -Level WARN
        }
        return
    }
    $script:DiskSpaceDeferredForced.Clear()
    $limit = $script:Settings.MaxConcurrency
    $launchedThisTick = New-Object System.Collections.Generic.List[string]
    try { Invoke-RetryHandoffAdoption -Now $Now }
    catch { Write-OrchestratorRuntimeUpdateWarning -Key ("retry-handoff:{0}" -f $_.Exception.Message) -Message ("Retry offers of other servers could not be evaluated; local scheduling continues: {0}" -f $_.Exception.Message) -Now $Now }

    foreach ($job in $script:Manifest.OrderedJobs) {
        $name = $job.Name
        if (-not (Test-JobSelected -JobName $name)) { continue }
        $isForced = ($script:ForcedPending -contains $name)
        $isPipeline = $null -ne $script:PipelinePending -and $script:PipelinePending.ContainsKey($name)
        $pipelineInfo = if ($isPipeline) { $script:PipelinePending[$name] } else { $null }
        if (-not (Test-JobAllowedOnServer -Job $job -AllowManual:$isForced)) {
            if ($isForced) {
                $ownershipReason = if (-not (Test-OrchestratorLocalServerActive)) { 'this server is Inactive in the cluster configuration' } elseif ($job.AssignmentMode -eq 'Elected') { "elected owner is '$(Get-ElectedJobOwner -JobName $name)'" } elseif ($job.AssignmentMode -eq 'Manual') { "required capabilities not ready on this server: $((Get-ManualJobMissingCapabilities -Job $job) -join ', ')" } else { "effective allowlist is '$((Get-JobEffectiveAllowedServers -Job $job) -join ', ')'" }
                Write-OrchestratorLog -Message ("Job {0}: -Force refused on {1}; {2}." -f $name, $env:COMPUTERNAME, $ownershipReason) -Level WARN
                $script:ForcedPending = @($script:ForcedPending | Where-Object { $_ -ne $name })
            }
            continue
        }
        $state = Get-JobState -JobName $name
        $lastOccurrence = ConvertFrom-StateTime -Text ([string]$state.LastScheduledOccurrence)

        $isPipelineRetry = $null -ne $state.PendingRetry -and $state.PendingRetry.ContainsKey('PipelineBatchId') -and $state.PendingRetry.PipelineBatchId
        if ($isPipelineRetry) {
            try {
                if (Test-SmartM365OrchestratorPipelineCancellation -SharedDataFolderPath $script:Settings.SharedDataFolderPath -BatchId ([string]$state.PendingRetry.PipelineBatchId)) {
                    $state.PendingRetry = $null
                    Save-OrchestratorState
                    continue
                }
            }
            catch {
                Write-OrchestratorLog -Level ERROR -Message "Pipeline retry control unavailable; no launch: $($_.Exception.Message)"
                continue
            }
        }
        if ($script:MaintenanceControl.Enabled -and -not $isForced -and -not $isPipelineRetry -and -not $isPipeline) { continue }

        # Per-job overlap guard: a job still running at its next occurrence is not
        # relaunched; the new occurrence is marked Skipped.
        if ($script:RunningJobs.ContainsKey($name)) {
            if ($job.Enabled) {
                $due = Get-DueOccurrence -Job $job -LastOccurrence $lastOccurrence -Now $Now
                if ($null -ne $due) { Set-OccurrenceSkipped -JobName $name -Occurrence $due -Reason 'previous run still in progress (overlap guard)' }
            }
            if ($isForced) {
                Write-OrchestratorLog -Message ("Job {0}: -Force ignored because the job is already running." -f $name) -Level WARN
                $script:ForcedPending = @($script:ForcedPending | Where-Object { $_ -ne $name })
            }
            continue
        }

        $occurrence = $null
        $attempt = 0
        $reason = ''
        if ($isForced) {
            $isPipeline = $false
            $pipelineInfo = $null
            $occurrence = $Now
            $reason = 'forced'
        }
        elseif ($null -ne $state.PendingRetry -and (-not $script:MaintenanceControl.Enabled -or -not $isPipeline -or $isPipelineRetry)) {
            $isPipeline = $false
            $pipelineInfo = $null
            $notBefore = ConvertFrom-StateTime -Text ([string]$state.PendingRetry.NotBefore)
            # An offered retry first waits for another eligible server to take it.
            $handoffWait = $state.PendingRetry.ContainsKey('HandoffOffered') -and $state.PendingRetry.HandoffOffered -and $null -ne $notBefore -and $Now -lt $notBefore.AddSeconds($script:RetryHandoffGraceSeconds)
            if ($null -ne $notBefore -and $notBefore -le $Now -and -not $handoffWait) {
                $occurrence = ConvertFrom-StateTime -Text ([string]$state.PendingRetry.ScheduledOccurrence)
                if ($null -eq $occurrence) { $occurrence = $Now }
                $attempt = [int]$state.PendingRetry.Attempt
                $reason = 'retry'
                if ($state.PendingRetry.ContainsKey('PipelineBatchId') -and -not [string]::IsNullOrWhiteSpace([string]$state.PendingRetry.PipelineBatchId)) {
                    $isPipeline = $true
                    $pipelineInfo = @{
                        BatchId = [string]$state.PendingRetry.PipelineBatchId
                        Occurrence = $occurrence
                        CreatedAtUtc = $occurrence.ToUniversalTime()
                        StatusPath = if ($state.PendingRetry.ContainsKey('PipelineStatusPath')) { [string]$state.PendingRetry.PipelineStatusPath } else { '' }
                        Recovery = $state.PendingRetry.ContainsKey('Recovery') -and [bool]$state.PendingRetry.Recovery
                    }
                }
            }
            else { continue }
        }
        elseif ($isPipeline) {
            $occurrence = [datetime]$pipelineInfo.Occurrence
            $attempt = [int]$pipelineInfo.Attempt
            $reason = 'pipeline'
        }
        elseif ($job.Enabled) {
            $occurrence = Get-MaintenanceCatchUpOccurrence -Job $job -State $state -Control $script:MaintenanceControl
            if (-not $script:StatePersistenceHealthy) { break }
            if ($null -ne $occurrence) { $reason = 'maintenance-catch-up' }
            else {
                $occurrence = Get-DueOccurrence -Job $job -LastOccurrence $lastOccurrence -Now $Now
                $reason = 'due'
            }
        }
        if ($null -eq $occurrence) { continue }

        # Maintenance cursors were historically per server. Recover already
        # handled occurrences from peer state even after old claims expire.
        if ($reason -eq 'maintenance-catch-up' -and $job.AssignmentMode -eq 'Elected') {
            try {
                $coverage = Find-OrchestratorPeerMaintenanceCoverage -JobName $name -Revision ([long]$state.MaintenanceCatchUpRevision) -Occurrence $occurrence
            } catch {
                Write-OrchestratorRuntimeUpdateWarning -Key ("maintenance-peer-state:{0}" -f $name) -Message ("Job {0}: maintenance catch-up is paused because peer state cannot be checked: {1}" -f $name, $_.Exception.Message) -Now $Now
                continue
            }
            if ($null -ne $coverage) {
                Complete-MaintenanceCatchUpOccurrence -State $state -Occurrence $occurrence
                Save-OrchestratorState
                if (-not $script:StatePersistenceHealthy) { break }
                Write-OrchestratorLog -Message ("Job {0}: maintenance occurrence {1} already handled by {2} (revision {3}); local cursor advanced." -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm'), $coverage.Server, $coverage.Revision)
                continue
            }
        }

        # Skip only scheduled occurrences missed before this ownership interval.
        # RunOnce, retries, forced/Pipeline requests and explicit maintenance
        # catch-up retain their admission rules. Queueing under the same owner
        # must not turn a normally due occurrence into a missed one.
        if ($reason -eq 'due' -and $job.AssignmentMode -eq 'Elected' -and
            $job.Schedule.MissedRunPolicy -eq 'Skip' -and $script:ElectedOwnershipSince.ContainsKey($name) -and
            $occurrence -lt $script:ElectedOwnershipSince[$name]) {
            Set-OccurrenceSkipped -JobName $name -Occurrence $occurrence -Reason ("missed before ownership acquired at {0}; MissedRunPolicy=Skip" -f $script:ElectedOwnershipSince[$name].ToString('yyyy-MM-dd HH:mm:ss'))
            Clear-DependencyWaitLog -JobName $name
            if (-not $script:StatePersistenceHealthy) { break }
            continue
        }

        # RunOnce catch-up of an elected job: after an ownership or schedule change, the new owner
        # must not replay an occurrence that a newer or later-started cluster run already covered.
        if ($reason -eq 'due' -and $job.AssignmentMode -eq 'Elected') {
            $coverage = $null
            try { $coverage = Get-OrchestratorOccurrenceCoveredByLaterClaim -Job $job -ExpectedOccurrence $occurrence -Now $Now }
            catch { Write-OrchestratorRuntimeUpdateWarning -Key ("covered-later:{0}" -f $name) -Message ("Job {0}: shared claims could not be read to check whether occurrence {1} is already covered; it runs as scheduled: {2}" -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm'), $_.Exception.Message) -Now $Now }
            if ($null -ne $coverage) {
                Set-OccurrenceSkipped -JobName $name -Occurrence $occurrence -Reason ("covered by shared claim of occurrence {0} owned by {1} with status {2}, started {3}" -f $coverage.Occurrence.ToString('yyyy-MM-dd HH:mm'), $coverage.OwnerServer, $coverage.Status, $coverage.Started.ToString('yyyy-MM-dd HH:mm'))
                Clear-DependencyWaitLog -JobName $name
                continue
            }
        }

        if (Test-OrchestratorLocalConcurrencyBlocked -Job $job -Occurrence $occurrence -LaunchedThisTick $launchedThisTick.ToArray() -IsForced:$isForced -Now $Now) { continue }

        # Pipeline dependencies are shared across servers and must be evaluated from
        # the batch status files rather than from this server's scheduled-run state.
        if (-not $isForced -and $isPipeline) {
            $pipelineDeferred = $false
            $pipelineBlockedDependency = ''
            $pipelineBlockingDependencies = New-Object System.Collections.Generic.List[string]
            $batchJobNames = if ($script:PipelineBatchJobNames.ContainsKey([string]$pipelineInfo.BatchId)) { $script:PipelineBatchJobNames[[string]$pipelineInfo.BatchId] } else { $null }
            foreach ($dep in $job.DependsOn) {
                if ($null -ne $batchJobNames -and -not $batchJobNames.Contains([string]$dep)) {
                    $externalStatus = Get-OrchestratorExternalDependencyStatus -Job $job -DependencyName ([string]$dep) -Now $Now
                    if ($externalStatus -eq 'Ready') { continue }
                    if ($externalStatus -eq 'Failed') { $pipelineBlockedDependency = $dep; break }
                    $pipelineDeferred = $true
                    $pipelineBlockingDependencies.Add(("{0} (outside request)" -f $dep))
                    continue
                }
                $dependencyStatus = Get-OrchestratorPipelineDependencyStatus -BatchId ([string]$pipelineInfo.BatchId) -JobName $dep
                $dependencyJob = if ($script:Manifest.JobsByName.ContainsKey($dep)) { $script:Manifest.JobsByName[$dep] } else { $null }
                if ($dependencyStatus -in @('Success', 'CompletedWithWarnings')) { continue }
                if ($dependencyStatus -in @('Failed', 'TimedOut', 'Interrupted', 'Cancelled', 'BlockedDependencyFailed', 'BlockedDependencyTimeout', 'BlockedPrerequisite', 'Rejected', 'MissingStatus')) {
                    if ($null -eq $dependencyJob -or -not $dependencyJob.ContinueOnError) { $pipelineBlockedDependency = $dep; break }
                    continue
                }
                $pipelineDeferred = $true
                $pipelineBlockingDependencies.Add($dep)
            }
            if (-not [string]::IsNullOrWhiteSpace($pipelineBlockedDependency)) {
                $script:PipelineWaitState.Remove($name)
                Set-OrchestratorPipelineJobStatus -BatchId ([string]$pipelineInfo.BatchId) -JobName $name -Status BlockedDependencyFailed -Detail ("Dependency '{0}' failed and ContinueOnError is false." -f $pipelineBlockedDependency)
                continue
            }
            if ($pipelineDeferred) {
                $dependencyWaitTimeout = [int]$job.DependencyWaitTimeoutMinutes
                if ($dependencyWaitTimeout -le 0) { $dependencyWaitTimeout = [int]$script:Settings.DependencyWaitTimeoutMinutes }
                if ($pipelineInfo.ContainsKey('Recovery') -and $pipelineInfo.Recovery) { $dependencyWaitTimeout = 0 }
                $waitMinutes = [int]([datetime]::UtcNow - (Get-OrchestratorPipelineWaitStartUtc -PipelineInfo $pipelineInfo)).TotalMinutes
                if ($dependencyWaitTimeout -gt 0 -and $waitMinutes -ge $dependencyWaitTimeout) {
                    $script:PipelineWaitState.Remove($name)
                    Set-OrchestratorPipelineJobStatus -BatchId ([string]$pipelineInfo.BatchId) -JobName $name -Status BlockedDependencyTimeout -Detail ("Dependencies still blocking after {0} min: {1}" -f $waitMinutes, (Get-OrchestratorPipelineDependencyWaitText -BlockingDependencies @($pipelineBlockingDependencies)))
                }
                else {
                    Write-DependencyWaitLog -JobName $name -BlockingDependencies @($pipelineBlockingDependencies) -Now $Now
                    Set-OrchestratorPipelineDependencyWait -JobName $name -PipelineInfo $pipelineInfo -Text (Get-OrchestratorPipelineDependencyWaitText -BlockingDependencies @($pipelineBlockingDependencies)) -Attempt $attempt -IsRetry:($reason -eq 'retry') -Now $Now
                }
                continue
            }
            $script:PipelineWaitState.Remove($name)
            Clear-DependencyWaitLog -JobName $name
        }

        # Dependency gate (not applied to forced or pipeline runs): wait while a dependency is
        # running, launched earlier in this tick, pending a retry, or itself due.
        if (-not $isForced -and -not $isPipeline) {
            $deferred = $false
            $blockedByParent = $false
            $blockedDependency = ''
            $blockingDependencies = New-Object System.Collections.Generic.List[string]
            foreach ($dep in $job.DependsOn) {
                $depState = Get-JobState -JobName $dep
                $depJob = $null
                if ($script:Manifest.JobsByName.ContainsKey($dep)) { $depJob = $script:Manifest.JobsByName[$dep] }

                $dependencyMode = Get-OrchestratorEffectiveDependencyMode -Job $job -DependencyName $dep
                if ($null -ne $depJob -and $depJob.Enabled -and $depJob.AssignmentMode -eq 'Pinned' -and $dependencyMode -eq 'FreshSuccess') {
                    $pinnedStatus = Get-OrchestratorExternalDependencyStatus -Job $job -DependencyName $dep -Now $Now
                    if ($pinnedStatus -eq 'Ready') { continue }
                    $deferred = $true
                    $blockingDependencies.Add(("{0} (pinned producer not ready)" -f $dep))
                    continue
                }
                if ($script:Settings.DistributedSchedulingEnabled -and $null -ne $depJob -and $depJob.Enabled -and $depJob.AssignmentMode -eq 'Elected') {
                    if ($dependencyMode -eq 'FreshSuccess') {
                        $activity = $null
                        try { $activity = Get-OrchestratorDependencyActivity -DependencyJob $depJob -DownstreamOccurrence $occurrence -Now $Now }
                        catch { Write-OrchestratorRuntimeUpdateWarning -Key ("dependency-activity:{0}:{1}" -f $name, $dep) -Message ("Job {0}: activity of dependency {1} could not be read; waiting: {2}" -f $name, $dep, $_.Exception.Message) -Now $Now }
                        if ($null -eq $activity -or $activity.State -ne 'Clear') {
                            $deferred = $true
                            $blockingDependencies.Add(("{0} ({1})" -f $dep, $(if ($null -eq $activity) { 'activity unknown' } else { $activity.Detail })))
                            continue
                        }
                        $maxAgeHours = Get-OrchestratorDependencyMaxAge -DependencyJob $depJob -OverrideHours ([int]$job.DependencyMaxAgeHours) -Now $Now
                        $freshStatus = 'Waiting'
                        try { $freshStatus = Get-OrchestratorDependencyFreshStatus -DependencyJob $depJob -MaxAgeHours $maxAgeHours -Now $Now }
                        catch { Write-OrchestratorRuntimeUpdateWarning -Key ("fresh-dependency:{0}:{1}" -f $name, $dep) -Message ("Job {0}: freshness of dependency {1} could not be read; waiting: {2}" -f $name, $dep, $_.Exception.Message) -Now $Now }
                        if ($freshStatus -eq 'Ready') { continue }
                        $deferred = $true
                        $blockingDependencies.Add(("{0} (no success within {1} h)" -f $dep, [math]::Round($maxAgeHours, 1)))
                        continue
                    }
                    # The owner may be another host, or may have changed since our last run.
                    # Shared claims also expose remote retries and in-progress executions.
                    $sharedDependencyStatus = Get-OrchestratorSharedDependencyStatus -Job $depJob -Now $Now
                    if ($sharedDependencyStatus -eq 'Ready') { continue }
                    if ($sharedDependencyStatus -eq 'Failed' -and -not $depJob.ContinueOnError) {
                        $blockedByParent = $true; $blockedDependency = $dep; break
                    }
                    # Even with ContinueOnError, do not consume stale data silently.
                    # Wait for recovery; the existing dependency timeout remains authoritative.
                    $deferred = $true
                    $blockingDependencies.Add($dep)
                    continue
                }

                if ($script:RunningJobs.ContainsKey($dep) -or $launchedThisTick -contains $dep) {
                    $deferred = $true
                    $blockingDependencies.Add($dep)
                    continue
                }
                if ($null -ne $depState.PendingRetry) {
                    $deferred = $true
                    $blockingDependencies.Add($dep)
                    continue
                }

                # A dependency that is not allowed on this server never runs here and
                # must not block its dependents.
                if ($null -ne $depJob -and $depJob.Enabled -and (Test-JobAllowedOnServer -Job $depJob)) {
                    $depLast = ConvertFrom-StateTime -Text ([string]$depState.LastScheduledOccurrence)
                    $depDue = Get-DueOccurrence -Job $depJob -LastOccurrence $depLast -Now $Now
                    if ($null -ne $depDue) {
                        $deferred = $true
                        $blockingDependencies.Add($dep)
                        continue
                    }
                    if ($depState.LastStatus -in @('Failed', 'TimedOut', 'Interrupted', 'Cancelled') -and -not $depJob.ContinueOnError) {
                        $depOccurrence = ConvertFrom-StateTime -Text ([string]$depState.LastScheduledOccurrence)
                        if ($null -ne $depOccurrence -and $depOccurrence -eq $occurrence) { $blockedByParent = $true; $blockedDependency = $dep; break }
                    }
                }
            }
            if ($blockedByParent) {
                Set-OccurrenceBlocked -JobName $name -Occurrence $occurrence -Status 'BlockedDependencyFailed' -Reason ("dependency '{0}' finally failed with ContinueOnError=false" -f $blockedDependency)
                if ($reason -eq 'maintenance-catch-up') { Complete-MaintenanceCatchUpOccurrence -State $state -Occurrence $occurrence }
                Clear-DependencyWaitLog -JobName $name
                continue
            }
            if ($deferred) {
                $dependencyWaitTimeout = [int]$job.DependencyWaitTimeoutMinutes
                if ($dependencyWaitTimeout -le 0) { $dependencyWaitTimeout = [int]$script:Settings.DependencyWaitTimeoutMinutes }
                if ($dependencyWaitTimeout -gt 0 -and $script:DependencyWaitLogState.ContainsKey($name)) {
                    $waitState = $script:DependencyWaitLogState[$name]
                    $waitMinutes = [int]($Now - [datetime]$waitState.FirstSeen).TotalMinutes
                    if ($waitMinutes -ge $dependencyWaitTimeout) {
                        Set-OccurrenceBlocked -JobName $name -Occurrence $occurrence -Status 'BlockedDependencyTimeout' -Reason ("dependencies still blocking after {0} min: {1}" -f $waitMinutes, (@($blockingDependencies) -join ', '))
                        if ($reason -eq 'maintenance-catch-up') { Complete-MaintenanceCatchUpOccurrence -State $state -Occurrence $occurrence }
                        Clear-DependencyWaitLog -JobName $name
                        continue
                    }
                }
                Write-DependencyWaitLog -JobName $name -BlockingDependencies @($blockingDependencies) -Now $Now
                continue
            }
            Clear-DependencyWaitLog -JobName $name
        }

        if ($script:RunningJobs.Count -ge $limit) {
            Write-OrchestratorLog -Message ("Job {0}: {1} occurrence {2} is queued; concurrency limit reached ({3}/{4})." -f $name, $reason, $occurrence.ToString('yyyy-MM-dd HH:mm'), $script:RunningJobs.Count, $limit)
            continue
        }

        if ($job.AssignmentMode -eq 'Elected' -and $null -eq $script:ElectionPlan) {
            Write-OrchestratorRuntimeUpdateWarning -Key ("election-no-plan:{0}" -f $name) -Message ("Job {0}: elected occurrence {1} is queued because no shared election plan is available." -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm')) -Now $Now
            continue
        }

        # Certificate and shares are verified on this server before any lease or claim is taken.
        $prerequisitePipelineInfo = if ($isPipeline) { $pipelineInfo } else { $null }
        if (-not (Test-OrchestratorLaunchPrerequisiteGate -Job $job -Occurrence $occurrence -Reason $reason -Attempt $attempt -IsForced:$isForced -PipelineInfo $prerequisitePipelineInfo -Now $Now)) { continue }

        # Same short-lived gate as GUI transitions: activation cannot race process creation.
        $maintenanceGate = $null
        $pipelineGuard = $null
        $maintenanceValidated = $false
        try {
            $maintenanceGate = Enter-SmartM365OrchestratorMaintenanceGate -SharedDataFolderPath $script:Settings.SharedDataFolderPath
            $launchControl = Get-SmartM365OrchestratorMaintenanceState -SharedDataFolderPath $script:Settings.SharedDataFolderPath
            $launchOrigin = if ($isPipeline) { 'pipeline' } else { $reason }
            if (-not (Test-SmartM365OrchestratorMaintenanceLaunch -State $launchControl -Origin $launchOrigin -Occurrence $occurrence)) { continue }
            if (-not $isPipeline) {
                try { $recoveryReserved = Test-SmartM365OrchestratorRecoveryReservation -SharedDataFolderPath $script:Settings.SharedDataFolderPath -JobName $name -Tenant $Tenant -OnProgress { Update-OrchestratorHeartbeatDuringLongOperation } }
                catch {
                    Write-OrchestratorRuntimeUpdateWarning -Key ("recovery-reservation:{0}" -f $name) -Message ("Job {0}: recovery reservations could not be checked; launch deferred: {1}" -f $name, $_.Exception.Message) -Now $Now
                    continue
                }
                if ($recoveryReserved) {
                    Write-OrchestratorRuntimeUpdateWarning -Level INFO -Key ("recovery-reserved:{0}" -f $name) -Message ("Job {0}: scheduled or forced launch waits for its recovery request." -f $name) -Now $Now
                    continue
                }
                if ($reason -in @('due', 'maintenance-catch-up')) {
                    try { $receipt = Get-SmartM365OrchestratorRecoveryScheduleReceipt -SharedDataFolderPath $script:Settings.SharedDataFolderPath -Tenant $Tenant -JobName $name }
                    catch {
                        Write-OrchestratorRuntimeUpdateWarning -Key ("recovery-receipt:{0}" -f $name) -Message ("Job {0}: recovery schedule receipt unavailable; launch deferred: {1}" -f $name, $_.Exception.Message) -Now $Now
                        continue
                    }
                    if ($null -ne $receipt -and $occurrence.ToUniversalTime() -le $receipt.CoveredThroughUtc) {
                        if ($reason -eq 'maintenance-catch-up') { Complete-MaintenanceCatchUpOccurrence -State $state -Occurrence $occurrence; Save-OrchestratorState }
                        else { Set-OccurrenceSkipped -JobName $name -Occurrence $occurrence -Reason ("recovery attempt admitted by request {0}; see request history for outcome" -f $receipt.BatchId) }
                        Clear-DependencyWaitLog -JobName $name
                        continue
                    }
                }
            }
            $maintenanceValidated = $true

            if ($isPipeline) {
                try {
                    $pipelineGuard = Enter-SmartM365OrchestratorPipelineLaunchGuard -SharedDataFolderPath $script:Settings.SharedDataFolderPath -BatchId ([string]$pipelineInfo.BatchId) -JobName $name
                    if (-not $pipelineGuard.Allowed) { continue }
                }
                catch {
                    Write-OrchestratorLog -Level ERROR -Message "Pipeline launch control unavailable; no launch: $($_.Exception.Message)"
                    continue
                }
            }

        $retryHandoffFrom = ''
        $retryOfferId = ''
        if ($reason -eq 'retry' -and $null -ne $state.PendingRetry) {
            if ($state.PendingRetry.ContainsKey('HandoffFrom')) { $retryHandoffFrom = [string]$state.PendingRetry.HandoffFrom }
            if ($state.PendingRetry.ContainsKey('HandoffOfferId')) { $retryOfferId = [string]$state.PendingRetry.HandoffOfferId }
        }
        if ($job.AssignmentMode -eq 'Elected') {
            # Read the shared occurrence claim before requesting the ConcurrencyKey: an occurrence a
            # peer already runs holds that key itself and must not be reported as blocked by it.
            # Read-only check; the atomic claim below stays authoritative.
            $peerClaimCheck = Get-OrchestratorPeerOccurrenceClaimState -JobName $name -Occurrence $occurrence -Now $Now
            $offeredByFailedServer = $peerClaimCheck.State -ne 'None' -and [string]$peerClaimCheck.Claim.Status -eq 'RetryScheduled' -and [string]$peerClaimCheck.Claim.OwnerServer -eq $retryHandoffFrom
            if ($retryHandoffFrom -and $peerClaimCheck.State -ne 'None' -and -not $offeredByFailedServer) {
                $state.PendingRetry = $null
                Save-OrchestratorState
                Write-OrchestratorLog -Message ("Job {0}: adopted retry dropped; occurrence {1} is now handled by {2} (claim {3})." -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm'), [string]$peerClaimCheck.Claim.OwnerServer, [string]$peerClaimCheck.Claim.Status)
                continue
            }
            if ($retryOfferId -and -not $retryHandoffFrom -and $peerClaimCheck.State -eq 'Active') {
                # Another server took over the retry offered by this server.
                $state.PendingRetry = $null
                Save-OrchestratorState
                Write-OrchestratorLog -Message ("Job {0}: retry of occurrence {1} taken over by {2}; it no longer runs here." -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm'), [string]$peerClaimCheck.Claim.OwnerServer)
                continue
            }
            if ($peerClaimCheck.State -eq 'Terminal') {
                if ($reason -eq 'maintenance-catch-up') { Complete-MaintenanceCatchUpOccurrence -State $state -Occurrence $occurrence }
                else { Set-OccurrenceHandledByPeer -JobName $name -Occurrence $occurrence -Claim $peerClaimCheck.Claim }
                if ($isPipeline) {
                    Set-OrchestratorPipelineJobStatus -BatchId ([string]$pipelineInfo.BatchId) -JobName $name -Status ([string]$peerClaimCheck.Claim.Status) -Attempt $attempt -Detail 'The occurrence was completed through an existing shared claim.'
                }
                continue
            }
            # A retry offered by the failing server is taken over by the atomic claim below.
            if ($peerClaimCheck.State -eq 'Active' -and -not $offeredByFailedServer) {
                Write-OrchestratorRuntimeUpdateWarning -Level INFO -Key ("peer-claim-active:{0}:{1}" -f $name, $occurrence.ToUniversalTime().ToString('o')) -Message ("Job {0}: occurrence {1} is handled by {2} (claim {3}); waiting for its result." -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm'), [string]$peerClaimCheck.Claim.OwnerServer, [string]$peerClaimCheck.Claim.Status) -Now $Now
                continue
            }
            # None or an expired peer claim: the atomic claim below decides, including a safe takeover.
        }

        $concurrencyLeasePath = ''
        $concurrencyLeaseId = ''
        try {
            $concurrencyLease = Enter-SmartM365OrchestratorConcurrencyLease -LeasesRootPath $script:Settings.ConcurrencyLeasesPath -ConcurrencyKey ([string]$job.ConcurrencyKey) -JobName $name -Occurrence $occurrence -OwnerServer $env:COMPUTERNAME -SafeMinutes ($job.TimeoutMinutes + $script:Settings.ElectionClaimGraceMinutes) -HeartbeatRootPath $script:Settings.SharedDataFolderPath -HeartbeatStaleMinutes $script:Settings.PeerHeartbeatStaleMinutes
            if (-not $concurrencyLease.Acquired) {
                Write-OrchestratorRuntimeUpdateWarning -Key ("concurrency-lease:{0}:{1}:{2}" -f $name, $occurrence.ToUniversalTime().ToString('o'), $concurrencyLease.Reason) -Message ("Job {0}: occurrence {1} is queued as BlockedByConcurrencyKey because shared key '{2}' is unavailable: {3}" -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm'), $job.ConcurrencyKey, $concurrencyLease.Reason) -Now $Now
                continue
            }
            $concurrencyLeasePath = [string]$concurrencyLease.LeasePath
            $concurrencyLeaseId = [string]$concurrencyLease.Lease.LeaseId
        }
        catch {
            Write-OrchestratorRuntimeUpdateWarning -Key ("concurrency-lease-error:{0}:{1}" -f $name, $_.Exception.Message) -Message ("Job {0}: occurrence {1} queued because the shared ConcurrencyKey lease could not be created; fail-closed protection is active: {2}" -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm'), $_.Exception.Message) -Now $Now
            continue
        }

        $claimPath = ''
        if ($job.AssignmentMode -eq 'Elected') {
            try {
                $claim = Enter-SmartM365OrchestratorOccurrenceClaim -ClaimsRootPath $script:Settings.ElectionClaimsPath -JobName $name -Occurrence $occurrence -OwnerServer $env:COMPUTERNAME -PlanId ([string]$script:ElectionPlan.PlanId) -SafeMinutes ($job.TimeoutMinutes + $script:Settings.ElectionClaimGraceMinutes) -HeartbeatRootPath $script:Settings.SharedDataFolderPath -HeartbeatStaleMinutes $script:Settings.PeerHeartbeatStaleMinutes -RetryHandoffFrom $retryHandoffFrom
                if (-not $claim.Acquired) {
                    try {
                        $null = Exit-SmartM365OrchestratorConcurrencyLease -LeasePath $concurrencyLeasePath -LeaseId $concurrencyLeaseId -OwnerServer $env:COMPUTERNAME
                    }
                    catch {
                        Write-OrchestratorLog -Message ("Job {0}: failed to release ConcurrencyKey '{1}' after occurrence claim refusal: {2}" -f $name, $job.ConcurrencyKey, $_.Exception.Message) -Level ERROR
                    }
                    if ($retryHandoffFrom -or ($retryOfferId -and [string]$claim.Claim.OwnerServer -ne $env:COMPUTERNAME.ToUpperInvariant())) {
                        # Another server won the retry: nothing runs here.
                        $state.PendingRetry = $null
                        Save-OrchestratorState
                        Write-OrchestratorLog -Message ("Job {0}: retry of occurrence {1} not launched here: {2}" -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm'), $claim.Reason)
                        continue
                    }
                    $terminalClaim = $null -ne $claim.Claim -and [string]$claim.Claim.Status -in @('Success', 'CompletedWithWarnings', 'Failed', 'TimedOut', 'Interrupted', 'Cancelled')
                    if ($terminalClaim) {
                        if ($reason -eq 'maintenance-catch-up') { Complete-MaintenanceCatchUpOccurrence -State $state -Occurrence $occurrence }
                        else { Set-OccurrenceHandledByPeer -JobName $name -Occurrence $occurrence -Claim $claim.Claim }
                        if ($isPipeline) {
                            Set-OrchestratorPipelineJobStatus -BatchId ([string]$pipelineInfo.BatchId) -JobName $name -Status ([string]$claim.Claim.Status) -Attempt $attempt -Detail 'The occurrence was completed through an existing shared claim.'
                        }
                    }
                    else {
                        Write-OrchestratorRuntimeUpdateWarning -Key ("claim:{0}:{1}:{2}" -f $name, $occurrence.ToUniversalTime().ToString('o'), $claim.Reason) -Message ("Job {0}: occurrence {1} not launched because its atomic claim was refused: {2}" -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm'), $claim.Reason) -Now $Now
                    }
                    continue
                }
                $claimPath = [string]$claim.ClaimPath
            }
            catch {
                $claimError = $_
                try {
                    $null = Exit-SmartM365OrchestratorConcurrencyLease -LeasePath $concurrencyLeasePath -LeaseId $concurrencyLeaseId -OwnerServer $env:COMPUTERNAME
                }
                catch {
                    Write-OrchestratorLog -Message ("Job {0}: failed to release ConcurrencyKey '{1}' after occurrence claim error: {2}" -f $name, $job.ConcurrencyKey, $_.Exception.Message) -Level ERROR
                }
                Write-OrchestratorRuntimeUpdateWarning -Key ("claim-error:{0}:{1}" -f $name, $claimError.Exception.Message) -Message ("Job {0}: occurrence {1} queued because the shared claim could not be created; fail-closed protection is active: {2}" -f $name, $occurrence.ToString('yyyy-MM-dd HH:mm'), $claimError.Exception.Message) -Now $Now
                continue
            }
        }

        if ($reason -in @('due', 'forced')) {
            $state.LastScheduledOccurrence = ConvertTo-StateTime -Value $occurrence
        }
        if ($isForced) {
            $script:ForcedPending = @($script:ForcedPending | Where-Object { $_ -ne $name })
            Write-OrchestratorLog -Message ("Job {0}: launching now (forced)." -f $name)
        }
        $pipelineBatchId = if ($isPipeline) { [string]$pipelineInfo.BatchId } else { '' }
        $pipelineStatusPath = if ($isPipeline) { [string]$pipelineInfo.StatusPath } else { '' }
        if ($isPipeline) {
            $pipelineGuard.LaunchAttempted = $true
            Start-InventoryJob -Job $job -Occurrence $occurrence -Attempt $attempt -ClaimPath $claimPath -ConcurrencyLeasePath $concurrencyLeasePath -ConcurrencyLeaseId $concurrencyLeaseId -PipelineBatchId $pipelineBatchId -PipelineStatusPath $pipelineStatusPath -RecoveryRun:($pipelineInfo.ContainsKey('Recovery') -and $pipelineInfo.Recovery)
        }
        else {
            Start-InventoryJob -Job $job -Occurrence $occurrence -Attempt $attempt -ClaimPath $claimPath -ConcurrencyLeasePath $concurrencyLeasePath -ConcurrencyLeaseId $concurrencyLeaseId
        }
        if ($reason -eq 'maintenance-catch-up') { Complete-MaintenanceCatchUpOccurrence -State $state -Occurrence $occurrence }
        if ($retryOfferId) {
            try { Remove-OrchestratorRetryOffer -JobName $name -OfferId $retryOfferId }
            catch { Write-OrchestratorRuntimeUpdateWarning -Key ("retry-offer-remove:{0}" -f $name) -Message ("Job {0}: launched retry offer could not be removed; peers ignore it because the claim is no longer RetryScheduled: {1}" -f $name, $_.Exception.Message) -Now $Now }
            if ($retryHandoffFrom) { Write-OrchestratorLog -Message ("Job {0}: retry attempt {1} taken over from {2} and launched on this server." -f $name, $attempt, $retryHandoffFrom) }
        }
        $launchedThisTick.Add($name)
        if (-not $script:StatePersistenceHealthy) {
            Write-OrchestratorLog -Message ("Job {0}: state could not be persisted after process launch; stopping this tick's launch phase until persistence recovers." -f $name) -Level ERROR
            break
        }
        }
        catch {
            if ($maintenanceValidated) { throw }
            $script:MaintenanceHealthy = $false; $script:MaintenanceError = $_.Exception.Message
            Write-OrchestratorRuntimeUpdateWarning -Key ("maintenance-launch:{0}:{1}" -f $name, $_.Exception.Message) -Message ("Job {0}: launch gate failed; no maintenance bypass: {1}" -f $name, $_.Exception.Message) -Now $Now
            break
        }
        finally {
            try { if ($null -ne $pipelineGuard) { Exit-SmartM365OrchestratorPipelineLaunchGuard -Guard $pipelineGuard } }
            finally { if ($null -ne $maintenanceGate) { $maintenanceGate.Dispose() } }
        }
    }
}

# ==========================================================
# Execution summary email
# ==========================================================
function ConvertFrom-OrchestratorJobRunTime {
    param([AllowNull()][AllowEmptyString()][string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    try {
        return [datetime]::ParseExact($Value, 'yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    catch { return $null }
}

function Get-OrchestratorJobRunSources {
    $sources = [System.Collections.Generic.List[object]]::new()
    $seenPaths = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $sharedRoot = [string]$script:Settings.SharedDataFolderPath

    try {
        if (Test-Path -LiteralPath $sharedRoot -PathType Container) {
            foreach ($serverFolder in @(Get-ChildItem -LiteralPath $sharedRoot -Directory -ErrorAction Stop)) {
                $jobRunsFolder = Join-Path -Path $serverFolder.FullName -ChildPath 'JobRuns'
                if (-not (Test-Path -LiteralPath $jobRunsFolder -PathType Container)) { continue }
                $normalizedPath = [System.IO.Path]::GetFullPath($jobRunsFolder)
                if ($seenPaths.Add($normalizedPath)) {
                    $sources.Add([pscustomobject]@{
                        Server = [string]$serverFolder.Name
                        FolderPath = $normalizedPath
                    })
                }
            }
        }
    }
    catch {
        Write-OrchestratorLog -Message ("Failed to enumerate all orchestrator server folders under '{0}': {1}" -f $sharedRoot, $_.Exception.Message) -Level WARN
    }

    $localFolder = [System.IO.Path]::GetFullPath([string]$script:Settings.JobRunsFolderPath)
    if ($seenPaths.Add($localFolder)) {
        $localServer = Split-Path -Path (Split-Path -Path $localFolder -Parent) -Leaf
        if ([string]::IsNullOrWhiteSpace($localServer)) { $localServer = [string]$env:COMPUTERNAME }
        $sources.Add([pscustomobject]@{
            Server = [string]$localServer
            FolderPath = $localFolder
        })
    }

    return @($sources.ToArray() | Sort-Object -Property Server)
}

function Get-OrchestratorJobRunsForWindow {
    param(
        [Parameter(Mandatory = $true)][datetime]$Now,
        [Parameter(Mandatory = $true)][ValidateRange(1, 8760)][int]$Hours
    )

    $windowStart = $Now.AddHours(-$Hours)
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($source in @(Get-OrchestratorJobRunSources)) {
        $day = $windowStart.Date
        while ($day -le $Now.Date) {
            $csvPath = Join-Path -Path $source.FolderPath -ChildPath ("Orchestrator_JobRuns_{0}.csv" -f $day.ToString('yyyyMMdd'))
            if (Test-Path -LiteralPath $csvPath) {
                try {
                    foreach ($row in @(Import-Csv -LiteralPath $csvPath -ErrorAction Stop)) {
                        $referenceTime = ConvertFrom-OrchestratorJobRunTime -Value ([string]$row.StartTime)
                        if ($null -eq $referenceTime) {
                            $referenceTime = ConvertFrom-OrchestratorJobRunTime -Value ([string]$row.ScheduledTime)
                        }
                        if ($null -eq $referenceTime -or $referenceTime -lt $windowStart -or $referenceTime -gt $Now) { continue }

                        $rows.Add([pscustomobject]@{
                            Server = [string]$source.Server
                            JobName = [string]$row.JobName
                            ScheduledTime = [string]$row.ScheduledTime
                            StartTime = [string]$row.StartTime
                            EndTime = [string]$row.EndTime
                            DurationSec = [string]$row.DurationSec
                            ExitCode = [string]$row.ExitCode
                            Status = [string]$row.Status
                            RetryCount = [string]$row.RetryCount
                            LogPath = [string]$row.LogPath
                            ReferenceTime = $referenceTime
                        })
                    }
                }
                catch {
                    Write-OrchestratorLog -Message ("Failed to read job-runs CSV '{0}': {1}" -f $csvPath, $_.Exception.Message) -Level WARN
                }
            }
            $day = $day.AddDays(1)
        }
    }

    return @($rows.ToArray() | Sort-Object -Property ReferenceTime -Descending)
}

function Get-OrchestratorJobRunStatistics {
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows)

    $failureStatuses = @('Failed', 'TimedOut', 'Interrupted', 'Cancelled', 'BlockedDependencyFailed', 'BlockedDependencyTimeout')
    $warningStatuses = @('CompletedWithWarnings', 'Retried', 'Skipped', 'BlockedPrerequisite')
    return [pscustomobject]@{
        Total = @($Rows).Count
        Success = @($Rows | Where-Object { $_.Status -eq 'Success' }).Count
        Failure = @($Rows | Where-Object { $_.Status -in $failureStatuses }).Count
        Warning = @($Rows | Where-Object { $_.Status -in $warningStatuses }).Count
    }
}

function Get-OrchestratorJobSummaryRows {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows24Hours,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows7Days
    )

    $failureStatuses = @('Failed', 'TimedOut', 'Interrupted', 'Cancelled', 'BlockedDependencyFailed', 'BlockedDependencyTimeout')
    $warningStatuses = @('CompletedWithWarnings', 'Retried', 'Skipped', 'BlockedPrerequisite')
    $summaryRows = [System.Collections.Generic.List[object]]::new()

    foreach ($jobGroup in @($Rows7Days | Group-Object -Property JobName)) {
        $jobName = [string]$jobGroup.Name
        $jobRows7Days = @($jobGroup.Group)
        $jobRows24Hours = @($Rows24Hours | Where-Object { $_.JobName -eq $jobName })
        $latest = @($jobRows7Days | Sort-Object -Property ReferenceTime -Descending | Select-Object -First 1)[0]
        $stats24Hours = Get-OrchestratorJobRunStatistics -Rows $jobRows24Hours
        $stats7Days = Get-OrchestratorJobRunStatistics -Rows $jobRows7Days
        $healthRank = 3
        if ($latest.Status -in $failureStatuses) { $healthRank = 0 }
        elseif ($latest.Status -in $warningStatuses) { $healthRank = 1 }
        elseif ($latest.Status -eq 'Success') { $healthRank = 2 }

        $summaryRows.Add([pscustomobject]@{
            JobName = $jobName
            Servers = (@($jobRows7Days | Select-Object -ExpandProperty Server | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique) -join ', ')
            LastRun = $latest.ReferenceTime.ToString('yyyy-MM-dd HH:mm:ss')
            LastStatus = [string]$latest.Status
            Runs24Hours = $stats24Hours.Total
            Success24Hours = $stats24Hours.Success
            Warning24Hours = $stats24Hours.Warning
            Failure24Hours = $stats24Hours.Failure
            Runs7Days = $stats7Days.Total
            Success7Days = $stats7Days.Success
            Warning7Days = $stats7Days.Warning
            Failure7Days = $stats7Days.Failure
            HealthRank = $healthRank
        })
    }

    return @($summaryRows.ToArray() | Sort-Object -Property HealthRank, JobName)
}

function New-OrchestratorJobRunsTableHtml {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows,
        [Parameter(Mandatory = $true)][string]$EmptyText
    )

    $tableRows = ''
    foreach ($row in $Rows) {
        $color = '#1F2937'
        if ($row.Status -eq 'Success') { $color = '#107C10' }
        elseif ($row.Status -in @('Failed', 'TimedOut', 'Interrupted', 'Cancelled', 'BlockedDependencyFailed', 'BlockedDependencyTimeout')) { $color = '#D13438' }
        elseif ($row.Status -in @('CompletedWithWarnings', 'Skipped', 'Retried', 'BlockedPrerequisite')) { $color = '#FF8C00' }

        $tableRows += "<tr>" +
            "<td style='padding:3px 10px;border:1px solid #DDDDDD;'>$(ConvertTo-HtmlText -Text $row.JobName)</td>" +
            "<td style='padding:3px 10px;border:1px solid #DDDDDD;'>$(ConvertTo-HtmlText -Text $row.Server)</td>" +
            "<td style='padding:3px 10px;border:1px solid #DDDDDD;'>$(ConvertTo-HtmlText -Text $row.ScheduledTime)</td>" +
            "<td style='padding:3px 10px;border:1px solid #DDDDDD;'>$(ConvertTo-HtmlText -Text $row.StartTime)</td>" +
            "<td style='padding:3px 10px;border:1px solid #DDDDDD;'>$(ConvertTo-HtmlText -Text $row.EndTime)</td>" +
            "<td style='padding:3px 10px;border:1px solid #DDDDDD;text-align:right;'>$(ConvertTo-HtmlText -Text $row.DurationSec)</td>" +
            "<td style='padding:3px 10px;border:1px solid #DDDDDD;text-align:right;'>$(ConvertTo-HtmlText -Text $row.ExitCode)</td>" +
            "<td style='padding:3px 10px;border:1px solid #DDDDDD;color:$color;font-weight:bold;'>$(ConvertTo-HtmlText -Text $row.Status)</td>" +
            "<td style='padding:3px 10px;border:1px solid #DDDDDD;text-align:right;'>$(ConvertTo-HtmlText -Text $row.RetryCount)</td>" +
            "</tr>"
    }
    if ([string]::IsNullOrEmpty($tableRows)) {
        $tableRows = "<tr><td colspan='9' style='padding:6px 10px;border:1px solid #DDDDDD;'>$(ConvertTo-HtmlText -Text $EmptyText)</td></tr>"
    }

    return @"
<table style='border-collapse:collapse;width:100%;'>
<tr style='background-color:#E6F4FF;'>
<th style='padding:3px 10px;border:1px solid #DDDDDD;text-align:left;'>Job</th>
<th style='padding:3px 10px;border:1px solid #DDDDDD;text-align:left;'>Server</th>
<th style='padding:3px 10px;border:1px solid #DDDDDD;text-align:left;'>Scheduled</th>
<th style='padding:3px 10px;border:1px solid #DDDDDD;text-align:left;'>Start</th>
<th style='padding:3px 10px;border:1px solid #DDDDDD;text-align:left;'>End</th>
<th style='padding:3px 10px;border:1px solid #DDDDDD;text-align:left;'>Duration (s)</th>
<th style='padding:3px 10px;border:1px solid #DDDDDD;text-align:left;'>Exit code</th>
<th style='padding:3px 10px;border:1px solid #DDDDDD;text-align:left;'>Status</th>
<th style='padding:3px 10px;border:1px solid #DDDDDD;text-align:left;'>Retries</th>
</tr>
$tableRows
</table>
"@
}

function New-OrchestratorJobSummaryTableHtml {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows24Hours,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows7Days
    )

    $failureStatuses = @('Failed', 'TimedOut', 'Interrupted', 'Cancelled', 'BlockedDependencyFailed', 'BlockedDependencyTimeout')
    $warningStatuses = @('Retried', 'Skipped')
    $cellStyle = 'padding:3px 7px;border:1px solid #DDDDDD;'
    $tableRows = ''

    foreach ($row in @(Get-OrchestratorJobSummaryRows -Rows24Hours $Rows24Hours -Rows7Days $Rows7Days)) {
        $statusColor = '#1F2937'
        if ($row.LastStatus -eq 'Success') { $statusColor = '#107C10' }
        elseif ($row.LastStatus -in $failureStatuses) { $statusColor = '#D13438' }
        elseif ($row.LastStatus -in $warningStatuses) { $statusColor = '#FF8C00' }

        $tableRows += "<tr>" +
            "<td style='$cellStyle'>$(ConvertTo-HtmlText -Text $row.JobName)</td>" +
            "<td style='$cellStyle'>$(ConvertTo-HtmlText -Text $row.Servers)</td>" +
            "<td style='$cellStyle white-space:nowrap;'>$(ConvertTo-HtmlText -Text $row.LastRun)</td>" +
            "<td style='$cellStyle color:$statusColor;font-weight:bold;'>$(ConvertTo-HtmlText -Text $row.LastStatus)</td>" +
            "<td style='$cellStyle text-align:right;'>$($row.Runs24Hours)</td>" +
            "<td style='$cellStyle text-align:right;color:#107C10;'>$($row.Success24Hours)</td>" +
            "<td style='$cellStyle text-align:right;color:#FF8C00;'>$($row.Warning24Hours)</td>" +
            "<td style='$cellStyle text-align:right;color:#D13438;'>$($row.Failure24Hours)</td>" +
            "<td style='$cellStyle text-align:right;'>$($row.Runs7Days)</td>" +
            "<td style='$cellStyle text-align:right;color:#107C10;'>$($row.Success7Days)</td>" +
            "<td style='$cellStyle text-align:right;color:#FF8C00;'>$($row.Warning7Days)</td>" +
            "<td style='$cellStyle text-align:right;color:#D13438;'>$($row.Failure7Days)</td>" +
            "</tr>"
    }
    if ([string]::IsNullOrEmpty($tableRows)) {
        $tableRows = "<tr><td colspan='12' style='$cellStyle'>No job execution in the last 7 days.</td></tr>"
    }

    return @"
<table style='border-collapse:collapse;width:100%;font-size:11px;'>
<tr style='background-color:#DDEBF7;'>
<th rowspan='2' style='$cellStyle text-align:left;'>Job</th>
<th rowspan='2' style='$cellStyle text-align:left;'>Server(s)</th>
<th rowspan='2' style='$cellStyle text-align:left;'>Last run</th>
<th rowspan='2' style='$cellStyle text-align:left;'>Last status</th>
<th colspan='4' style='$cellStyle text-align:center;'>Last 24 hours</th>
<th colspan='4' style='$cellStyle text-align:center;'>Last 7 days</th>
</tr>
<tr style='background-color:#E6F4FF;'>
<th style='$cellStyle text-align:right;'>Runs</th>
<th style='$cellStyle text-align:right;'>OK</th>
<th style='$cellStyle text-align:right;'>Warn</th>
<th style='$cellStyle text-align:right;'>Fail</th>
<th style='$cellStyle text-align:right;'>Runs</th>
<th style='$cellStyle text-align:right;'>OK</th>
<th style='$cellStyle text-align:right;'>Warn</th>
<th style='$cellStyle text-align:right;'>Fail</th>
</tr>
$tableRows
</table>
"@
}

function Send-OrchestratorExecutionSummary {
    param([Parameter(Mandatory = $true)][datetime]$Now, [switch]$Scheduled)

    $rows24Hours = @(Get-OrchestratorJobRunsForWindow -Now $Now -Hours 24)
    $rows7Days = @(Get-OrchestratorJobRunsForWindow -Now $Now -Hours 168)
    $stats24Hours = Get-OrchestratorJobRunStatistics -Rows $rows24Hours
    $stats7Days = Get-OrchestratorJobRunStatistics -Rows $rows7Days
    $summaryTable = New-OrchestratorJobSummaryTableHtml -Rows24Hours $rows24Hours -Rows7Days $rows7Days
    $table24Hours = New-OrchestratorJobRunsTableHtml -Rows $rows24Hours -EmptyText 'No job execution in the last 24 hours.'
    $table7Days = New-OrchestratorJobRunsTableHtml -Rows $rows7Days -EmptyText 'No job execution in the last 7 days.'

    $body = @"
<html><body style='font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1F2937;'>
<h2>SmartInventory orchestrator execution summary</h2>
<p>Tenant <b>$(ConvertTo-HtmlText -Text $Tenant)</b> on <b>$(ConvertTo-HtmlText -Text $env:COMPUTERNAME)</b>. Generated $(ConvertTo-HtmlText -Text $Now.ToString('yyyy-MM-dd HH:mm:ss zzz')).</p>
<h3>Execution overview by job</h3>
<p>One row per job across all orchestrator servers observed during the last 7 days. Counts include retries and skipped attempts.</p>
$summaryTable
<h3>Server launch prerequisites</h3>
$(New-OrchestratorPrerequisiteSummaryHtml)
<h3>Last 24 hours</h3>
<p>$($stats24Hours.Total) execution(s): <span style='color:#107C10;font-weight:bold;'>$($stats24Hours.Success) success</span>, <span style='color:#D13438;font-weight:bold;'>$($stats24Hours.Failure) failure</span>, <span style='color:#FF8C00;font-weight:bold;'>$($stats24Hours.Warning) warning/skipped</span>.</p>
$table24Hours
<h3 style='margin-top:24px;'>Last 7 days</h3>
<p>$($stats7Days.Total) execution(s): <span style='color:#107C10;font-weight:bold;'>$($stats7Days.Success) success</span>, <span style='color:#D13438;font-weight:bold;'>$($stats7Days.Failure) failure</span>, <span style='color:#FF8C00;font-weight:bold;'>$($stats7Days.Warning) warning/skipped</span>.</p>
$table7Days
<p style='color:#5F6B7A;'>Sent by $ScriptName v$ScriptVersion.</p>
</body></html>
"@
    $subject = "[SmartM365 Orchestrator][$Tenant] Execution summary: 24h $($stats24Hours.Total) run(s)/$($stats24Hours.Failure) failure(s); 7d $($stats7Days.Total) run(s)/$($stats7Days.Failure) failure(s)"
    return [bool](Send-OrchestratorMail -Subject $subject -HtmlBody $body -DeliveryClass Report -ReportCadenceKey $(if ($Scheduled) { 'Orchestrator.Summary' }))
}

function Send-DailySummaryIfDue {
    param([Parameter(Mandatory = $true)][datetime]$Now)

    if (-not $script:Settings.SendDailySummaryEmail) { return }
    $today = $Now.ToString('yyyy-MM-dd')
    if ($script:State.LastDailySummaryDate -eq $today) { return }
    $summaryTime = $null
    try { $summaryTime = [TimeSpan]::ParseExact($script:Settings.DailySummaryTime, 'hh\:mm', [System.Globalization.CultureInfo]::InvariantCulture) }
    catch {
        Write-OrchestratorLog -Message ("Invalid DailySummaryTime '{0}'; expected HH:mm." -f $script:Settings.DailySummaryTime) -Level WARN
        return
    }
    if ($Now.TimeOfDay -lt $summaryTime) { return }

    if (Send-OrchestratorExecutionSummary -Now $Now -Scheduled) {
        $script:State.LastDailySummaryDate = $today
        Save-OrchestratorState
    }
}
# ==========================================================
# Legacy job log layout migration
# ==========================================================
function Get-OrchestratorFlatJobLogName {
    param(
        [Parameter(Mandatory = $true)][System.IO.FileInfo]$File,
        [Parameter(Mandatory = $true)][string]$LegacyJobsRoot
    )

    if ($File.Name -match '^Job-.+\.log$') { return $File.Name }

    $jobName = ''
    $serverName = [string]$env:COMPUTERNAME
    $stamp = $File.LastWriteTime.ToString('yyyyMMdd_HHmmss')
    $legacyRoot = [System.IO.Path]::GetFullPath($LegacyJobsRoot).TrimEnd('\')
    $parent = [System.IO.Path]::GetFullPath($File.DirectoryName).TrimEnd('\')
    if ($parent -ne $legacyRoot) { $jobName = $File.Directory.Name }

    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($File.Name)
    if ($baseName -match '^(?<prefix>.+)_(?<stamp>\d{8}_\d{6})$') {
        $stamp = [string]$matches['stamp']
        $prefix = [string]$matches['prefix']
        if (-not [string]::IsNullOrWhiteSpace($jobName)) {
            $jobPrefix = $jobName + '_'
            if ($prefix.StartsWith($jobPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                $candidateServer = $prefix.Substring($jobPrefix.Length)
                if (-not [string]::IsNullOrWhiteSpace($candidateServer)) { $serverName = $candidateServer }
            }
        }
        else {
            $lastUnderscore = $prefix.LastIndexOf('_')
            if ($lastUnderscore -gt 0) {
                $jobName = $prefix.Substring(0, $lastUnderscore)
                $serverName = $prefix.Substring($lastUnderscore + 1)
            }
            else {
                $jobName = $prefix
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($jobName)) { $jobName = $baseName }
    $invalidChars = [System.IO.Path]::GetInvalidFileNameChars()
    foreach ($char in $invalidChars) {
        $jobName = $jobName.Replace([string]$char, '_')
        $serverName = $serverName.Replace([string]$char, '_')
    }
    return ("Job-{0}_{1}_{2}.log" -f $jobName, $serverName, $stamp)
}

function Resolve-OrchestratorUniqueFilePath {
    param(
        [Parameter(Mandatory = $true)][string]$Folder,
        [Parameter(Mandatory = $true)][string]$FileName
    )

    $candidate = Join-Path -Path $Folder -ChildPath $FileName
    if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }

    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($FileName)
    $extension = [System.IO.Path]::GetExtension($FileName)
    for ($i = 1; $i -lt 1000; $i++) {
        $candidate = Join-Path -Path $Folder -ChildPath ("{0}_migrated{1}{2}" -f $baseName, $i, $extension)
        if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }
    }
    throw "Cannot find a unique migrated log path for $FileName in $Folder."
}

function Invoke-OrchestratorJobLogLayoutMigration {
    $legacyJobsRoot = $script:Settings.JobLogFolderPath
    if (-not (Test-Path -LiteralPath $legacyJobsRoot)) { return }

    $runningLogPaths = @{}
    if ($script:State -and $script:State.Jobs) {
        foreach ($jobName in $script:State.Jobs.Keys) {
            $jobState = $script:State.Jobs[$jobName]
            if ($jobState -and $jobState.Running -and $jobState.Running.LogPath) {
                $runningLogPaths[[System.IO.Path]::GetFullPath([string]$jobState.Running.LogPath).ToLowerInvariant()] = $true
            }
        }
    }

    $movedCount = 0
    $skippedRunningCount = 0
    $files = @(Get-ChildItem -LiteralPath $legacyJobsRoot -File -Filter '*.log' -Recurse -ErrorAction SilentlyContinue | Where-Object { [System.IO.Path]::GetFullPath($_.DirectoryName).TrimEnd('\') -ne [System.IO.Path]::GetFullPath($legacyJobsRoot).TrimEnd('\') })
    foreach ($file in $files) {
        $sourceKey = [System.IO.Path]::GetFullPath($file.FullName).ToLowerInvariant()
        if ($runningLogPaths.ContainsKey($sourceKey)) {
            $skippedRunningCount++
            continue
        }

        $targetName = Get-OrchestratorFlatJobLogName -File $file -LegacyJobsRoot $legacyJobsRoot
        $targetPath = Resolve-OrchestratorUniqueFilePath -Folder $script:Settings.JobLogFolderPath -FileName $targetName
        try {
            Move-Item -LiteralPath $file.FullName -Destination $targetPath -Force -ErrorAction Stop
            $movedCount++
            Write-OrchestratorLog -Message ("Migrated legacy job log '{0}' to '{1}'." -f $file.FullName, $targetPath)
        }
        catch {
            Write-OrchestratorLog -Message ("Failed to migrate legacy job log '{0}': {1}" -f $file.FullName, $_.Exception.Message) -Level WARN
        }
    }

    $directories = @(Get-ChildItem -LiteralPath $legacyJobsRoot -Directory -Recurse -ErrorAction SilentlyContinue | Sort-Object FullName -Descending)
    foreach ($directory in $directories) {
        try {
            if (-not @(Get-ChildItem -LiteralPath $directory.FullName -Force -ErrorAction SilentlyContinue).Count) {
                Remove-Item -LiteralPath $directory.FullName -Force -ErrorAction Stop
            }
        }
        catch { }
    }

    if ($movedCount -gt 0 -or $skippedRunningCount -gt 0) {
        Write-OrchestratorLog -Message ("Legacy job log subfolder migration completed. Moved={0}; skippedRunning={1}; jobsRoot={2}" -f $movedCount, $skippedRunningCount, $legacyJobsRoot)
    }
}
# ==========================================================
# Retention cleanup
# ==========================================================
function Invoke-RetentionCleanup {
    $targets = @(
        @{ Folder = $script:Settings.OrchestratorLogFolderPath; Filter = 'SmartM365-Inventory-Orchestrator_*.log'; Days = $script:Settings.OrchestratorLogRetentionDays; Recurse = $false },
        @{ Folder = $script:Settings.JobLogFolderPath; Filter = 'Job-*.log'; Days = $script:Settings.JobLogRetentionDays; Recurse = $false },
        @{ Folder = $script:Settings.JobLogFolderPath; Filter = 'Acceptance-*.log*'; Days = $script:Settings.JobLogRetentionDays; Recurse = $false },
        @{ Folder = $script:Settings.JobRunsFolderPath; Filter = 'Orchestrator_JobRuns_*.csv'; Days = $script:Settings.JobRunsCsvRetentionDays; Recurse = $false },
        @{ Folder = $script:Settings.OrchestratorTranscriptFolderPath; Filter = ($ScriptName + '_*.transcript.log'); Days = $script:Settings.OrchestratorTranscriptRetentionDays; Recurse = $false }
    )
    foreach ($target in $targets) {
        if ($target.Days -le 0) { continue }
        if (-not (Test-Path -LiteralPath $target.Folder)) { continue }
        $cutoff = (Get-Date).AddDays(-1 * $target.Days)
        $items = @(Get-ChildItem -Path $target.Folder -File -Filter $target.Filter -Recurse:($target.Recurse) -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $cutoff })
        foreach ($item in $items) {
            Update-OrchestratorHeartbeatDuringLongOperation
            try {
                Remove-Item -LiteralPath $item.FullName -Force -ErrorAction Stop
                Write-OrchestratorLog -Message ("Retention: removed {0}" -f $item.FullName)
            }
            catch {
                Write-OrchestratorLog -Message ("Retention: failed to remove {0}: {1}" -f $item.FullName, $_.Exception.Message) -Level WARN
            }
        }
    }
}

function Get-OrchestratorClaimOccurrenceUtc {
    # Claim files are named from their scheduled occurrence: yyyyMMddTHHmmssfffZ[.suffixes].
    param([Parameter(Mandatory = $true)][string]$FileName)

    if ($FileName -notmatch '^(\d{8}T\d{9}Z)(?:\.|$)') { return $null }
    return [datetime]::ParseExact($Matches[1], 'yyyyMMddTHHmmssfffZ', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal)
}

function Test-OrchestratorExpiredClaimRelativePath {
    param(
        [Parameter(Mandatory = $true)][string]$RelativePath,
        [Parameter(Mandatory = $true)][datetime]$CutoffUtc
    )

    if ($RelativePath -notmatch '^DATA-ALL/Orchestrator/Election/Claims/[^/]+/([^/]+)$') { return $false }
    $occurrenceUtc = Get-OrchestratorClaimOccurrenceUtc -FileName $Matches[1]
    return ($null -ne $occurrenceUtc -and $occurrenceUtc -lt $CutoffUtc)
}

function Invoke-OrchestratorClaimRetention {
    # Removes terminal occurrence claims older than ElectionClaimRetentionDays. Claims are coordination
    # state only (anti-duplicate launch, 8-day catch-up/dependency lookback, peer monitoring); run history
    # lives in the JobRuns and lifecycle CSV files. Non-terminal or still-safe claims are always kept.
    param([Parameter(Mandatory = $true)][datetime]$Now)

    $retentionDays = [int]$script:Settings.ElectionClaimRetentionDays
    if ($retentionDays -le 0) { return }
    if ($script:LastClaimRetentionRun -ne [datetime]::MinValue -and ($Now - $script:LastClaimRetentionRun).TotalMinutes -lt 60) { return }
    $script:LastClaimRetentionRun = $Now
    if (-not (Test-Path -LiteralPath $script:Settings.ElectionClaimsPath -PathType Container)) { return }

    $lockPath = Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath 'Orchestrator-ClaimRetention.lock'
    $lock = Enter-OrchestratorSharePointMirrorLock -Path $lockPath -StaleMinutes 120
    if ($null -eq $lock) { return }

    $terminalStatuses = @('Success', 'CompletedWithWarnings', 'Failed', 'TimedOut', 'Interrupted', 'Cancelled')
    $cutoffUtc = $Now.ToUniversalTime().AddDays(-1 * $retentionDays)
    $deadline = (Get-Date).AddSeconds([int]$script:Settings.ElectionClaimRetentionMaxSecondsPerRun)
    $removedClaims = 0
    $removedFiles = 0
    $removedStaleLeases = 0
    $keptActive = 0
    $keptUnreadable = 0
    $failures = 0
    $budgetExhausted = $false
    try {
        foreach ($jobFolder in @(Get-ChildItem -LiteralPath $script:Settings.ElectionClaimsPath -Directory -Force -ErrorAction Stop)) {
            if ($budgetExhausted) { break }
            $groups = @(Get-ChildItem -LiteralPath $jobFolder.FullName -File -Force -ErrorAction Stop |
                ForEach-Object {
                    $occurrenceUtc = Get-OrchestratorClaimOccurrenceUtc -FileName $_.Name
                    if ($null -ne $occurrenceUtc -and $occurrenceUtc -lt $cutoffUtc) { [pscustomobject]@{ Stamp = $_.Name.Substring(0, 19); File = $_ } }
                } |
                Group-Object -Property Stamp)

            foreach ($group in $groups) {
                Update-OrchestratorHeartbeatDuringLongOperation
                if ((Get-Date) -ge $deadline) { $budgetExhausted = $true; break }

                $claimBasePath = Join-Path -Path $jobFolder.FullName -ChildPath ($group.Name + '.json')
                if (Get-SmartM365JsonReadPath $claimBasePath -Optional) {
                    try { $claim = (Read-SmartM365JsonDocument $claimBasePath).Document }
                    catch { $keptUnreadable++; continue }
                    $safeUntilUtc = [datetime]::MaxValue
                    try { $safeUntilUtc = ([datetime]$claim.SafeUntilUtc).ToUniversalTime() } catch { $safeUntilUtc = [datetime]::MaxValue }
                    if ([string]$claim.Status -notin $terminalStatuses -or $safeUntilUtc -ge $Now.ToUniversalTime()) { $keptActive++; continue }
                }

                # Claim, expired-claim archives and transport journal of the same occurrence.
                $groupFailed = $false
                foreach ($item in @($group.Group | ForEach-Object { $_.File })) {
                    try {
                        Remove-Item -LiteralPath $item.FullName -Force -ErrorAction Stop
                        $removedFiles++
                    }
                    catch [System.Management.Automation.ItemNotFoundException] { continue }
                    catch {
                        $groupFailed = $true
                        $failures++
                        Write-OrchestratorLog -Message ("Claim retention: failed to remove {0}: {1}" -f $item.FullName, $_.Exception.Message) -Level WARN
                    }
                }
                if (-not $groupFailed) { $removedClaims++ }
            }
        }

        # Expired concurrency leases are renamed <key>.json.stale.<LeaseId>.json on takeover and
        # never read again: same retention as the claims, from their last write.
        if (-not $budgetExhausted -and (Test-Path -LiteralPath $script:Settings.ConcurrencyLeasesPath -PathType Container)) {
            $leaseCutoff = $Now.AddDays(-1 * $retentionDays)
            foreach ($item in @(Get-ChildItem -LiteralPath $script:Settings.ConcurrencyLeasesPath -File -Force -ErrorAction Stop |
                Where-Object { $_.Name -match '\.json\.stale\.[0-9a-f]{32}\.json(?:\.txt)?$' -and $_.LastWriteTime -lt $leaseCutoff })) {
                Update-OrchestratorHeartbeatDuringLongOperation
                if ((Get-Date) -ge $deadline) { $budgetExhausted = $true; break }
                try {
                    Remove-Item -LiteralPath $item.FullName -Force -ErrorAction Stop
                    $removedStaleLeases++
                }
                catch [System.Management.Automation.ItemNotFoundException] { continue }
                catch {
                    $failures++
                    Write-OrchestratorLog -Message ("Claim retention: failed to remove expired lease archive {0}: {1}" -f $item.FullName, $_.Exception.Message) -Level WARN
                }
            }
        }
    }
    catch {
        Write-OrchestratorLog -Message ("Claim retention stopped safely without further deletion: {0}" -f $_.Exception.Message) -Level ERROR
    }
    finally {
        Exit-OrchestratorSharePointMirrorLock -LockStream $lock -Path $lockPath
    }

    if ($removedFiles -gt 0 -or $removedStaleLeases -gt 0 -or $keptActive -gt 0 -or $keptUnreadable -gt 0 -or $failures -gt 0 -or $budgetExhausted) {
        $level = if ($failures -gt 0 -or $keptUnreadable -gt 0) { 'WARN' } else { 'INFO' }
        Write-OrchestratorLog -Message ("Claim retention ({0} days, cutoff {1}): occurrences removed={2}; files removed={3}; expired lease archives removed={4}; kept non-terminal/still-safe={5}; kept unreadable={6}; failures={7}; budget exhausted={8}." -f $retentionDays, $cutoffUtc.ToString('o'), $removedClaims, $removedFiles, $removedStaleLeases, $keptActive, $keptUnreadable, $failures, $budgetExhausted) -Level $level
    }
}

function Invoke-OrchestratorPipelineRunArchive {
    # Once per hour and under a shared lock (one server at a time), moves pipeline requests ended
    # more than PipelineRunArchiveDays ago to PipelineRuns-Archive and purges archived requests
    # older than PipelineRunArchiveRetentionDays. Residents then stop re-reading old requests.
    param([Parameter(Mandatory = $true)][datetime]$Now)

    if ([int]$script:Settings.PipelineRunArchiveDays -le 0) { return }
    if ($script:LastPipelineRunArchiveRun -ne [datetime]::MinValue -and ($Now - $script:LastPipelineRunArchiveRun).TotalMinutes -lt 60) { return }
    $script:LastPipelineRunArchiveRun = $Now
    if (-not (Test-Path -LiteralPath $script:Settings.PipelineRunsFolderPath -PathType Container)) { return }

    $lockPath = Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath 'Orchestrator-PipelineRunArchive.lock'
    $lock = Enter-OrchestratorSharePointMirrorLock -Path $lockPath -StaleMinutes 120
    if ($null -eq $lock) { return }
    try {
        $result = Move-SmartM365OrchestratorPipelineRunsToArchive -SharedDataFolderPath $script:Settings.SharedDataFolderPath -ArchiveAfterDays ([int]$script:Settings.PipelineRunArchiveDays) -RetentionDays ([int]$script:Settings.PipelineRunArchiveRetentionDays) -NowUtc $Now.ToUniversalTime() -DeadlineUtc ([datetime]::UtcNow.AddSeconds([int]$script:Settings.ElectionClaimRetentionMaxSecondsPerRun)) -OnProgress { Update-OrchestratorHeartbeatDuringLongOperation }
    }
    catch {
        Write-OrchestratorLog -Message ("Pipeline request archiving stopped safely: {0}" -f $_.Exception.Message) -Level ERROR
        return
    }
    finally {
        Exit-OrchestratorSharePointMirrorLock -LockStream $lock -Path $lockPath
    }
    # Once per message and process: a request kept for the same reason is not reported every hour.
    foreach ($message in @($result.Messages)) { Write-OrchestratorRuntimeUpdateWarning -Key ("pipeline-archive:{0}" -f $message) -Message ("Pipeline request archiving: {0}" -f $message) -Now $Now }
    if ($result.Archived -gt 0 -or $result.Purged -gt 0 -or $result.BudgetExhausted) {
        $level = if ($result.Failures -gt 0) { 'WARN' } else { 'INFO' }
        Write-OrchestratorLog -Message ("Pipeline request archiving (after {0} days, purge after {1} days): archived={2}; purged={3}; kept active={4}; kept recent={5}; kept unreadable={6}; failures={7}; budget exhausted={8}." -f $script:Settings.PipelineRunArchiveDays, $script:Settings.PipelineRunArchiveRetentionDays, $result.Archived, $result.Purged, $result.KeptActive, $result.KeptRecent, $result.KeptUnreadable, $result.Failures, $result.BudgetExhausted) -Level $level
    }
}

function Invoke-OrchestratorMailHtmlRetention {
    # Once per hour and under a shared lock (one server at a time), removes the mail HTML copies
    # (*.htm, written by the common mail helper next to each script log) older than
    # MailHtmlCopyRetentionHours anywhere under LOG-ALL, for every script. The GUI only lists the
    # last 24 hours, and SharePoint copies were uploaded directly (no mirror state): a local
    # removal never deletes a remote copy. Links are not followed.
    param([Parameter(Mandatory = $true)][datetime]$Now)

    $hours = [int]$script:Settings.MailHtmlCopyRetentionHours
    $root = [string]$script:Settings.LogAllRootPath
    if ($hours -le 0 -or [string]::IsNullOrWhiteSpace($root)) { return }
    if ($script:LastMailHtmlRetentionRun -ne [datetime]::MinValue -and ($Now - $script:LastMailHtmlRetentionRun).TotalMinutes -lt 60) { return }
    $script:LastMailHtmlRetentionRun = $Now
    if (-not (Test-Path -LiteralPath $root -PathType Container)) { return }

    $lockPath = Join-Path -Path $script:Settings.SharedDataFolderPath -ChildPath 'Orchestrator-MailHtmlRetention.lock'
    $lock = Enter-OrchestratorSharePointMirrorLock -Path $lockPath -StaleMinutes 120
    if ($null -eq $lock) { return }
    $cutoff = $Now.AddHours(-1 * $hours)
    $deadline = (Get-Date).AddSeconds([int]$script:Settings.ElectionClaimRetentionMaxSecondsPerRun)
    $removed = 0
    $failures = 0
    $budgetExhausted = $false
    try {
        $options = [IO.EnumerationOptions]::new()
        $options.RecurseSubdirectories = $true
        $options.IgnoreInaccessible = $true
        $options.AttributesToSkip = [IO.FileAttributes]::ReparsePoint
        # Lazy enumeration: the heartbeat and the time budget apply while the share is walked.
        foreach ($path in [IO.Directory]::EnumerateFiles($root, '*.htm', $options)) {
            Update-OrchestratorHeartbeatDuringLongOperation
            if ((Get-Date) -ge $deadline) { $budgetExhausted = $true; break }
            if (-not [IO.Path]::GetExtension($path).Equals('.htm', [StringComparison]::OrdinalIgnoreCase)) { continue }
            try {
                if ([IO.File]::GetLastWriteTime($path) -ge $cutoff) { continue }
                [IO.File]::Delete($path)
                $removed++
            }
            catch {
                $failures++
                Write-OrchestratorRuntimeUpdateWarning -Key ("mail-html-retention:{0}" -f $path) -Message ("Mail HTML copy retention: failed to remove {0}: {1}" -f $path, $_.Exception.Message) -Now $Now
            }
        }
    }
    catch {
        Write-OrchestratorLog -Message ("Mail HTML copy retention stopped safely: {0}" -f $_.Exception.Message) -Level ERROR
    }
    finally {
        Exit-OrchestratorSharePointMirrorLock -LockStream $lock -Path $lockPath
    }
    if ($removed -gt 0 -or $failures -gt 0 -or $budgetExhausted) {
        $level = if ($failures -gt 0) { 'WARN' } else { 'INFO' }
        Write-OrchestratorLog -Message ("Mail HTML copy retention ({0} h, LOG-ALL): removed={1}; failures={2}; budget exhausted={3}." -f $hours, $removed, $failures, $budgetExhausted) -Level $level
    }
}

# ==========================================================
# Dry run plan
# ==========================================================
function Show-DryRunPlan {
    $now = Get-Date
    Write-OrchestratorLog -Message ("Dry run: planned occurrences from {0} to {1}." -f $now.ToString('yyyy-MM-dd HH:mm'), $now.AddHours(24).ToString('yyyy-MM-dd HH:mm'))
    foreach ($job in $script:Manifest.OrderedJobs) {
        $schedule = $job.Schedule
        $scheduleText = ''
        if ($schedule.Type -eq 'Daily') { $scheduleText = 'Daily at ' + ($schedule.Times -join ', ') }
        else { $scheduleText = 'Weekly on ' + ($schedule.DaysOfWeek -join ', ') + ' at ' + ($schedule.Times -join ', ') }
        $flags = @()
        if (-not $job.Enabled) { $flags += 'disabled' }
        if (-not (Test-JobSelected -JobName $job.Name)) { $flags += 'filtered out by -Only/-Skip' }
        if ($job.DependsOn.Count -gt 0) { $flags += ('depends on ' + ($job.DependsOn -join ', ')) }
        if ($job.PowerShellEdition -eq 'WindowsPowerShell') { $flags += 'WindowsPowerShell' }
        if ($null -ne (Get-OrchestratorJobLaunchDefinition -Job $job)) { $flags += 'catalog engine' }
        elseif ($job.PSObject.Properties['LauncherPath'] -and -not [string]::IsNullOrWhiteSpace([string]$job.LauncherPath)) { $flags += ('launcher ' + [string]$job.LauncherPath + ' (deprecated)') }
        if ($job.AssignmentMode -eq 'Manual') { $flags += 'manual; schedule disabled by assignment policy' }
        elseif (-not (Test-OrchestratorLocalServerActive)) { $flags += 'server inactive; no job is launched here' }
        elseif (-not (Test-JobAllowedOnServer -Job $job)) { $flags += ('not owned on this server; elected/pinned owner: ' + (Get-ElectedJobOwner -JobName $job.Name)) }
        $flagText = ''
        if ($flags.Count -gt 0) { $flagText = ' [' + ($flags -join '; ') + ']' }
        Write-OrchestratorLog -Message ("Job {0} (group {1}): {2}; policy {3}; timeout {4} min; retries {5}{6}" -f $job.Name, $job.Group, $scheduleText, $schedule.MissedRunPolicy, $job.TimeoutMinutes, $job.MaxRetries, $flagText)

        if (-not $job.Enabled -or -not (Test-JobSelected -JobName $job.Name) -or -not (Test-JobAllowedOnServer -Job $job)) { continue }
        $state = $null
        if ($script:State.Jobs.ContainsKey($job.Name)) { $state = $script:State.Jobs[$job.Name] }
        if ($null -ne $state) {
            $lastOccurrence = ConvertFrom-StateTime -Text ([string]$state.LastScheduledOccurrence)
            $due = Get-DueOccurrence -Job $job -LastOccurrence $lastOccurrence -Now $now
            if ($null -ne $due) {
                if ($schedule.MissedRunPolicy -eq 'RunOnce') {
                    Write-OrchestratorLog -Message ("  Catch-up: missed occurrence {0} would run once at startup (MissedRunPolicy=RunOnce)." -f $due.ToString('yyyy-MM-dd HH:mm'))
                }
                else {
                    Write-OrchestratorLog -Message ("  Catch-up: missed occurrence {0} would be skipped (MissedRunPolicy=Skip)." -f $due.ToString('yyyy-MM-dd HH:mm'))
                }
            }
            if ($null -ne $state.Running) {
                Write-OrchestratorLog -Message ("  State: job recorded as Running (PID {0}); a real start would try to re-adopt it." -f $state.Running.Pid)
            }
        }
        $upcoming = Get-JobOccurrencesInWindow -Job $job -WindowStart $now -WindowEnd $now.AddHours(24)
        if ($upcoming.Count -eq 0) {
            Write-OrchestratorLog -Message "  Next 24h: no occurrence."
        }
        else {
            Write-OrchestratorLog -Message ("  Next 24h: {0}" -f (($upcoming | ForEach-Object { $_.ToString('yyyy-MM-dd HH:mm') }) -join ', '))
        }
    }
    Write-OrchestratorLog -Message "Dry run complete; nothing was launched."
}

# ==========================================================
# Initialization
# ==========================================================
function Set-OrchestratorCentralClusterSettings {
    param([Parameter(Mandatory = $true)]$ClusterDocument)

    $validation = Test-SmartM365OrchestratorClusterDocument -Document $ClusterDocument
    if (-not $validation.Valid) {
        throw "Invalid central cluster configuration: $($validation.Errors -join '; ')"
    }

    $expectedServers = @($ClusterDocument.ExpectedOrchestratorServers | ForEach-Object { ([string]$_).Trim().ToUpperInvariant() } | Where-Object { $_ } | Sort-Object -Unique)
    $weights = ConvertTo-SmartM365OrchestratorHashtable -InputObject $ClusterDocument.ElectionWeightsByServer
    $policiesRaw = ConvertTo-SmartM365OrchestratorHashtable -InputObject $ClusterDocument.ServerJobPolicies
    $policies = @{}
    foreach ($serverName in @($policiesRaw.Keys)) {
        $normalizedServerName = ([string]$serverName).Trim().ToUpperInvariant()
        $policies[$normalizedServerName] = @{
            OnlyJobsRequiring = @($policiesRaw[$serverName].OnlyJobsRequiring | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ } | Sort-Object -Unique)
        }
    }

    $previousLocalState = Get-OrchestratorLocalServerState
    $previousStates = if ($script:Settings.ServerStates -is [hashtable]) { $script:Settings.ServerStates } else { @{} }
    $serverStates = Get-SmartM365OrchestratorServerStateTable -ClusterDocument $ClusterDocument
    $script:Settings.ExpectedOrchestratorServers = $expectedServers
    $script:Settings.ServerJobPolicies = $policies
    $script:Settings.ServerStates = $serverStates
    $script:Settings.ServerStatesExplicit = [bool]($ClusterDocument.PSObject.Properties['ServerStates'] -and $null -ne $ClusterDocument.ServerStates)
    $changedStates = @($serverStates.Keys | Sort-Object | Where-Object { $previousStates.Count -gt 0 -and [string]$previousStates[$_] -ne [string]$serverStates[$_] } | ForEach-Object { '{0}={1}' -f $_, $serverStates[$_] })
    if ($changedStates.Count -gt 0 -and $script:LogReady) {
        Write-OrchestratorLog -Message ("Server state changed in the cluster configuration: {0}; the election plan is rebalanced." -f ($changedStates -join ', '))
    }
    $newLocalState = Get-OrchestratorLocalServerState
    if ($newLocalState -ne $previousLocalState -and $previousStates.Count -gt 0) {
        # Republish the capabilities at once so every scheduler sees the new state, then rebalance.
        $script:LastCapabilityRefreshUtc = [datetime]::MinValue
        $script:ElectionRebalanceRequested = $true
        if ($script:LogReady) {
            if ($newLocalState -eq 'Active') { Write-OrchestratorLog -Message ("Server {0} is now Active: it can take jobs again." -f $env:COMPUTERNAME) }
            else { Write-OrchestratorLog -Message ("Server {0} is now Inactive: no new job will be launched; jobs already running finish normally." -f $env:COMPUTERNAME) -Level WARN }
        }
    }
    $localServerName = ([string]$env:COMPUTERNAME).ToUpperInvariant()
    $script:Settings.ElectionWeight = if ($weights.ContainsKey($localServerName)) { [math]::Max(0.1, [double]$weights[$localServerName]) } else { 1.0 }

    $mapping = [ordered]@{
        PeerMonitoringEnabled = 'Boolean'
        PeerJobMonitoringEnabled = 'Boolean'
        PeerMonitoringCheckIntervalSeconds = 'Int32'
        PeerHeartbeatStaleMinutes = 'Int32'
        PeerMonitoringConfirmationChecks = 'Int32'
        PeerJobStartGraceMinutes = 'Int32'
        PeerRecycleGraceMinutes = 'Int32'
        ElectionServerExclusionMinutes = 'Int32'
        PeerAlertReminderMinutes = 'Int32'
        PeerAlertMailRetryMinutes = 'Int32'
        PeerRecoveryEmailEnabled = 'Boolean'
        DiskSpaceGuardEnabled = 'Boolean'
        DiskSpaceBlockFreePercent = 'Int32'
        DiskSpaceResumeFreePercent = 'Int32'
        DiskSpaceWarningFreePercent = 'Int32'
        DiskSpaceCheckMinutes = 'Int32'
        DiskSpaceCheckTimeoutSeconds = 'Int32'
        DiskSpaceAlertRepeatHours = 'Int32'
        AcceptanceDailyEnabled = 'Boolean'
        AcceptanceDailyTime = 'String'
    }
    foreach ($propertyName in $mapping.Keys) {
        if (-not $ClusterDocument.PSObject.Properties[$propertyName]) { continue }
        if ($mapping[$propertyName] -eq 'Boolean') {
            $script:Settings.$propertyName = [bool]$ClusterDocument.$propertyName
        }
        elseif ($mapping[$propertyName] -eq 'String') {
            $script:Settings.$propertyName = ([string]$ClusterDocument.$propertyName).Trim()
        }
        else {
            $script:Settings.$propertyName = [math]::Max(1, [int]$ClusterDocument.$propertyName)
        }
    }
}

function Update-OrchestratorCentralConfigurationIfChanged {
    if (-not $script:Settings.CentralConfigurationEnabled) { return }
    try {
        $snapshot = Get-SmartM365OrchestratorConfigurationSnapshot -SharedDataFolderPath $script:Settings.SharedDataFolderPath
        if ($snapshot.ClusterHash -ne $script:CentralClusterHash) {
            Set-OrchestratorCentralClusterSettings -ClusterDocument $snapshot.Cluster
            $script:CentralClusterHash = $snapshot.ClusterHash
            $script:LastElectionPlanRefreshUtc = [datetime]::MinValue
            $script:ElectionRebalanceRequested = $true
            if ($script:LogReady) {
                Write-OrchestratorLog -Message ("Central cluster configuration reloaded: {0} expected server(s)." -f @($script:Settings.ExpectedOrchestratorServers).Count)
            }
        }
    }
    catch {
        if ($script:LogReady) {
            Write-OrchestratorLog -Message ("Central cluster configuration reload rejected; the last valid cluster settings stay in effect. {0}" -f $_.Exception.Message) -Level ERROR
        }
        else {
            throw
        }
    }
}
$script:LogReady = $false
$script:LockOwned = $false
$script:RunningJobs = @{}
$script:MaintenanceControl = $null
$script:MaintenanceHealthy = $false
$script:MaintenanceError = ''
$script:ForcedPending = @()
$script:PipelinePending = @{}
# Job names of each active pipeline request, to tell request dependencies from external ones.
$script:PipelineBatchJobNames = @{}
# Request jobs waiting for dependencies on this server: BatchId, FirstSeen and the wait text.
$script:PipelineWaitState = @{}
# Last known reason why a dependency is not ready (operator text, read by the wait text).
$script:DependencyWaitReason = @{}
# OS, CPU, memory and system drive, read once at startup and published in the heartbeat.
$script:SystemInfo = $null
# Last disk space decision for the DATA share (persisted in the state to keep the pause across recycles).
$script:DiskSpaceGuard = $null
$script:LastDiskSpaceCheckAt = [datetime]::MinValue
$script:AcceptanceDailyStartupChecked = $false
$script:DiskSpaceDeferredForced = @{}
# CPU and memory use sampled every 5 minutes; samples older than 12 hours are not kept.
$script:ResourceSamples = [System.Collections.Generic.List[object]]::new()
$script:LastResourceSampleAt = [datetime]::MinValue
$script:ResourceSampleMinutes = 5
# Stalled-job check interval for each running job (log size and process tree CPU).
$script:JobActivityCheckSeconds = 60
# A failed elected job's retry is offered to the other eligible servers first; the failing
# server runs it itself only this long after RetryDelaySeconds if nobody took it.
$script:RetryHandoffGraceSeconds = 120
$script:ResourceRetentionHours = 12
$script:SmtpEndpoint = ''
$script:Manifest = $null
$script:State = $null
$script:DependencyWaitLogState = @{}
$script:SharePointUploadedFileState = @{}
$script:SharePointEnsuredFolderState = @{}
$script:SharePointTokenPausedUntilUtc = [datetime]::MinValue
$script:SharePointTokenPauseMinutes = 15
$script:SharePointTokenPausedSkips = 0
$script:SharePointTokenPrecheckWarned = $false
$script:LastSharePointUploadAttempt = [datetime]::MinValue
$script:LastHeartbeatLogTime = [datetime]::MinValue
$script:LastLongOperationHeartbeat = [datetime]::MinValue
# Published in the heartbeat: Starting (lock held, re-adoption pending), Running (tick loop), Recycling (planned exit).
$script:HeartbeatLifecycle = 'Starting'
$script:LastClaimRetentionRun = [datetime]::MinValue
$script:LastPipelineRunArchiveRun = [datetime]::MinValue
$script:LastMailHtmlRetentionRun = [datetime]::MinValue
$script:TranscriptStarted = $false
$script:DependencyFreshCache = @{}
$script:FormerJobNamesByJob = $null
$script:LastPeerMonitoringCheckTime = [datetime]::MinValue
$script:LastSharePointConfigWarningKey = ''
$script:LastRuntimeUpdateCheckUtc = [datetime]::MinValue
$script:RuntimeUpdateCandidateIdentity = ''
$script:RuntimeUpdateCandidateStableCount = 0
$script:RuntimeUpdateWarnings = @{}
$script:RuntimeUpdateBaseline = $null
$script:LastRuntimeUpdateMailIdentity = ''
$script:StatePersistenceHealthy = $true
$script:StatePersistenceFailureCount = 0
$script:StatePersistenceLastError = ''
$script:LastStatePersistenceWarningUtc = [datetime]::MinValue
$script:ServerCapabilities = $null
$script:ServerStatesMigration = $null
$script:InactiveSummaryLogged = $false
$script:ServerCapabilitiesBase = $null
$script:PrerequisiteCache = @{}
$script:PrerequisiteBlockedOccurrences = @{}
$script:LastCertificateReadiness = $null
$script:ElectionPlan = $null
# Last plan read from the share and last good capability/heartbeat per server (election hysteresis, 1.5.79).
$script:LastReadElectionPlan = $null
$script:SharedElectionPlanReadFailed = $false
$script:LiveCapabilityCache = @{}
$script:ElectedOwnershipSince = @{}
$script:LastCapabilityRefreshUtc = [datetime]::MinValue
$script:CapabilityFailureRetryMinutes = 0
$script:LastElectionPlanRefreshUtc = [datetime]::MinValue
$script:ElectionRebalanceRequested = $false
$script:CentralClusterHash = ''
try {
    $tenantContextPath = Find-SmartM365TenantContextPath
    $coreModulePath = Find-SmartM365CoreModulePath
    Import-Module -Name $coreModulePath -MinimumVersion '1.0.132' -Force -ErrorAction Stop
    . (Join-Path (Split-Path $coreModulePath -Parent) 'SmartM365-SharePointUploadPolicy.ps1')
    $distributedModulePath = Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.Orchestrator.Distributed.psm1'
    Import-Module -Name $distributedModulePath -Force -ErrorAction Stop
    $managementModulePath = Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.Orchestrator.Management.psm1'
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.Orchestrator.Maintenance.psm1') -ErrorAction Stop
    Import-Module -Name $managementModulePath -Force -ErrorAction Stop
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.Orchestrator.JobStop.psm1') -Force -ErrorAction Stop
    $pipelineModulePath = Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.Orchestrator.Pipeline.psm1'
    Import-Module -Name $pipelineModulePath -Force -ErrorAction Stop
    $script:LaunchModulePath = Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.Inventory.Launch.psm1'
    Import-Module -Name $script:LaunchModulePath -Force -ErrorAction Stop
    . $tenantContextPath
    $script:SmartM365EffectiveConfig = Initialize-SmartM365TenantContext -Tenant $Tenant -StartPath $PSScriptRoot
    $localConfig = Get-SmartM365ScriptLocalConfig
    $script:OrchestratorLocalConfig = $localConfig
    $orchestratorLegacyUpload = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'EnableSharePointUpload' -DefaultValue ([bool]$global:EnableSharePointUpload)
    $orchestratorUploadPolicies = Resolve-SmartM365CollectorUploadPolicies -LocalConfig $localConfig -GlobalConfig $script:SmartM365EffectiveConfig -LegacyEnabled $orchestratorLegacyUpload -ExternalActionsAllowed $true

    $script:SmartInventoryRoot = Split-Path -Path $PSScriptRoot -Parent

    $dataFolder = Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'OrchestratorDataFolderPath' -DefaultValue (Join-Path -Path $PSScriptRoot -ChildPath 'Output')
    $logFolder = Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'OrchestratorLogFolderPath' -DefaultValue (Join-Path -Path $dataFolder -ChildPath 'Logs')

    $sharedDataFolder = $dataFolder
    if ((Split-Path -Path $sharedDataFolder -Leaf) -eq $env:COMPUTERNAME) {
        $sharedDataFolder = Split-Path -Path $sharedDataFolder -Parent
    }

    # Per-server isolation: DataAllRootPath/LogAllRootPath may be a UNC share used by
    # several orchestrator servers. State, lock, heartbeat, job-runs CSVs and logs are
    # therefore suffixed with the local computer name so instances never collide.
    if ((Split-Path -Path $dataFolder -Leaf) -ne $env:COMPUTERNAME) { $dataFolder = Join-Path -Path $dataFolder -ChildPath $env:COMPUTERNAME }
    if ((Split-Path -Path $logFolder -Leaf) -ne $env:COMPUTERNAME) { $logFolder = Join-Path -Path $logFolder -ChildPath $env:COMPUTERNAME }

    $effectiveMaxConcurrency = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'MaxConcurrency' -DefaultValue 2
    $maxConcurrencyByServer = Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'MaxConcurrencyByServer' -DefaultValue $null
    if ($null -ne $maxConcurrencyByServer -and $maxConcurrencyByServer.PSObject.Properties[$env:COMPUTERNAME]) {
        $serverMaxConcurrency = [int]$maxConcurrencyByServer.PSObject.Properties[$env:COMPUTERNAME].Value
        if ($serverMaxConcurrency -gt 0) { $effectiveMaxConcurrency = $serverMaxConcurrency }
    }
    if ($MaxConcurrency -gt 0) { $effectiveMaxConcurrency = $MaxConcurrency }
    $effectiveMaxLifetimeHours = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'MaxLifetimeHours' -DefaultValue 24
    if ($MaxLifetimeHours -gt 0) { $effectiveMaxLifetimeHours = $MaxLifetimeHours }

    $effectiveManifestPath = ConvertTo-SmartM365InventoryConfigLocation -Path (Join-Path -Path $PSScriptRoot -ChildPath 'Orchestrator-Jobs.json')
    if (-not [string]::IsNullOrWhiteSpace($JobsManifestPath)) { $effectiveManifestPath = $JobsManifestPath }
    $effectiveStatePath = Join-Path -Path $dataFolder -ChildPath 'Orchestrator-State.json'
    if (-not [string]::IsNullOrWhiteSpace($StatePath)) { $effectiveStatePath = $StatePath }

    $mailFrom = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'From' -DefaultValue '')
    $mailTo = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'To' -DefaultValue '')
    $errorMailTo = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'ErrorMailTo' -DefaultValue '')
    if ([string]::IsNullOrWhiteSpace($mailTo)) { $mailTo = $errorMailTo }
    if ([string]::IsNullOrWhiteSpace($errorMailTo)) { $errorMailTo = $mailTo }
    $smtpServer = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'SmtpServer' -DefaultValue '')
    $sendMailMode = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'SendMailMode' -DefaultValue '')
    if ([string]::IsNullOrWhiteSpace($sendMailMode)) { $sendMailMode = if ([string]::IsNullOrWhiteSpace($smtpServer)) { 'Graph' } else { 'SMTP' } }
    $sendMailMode = $sendMailMode.Trim()
    if ($sendMailMode -notin @('Graph', 'SMTP', 'Both')) { $sendMailMode = 'Graph' }

    $global:AppId = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'AppId' -DefaultValue '')
    $global:TenantId = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'TenantId' -DefaultValue '')
    $global:Thumb = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'Thumb' -DefaultValue '')
    $global:Thumbprint = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'Thumbprint' -DefaultValue $global:Thumb)
    $exchangeOnlineOrganization = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'ExchangeOnlineOrganization' -DefaultValue (Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'OrgDomain' -DefaultValue ''))

    $mailConfigIssues = @()
    if ([string]::IsNullOrWhiteSpace($mailFrom)) { $mailConfigIssues += 'From missing' }
    if ([string]::IsNullOrWhiteSpace($mailTo)) { $mailConfigIssues += 'To/ErrorMailTo missing' }
    $canGraphMail = -not [string]::IsNullOrWhiteSpace($global:AppId) -and -not [string]::IsNullOrWhiteSpace($global:TenantId) -and -not [string]::IsNullOrWhiteSpace($global:Thumbprint)
    $canSmtpMail = -not [string]::IsNullOrWhiteSpace($smtpServer)
    if ($sendMailMode -eq 'Graph' -and -not $canGraphMail) { $mailConfigIssues += 'Graph app auth missing (AppId/TenantId/Thumbprint)' }
    if ($sendMailMode -eq 'SMTP' -and -not $canSmtpMail) { $mailConfigIssues += 'SmtpServer missing for SMTP mode' }
    if ($sendMailMode -eq 'Both' -and -not ($canGraphMail -or $canSmtpMail)) { $mailConfigIssues += 'Graph app auth and SMTP fallback missing' }
    $mailConfigIssueText = if ($mailConfigIssues.Count -gt 0) { $mailConfigIssues -join '; ' } else { '' }
    $authenticodeValidationEnabled = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'AuthenticodeValidationEnabled' -DefaultValue $false
    $authenticodeValidationMode = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'AuthenticodeValidationMode' -DefaultValue 'Audit')
    if ($authenticodeValidationMode -notin @('Audit', 'Enforce')) { $authenticodeValidationMode = 'Audit' }
    $authenticodeAllowedThumbprints = @(ConvertTo-OrchestratorStringList -Value (Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'AuthenticodeAllowedThumbprints' -DefaultValue @()) | ForEach-Object { $_.Replace(' ', '').ToUpperInvariant() } | Where-Object { $_ })
    $authenticodeCheckCoreModule = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'AuthenticodeCheckCoreModule' -DefaultValue $true
    $authenticodeCheckWindowsPowerShellModule = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'AuthenticodeCheckWindowsPowerShellModule' -DefaultValue $true
    $authenticodeInstallTrustedCertificates = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'AuthenticodeInstallTrustedCertificates' -DefaultValue $false
    $authenticodeTrustedCertificatePaths = @(ConvertTo-OrchestratorStringList -Value (Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'AuthenticodeTrustedCertificatePaths' -DefaultValue @()))
    $authenticodeInstallTrustedRoot = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'AuthenticodeInstallTrustedRoot' -DefaultValue $true
    $authenticodeInstallTrustedPublisher = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'AuthenticodeInstallTrustedPublisher' -DefaultValue $true
    $autoRecycleOnRuntimeUpdate = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'AutoRecycleOnRuntimeUpdate' -DefaultValue $true
    $monitorCoreModuleVersion = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'MonitorCoreModuleVersion' -DefaultValue $true
    $sendRuntimeUpdateEmail = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'SendRuntimeUpdateEmail' -DefaultValue $true
    $centralConfigurationEnabled = (Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'CentralConfigurationEnabled' -DefaultValue $true) -and [string]::IsNullOrWhiteSpace($JobsManifestPath)
    $capabilityProbeMode = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'CapabilityProbeMode' -DefaultValue 'ReadOnly')
    if ($capabilityProbeMode -notin @('Static', 'ReadOnly')) { throw "CapabilityProbeMode must be 'Static' or 'ReadOnly'." }

    # AllowedServers remains the default only for Legacy jobs; Elected jobs use the shared plan.
    # Accepts a JSON array or a comma/semicolon separated string.
    $allowedServersRaw = Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'AllowedServers' -DefaultValue @()
    $defaultAllowedServers = @()
    if ($null -ne $allowedServersRaw) {
        if ($allowedServersRaw -is [string]) { $defaultAllowedServers = @($allowedServersRaw -split '[;,]') }
        else { $defaultAllowedServers = @($allowedServersRaw) }
        $defaultAllowedServers = @($defaultAllowedServers | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
    }

    $expectedServersRaw = Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'ExpectedOrchestratorServers' -DefaultValue @()
    $expectedOrchestratorServers = @(ConvertTo-OrchestratorStringList -Value $expectedServersRaw | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ } | Sort-Object -Unique)
    if ($expectedOrchestratorServers.Count -eq 0) {
        $expectedOrchestratorServers = @($defaultAllowedServers | Sort-Object -Unique)
    }
    $peerMonitoringEnabled = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'PeerMonitoringEnabled' -DefaultValue $true
    $peerJobMonitoringEnabled = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'PeerJobMonitoringEnabled' -DefaultValue $true
    $electionWeight = [math]::Max(0.1, [double](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'ElectionWeight' -DefaultValue 1.0))
    $electionWeightsByServer = Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'ElectionWeightsByServer' -DefaultValue $null
    if ($null -ne $electionWeightsByServer -and $electionWeightsByServer.PSObject.Properties[$env:COMPUTERNAME]) {
        $serverWeight = [double]$electionWeightsByServer.PSObject.Properties[$env:COMPUTERNAME].Value
        if ($serverWeight -gt 0) { $electionWeight = $serverWeight }
    }
    $serverJobPolicies = @{}
    $serverJobPoliciesRaw = Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'ServerJobPolicies' -DefaultValue $null
    if ($null -ne $serverJobPoliciesRaw) {
        $validJobPolicyCapabilities = @('SharedRuntime', 'Graph', 'EXO', 'AD', 'ExchangeOnPrem', 'SharePointOnPrem', 'TeamsPowerShell', 'Adaxes', 'Python')
        foreach ($serverPolicyProperty in @($serverJobPoliciesRaw.PSObject.Properties)) {
            $serverPolicyName = ([string]$serverPolicyProperty.Name).Trim().ToUpperInvariant()
            if ([string]::IsNullOrWhiteSpace($serverPolicyName)) { throw 'ServerJobPolicies contains an empty server name.' }
            $serverPolicyValue = $serverPolicyProperty.Value
            if ($null -eq $serverPolicyValue -or -not $serverPolicyValue.PSObject.Properties['OnlyJobsRequiring']) {
                throw "ServerJobPolicies.$serverPolicyName must define OnlyJobsRequiring."
            }
            $onlyJobsRequiring = @(ConvertTo-OrchestratorStringList -Value $serverPolicyValue.OnlyJobsRequiring | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ } | Sort-Object -Unique)
            if ($onlyJobsRequiring.Count -eq 0) { throw "ServerJobPolicies.$serverPolicyName.OnlyJobsRequiring must contain at least one capability." }
            foreach ($requiredCapability in $onlyJobsRequiring) {
                if ($requiredCapability -notin $validJobPolicyCapabilities) {
                    throw "ServerJobPolicies.$serverPolicyName.OnlyJobsRequiring contains unknown capability '$requiredCapability'."
                }
            }
            $serverJobPolicies[$serverPolicyName] = @{ OnlyJobsRequiring = $onlyJobsRequiring }
        }
    }

    # JobMailMode is intentionally a dedicated key: the ecosystem-wide SendMailMode key
    # carries the mail transport (Graph/SMTP/Both), not a notification policy.
    $jobMailMode = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'JobMailMode' -DefaultValue 'OnError')
    if ($jobMailMode -notin @('Always', 'OnError', 'Never')) {
        Write-Host ("Invalid JobMailMode '{0}'; falling back to OnError." -f $jobMailMode) -ForegroundColor Yellow
        $jobMailMode = 'OnError'
    }

    $script:Settings = [pscustomobject]@{
        SharedDataFolderPath = $sharedDataFolder
        OrchestratorDataFolderPath = $dataFolder
        OrchestratorLogFolderPath = $logFolder
        JobLogFolderPath = (Join-Path -Path $logFolder -ChildPath 'Jobs')
        JobRunsFolderPath = (Join-Path -Path $dataFolder -ChildPath 'JobRuns')
        OrchestratorRunsCsvPath = (Join-Path -Path $sharedDataFolder -ChildPath 'Orchestrator_Runs.csv')
        DistributedModulePath = $distributedModulePath
        ManagementModulePath = $managementModulePath
        PipelineModulePath = $pipelineModulePath
        CentralConfigurationEnabled = $centralConfigurationEnabled
        CentralClusterPath = ''
        CentralVersionsFolderPath = ''
        CentralAuditPath = ''
        ElectionFolderPath = (Join-Path -Path $sharedDataFolder -ChildPath 'Election')
        ElectionClaimsPath = (Join-Path -Path $sharedDataFolder -ChildPath 'Election\Claims')
        ConcurrencyLeasesPath = (Join-Path -Path $sharedDataFolder -ChildPath 'Election\Concurrency')
        PipelineRunsFolderPath = (Join-Path -Path $sharedDataFolder -ChildPath 'PipelineRuns')
        PipelineRunsArchiveFolderPath = (Join-Path -Path $sharedDataFolder -ChildPath 'PipelineRuns-Archive')
        SharePointMirrorStatePath = (Join-Path -Path $sharedDataFolder -ChildPath 'Orchestrator-SharePointMirrorState.json')
        SharePointMirrorLockPath = (Join-Path -Path $sharedDataFolder -ChildPath 'Orchestrator-SharePointMirror.lock')
        ElectionPlanPath = (Join-Path -Path $sharedDataFolder -ChildPath 'Election\Orchestrator-ElectionPlan.json')
        ElectionPlanLockPath = (Join-Path -Path $sharedDataFolder -ChildPath 'Election\Orchestrator-ElectionPlan.lock')
        ElectionRebalanceRequestPath = (Join-Path -Path $sharedDataFolder -ChildPath 'Election\Orchestrator-RebalanceRequest.json')
        CapabilitiesPath = (Join-Path -Path $dataFolder -ChildPath 'Orchestrator-Capabilities.json')
        OrchestratorScriptPath = [System.IO.Path]::GetFullPath($PSCommandPath)
        OrchestratorRunsLockPath = (Join-Path -Path $sharedDataFolder -ChildPath 'Orchestrator_Runs.lock')
        StatePath = $effectiveStatePath
        LockPath = (Join-Path -Path $dataFolder -ChildPath 'Orchestrator.lock')
        HeartbeatPath = (Join-Path -Path $dataFolder -ChildPath 'Orchestrator-Heartbeat.json')
        StopRequestPath = (Join-Path -Path $dataFolder -ChildPath 'Orchestrator-StopRequested.json')
        JobsManifestPath = $effectiveManifestPath
        MaxConcurrency = [math]::Max(1, $effectiveMaxConcurrency)
        MaxLifetimeHours = [math]::Max(1, $effectiveMaxLifetimeHours)
        AtomicWriteRetrySeconds = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'AtomicWriteRetrySeconds' -DefaultValue 30))
        TickSeconds = [math]::Max(15, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'TickSeconds' -DefaultValue 60))
        AutoRecycleOnRuntimeUpdate = $autoRecycleOnRuntimeUpdate
        RuntimeUpdateCheckIntervalSeconds = [math]::Max(15, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'RuntimeUpdateCheckIntervalSeconds' -DefaultValue 60))
        RuntimeUpdateStableChecks = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'RuntimeUpdateStableChecks' -DefaultValue 2))
        RuntimeUpdateCooldownMinutes = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'RuntimeUpdateCooldownMinutes' -DefaultValue 10))
        MonitorCoreModuleVersion = $monitorCoreModuleVersion
        SendRuntimeUpdateEmail = $sendRuntimeUpdateEmail
        DistributedSchedulingEnabled = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'DistributedSchedulingEnabled' -DefaultValue $true
        CapabilityProbeMode = $capabilityProbeMode
        CapabilityProbeTimeoutSeconds = [math]::Max(15, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'CapabilityProbeTimeoutSeconds' -DefaultValue 90))
        CapabilityRefreshMinutes = [math]::Max(5, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'CapabilityRefreshMinutes' -DefaultValue 360))
        CapabilityMaxAgeMinutes = [math]::Max(10, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'CapabilityMaxAgeMinutes' -DefaultValue 720))
        ElectionPlanRefreshSeconds = [math]::Max(30, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'ElectionPlanRefreshSeconds' -DefaultValue 60))
        ElectionClaimGraceMinutes = [math]::Max(5, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'ElectionClaimGraceMinutes' -DefaultValue 15))
        ElectionHistoryDays = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'ElectionHistoryDays' -DefaultValue 14))
        # 0 disables claim retention; enabled values never go below the 8-day occurrence lookback plus one day.
        ElectionClaimRetentionDays = $(
            $claimRetentionDays = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'ElectionClaimRetentionDays' -DefaultValue 14
            if ($claimRetentionDays -le 0) { 0 } else { [math]::Max(9, $claimRetentionDays) }
        )
        ElectionClaimRetentionMaxSecondsPerRun = [math]::Max(30, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'ElectionClaimRetentionMaxSecondsPerRun' -DefaultValue 120))
        ElectionWeight = $electionWeight
        ServerJobPolicies = $serverJobPolicies
        # Filled from the central cluster ServerStates; empty and not explicit = every server Active.
        ServerStates = @{}
        ServerStatesExplicit = $false
        ExchangeOnlineOrganization = $exchangeOnlineOrganization
        DependencyWaitLogIntervalMinutes = [math]::Max(0, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'DependencyWaitLogIntervalMinutes' -DefaultValue 30))
        DependencyWaitTimeoutMinutes = [math]::Max(0, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'DependencyWaitTimeoutMinutes' -DefaultValue 1440))
        LaunchPrerequisiteChecksEnabled = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'LaunchPrerequisiteChecksEnabled' -DefaultValue $true
        PrerequisiteCacheMinutes = [math]::Max(0, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PrerequisiteCacheMinutes' -DefaultValue 5))
        PrerequisitePathTimeoutSeconds = [math]::Max(2, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PrerequisitePathTimeoutSeconds' -DefaultValue 10))
        PrerequisiteAlertRepeatHours = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PrerequisiteAlertRepeatHours' -DefaultValue 24))
        CertificateExpiryWarningDays = [math]::Max(0, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'CertificateExpiryWarningDays' -DefaultValue 30))
        # Tenant data roots written by every job; they can live on other shares than the scripts.
        TenantDataRoots = @(
            foreach ($dataRoot in @(@{ Name = 'Tenant DATA-ALL root'; Key = 'DataAllRootPath' }, @{ Name = 'Tenant DATA-LAST root'; Key = 'LatestCsvFolderPath' }, @{ Name = 'Tenant LOG-ALL root'; Key = 'LogAllRootPath' })) {
                $dataRootPath = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name $dataRoot.Key -DefaultValue '')
                if (-not [string]::IsNullOrWhiteSpace($dataRootPath) -and $dataRootPath -notmatch '\{\{[^}]+\}\}') { [pscustomobject]@{ Name = $dataRoot.Name; Path = $dataRootPath } }
            }
        )
        OrchestratorRunsCsvLockTimeoutSeconds = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'OrchestratorRunsCsvLockTimeoutSeconds' -DefaultValue 300))
        OrchestratorHeartbeatLogIntervalMinutes = [math]::Max(0, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'OrchestratorHeartbeatLogIntervalMinutes' -DefaultValue 30))
        OrchestratorSharePointUploadIntervalMinutes = [math]::Max(0, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'OrchestratorSharePointUploadIntervalMinutes' -DefaultValue 60))
        SharePointUploadEnabled = [bool](@($orchestratorUploadPolicies.Values | Where-Object Enabled).Count -gt 0)
        SharePointUploadLegacy = $orchestratorLegacyUpload
        SharePointUploadPolicies = $orchestratorUploadPolicies
        SharePointSiteHostname = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'SharePointSiteHostname' -DefaultValue $global:SharePointSiteHostname)
        SharePointSitePath = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'SharePointSitePath' -DefaultValue $global:SharePointSitePath)
        SharePointLibraryDisplayName = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'SharePointLibraryDisplayName' -DefaultValue $global:SharePointLibraryDisplayName)
        SharePointTargetFolderPath = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'SharePointTargetFolderPath' -DefaultValue $global:SharePointTargetFolderPath)
        CoreModulePath = $coreModulePath
        AuthenticodeValidationEnabled = $authenticodeValidationEnabled
        AuthenticodeValidationMode = $authenticodeValidationMode
        AuthenticodeAllowedThumbprints = $authenticodeAllowedThumbprints
        AuthenticodeCheckCoreModule = $authenticodeCheckCoreModule
        AuthenticodeCheckWindowsPowerShellModule = $authenticodeCheckWindowsPowerShellModule
        AuthenticodeInstallTrustedCertificates = $authenticodeInstallTrustedCertificates
        AuthenticodeTrustedCertificatePaths = $authenticodeTrustedCertificatePaths
        AuthenticodeInstallTrustedRoot = $authenticodeInstallTrustedRoot
        AuthenticodeInstallTrustedPublisher = $authenticodeInstallTrustedPublisher
        MailFrom = $mailFrom
        MailTo = $mailTo
        ErrorMailTo = $errorMailTo
        MailCc = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'Cc' -DefaultValue '')
        MailBcc = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'Bcc' -DefaultValue '')
        SmtpServer = $smtpServer
        SmtpPort = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'SmtpPort' -DefaultValue 25
        SendMailMode = $sendMailMode
        GraphMailConfigured = $canGraphMail
        SmtpMailConfigured = $canSmtpMail
        UseIntegratedAuth = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'UseIntegratedAuth' -DefaultValue $true
        UseSsl = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'UseSsl' -DefaultValue $false
        RelayIp = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'RelayIp' -DefaultValue '')
        JobMailMode = $jobMailMode
        DefaultAllowedServers = $defaultAllowedServers
        PeerMonitoringEnabled = $peerMonitoringEnabled
        PeerJobMonitoringEnabled = $peerJobMonitoringEnabled
        ExpectedOrchestratorServers = $expectedOrchestratorServers
        PeerMonitoringCheckIntervalSeconds = [math]::Max(15, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PeerMonitoringCheckIntervalSeconds' -DefaultValue 60))
        PeerHeartbeatStaleMinutes = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PeerHeartbeatStaleMinutes' -DefaultValue 5))
        PeerMonitoringConfirmationChecks = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PeerMonitoringConfirmationChecks' -DefaultValue 2))
        PeerJobStartGraceMinutes = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PeerJobStartGraceMinutes' -DefaultValue 15))
        PeerRecycleGraceMinutes = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PeerRecycleGraceMinutes' -DefaultValue 15))
        # Optional (not in the template): heartbeat age after which a server leaves the election plan.
        ElectionServerExclusionMinutes = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'ElectionServerExclusionMinutes' -DefaultValue 15))
        PeerAlertReminderMinutes = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PeerAlertReminderMinutes' -DefaultValue 240))
        PeerAlertMailRetryMinutes = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PeerAlertMailRetryMinutes' -DefaultValue 15))
        PeerRecoveryEmailEnabled = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'PeerRecoveryEmailEnabled' -DefaultValue $true
        # Disk space guard on the DATA share; the central cluster configuration overrides these defaults.
        DiskSpaceGuardEnabled = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'DiskSpaceGuardEnabled' -DefaultValue $true
        DiskSpaceDataPath = $(
            $diskSpaceDataPath = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'DataAllRootPath' -DefaultValue '')
            if ([string]::IsNullOrWhiteSpace($diskSpaceDataPath) -or $diskSpaceDataPath -match '\{\{[^}]+\}\}') { $sharedDataFolder } else { $diskSpaceDataPath }
        )
        DiskSpaceBlockFreePercent = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'DiskSpaceBlockFreePercent' -DefaultValue 10
        DiskSpaceResumeFreePercent = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'DiskSpaceResumeFreePercent' -DefaultValue 12
        DiskSpaceWarningFreePercent = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'DiskSpaceWarningFreePercent' -DefaultValue 15
        DiskSpaceCheckMinutes = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'DiskSpaceCheckMinutes' -DefaultValue 5))
        DiskSpaceCheckTimeoutSeconds = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'DiskSpaceCheckTimeoutSeconds' -DefaultValue 10))
        DiskSpaceAlertRepeatHours = [math]::Max(1, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'DiskSpaceAlertRepeatHours' -DefaultValue 6))
        # Daily server acceptance; the central cluster configuration overrides these defaults.
        AcceptanceDailyEnabled = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'AcceptanceDailyEnabled' -DefaultValue $true
        AcceptanceDailyTime = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'AcceptanceDailyTime' -DefaultValue '17:00')
        AcceptanceDailyTimeoutMinutes = [math]::Max(5, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'AcceptanceDailyTimeoutMinutes' -DefaultValue 60))
        SendDailySummaryEmail = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'SendDailySummaryEmail' -DefaultValue $false
        DailySummaryTime = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'DailySummaryTime' -DefaultValue '07:00')
        OrchestratorLogRetentionDays = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'OrchestratorLogRetentionDays' -DefaultValue 30
        JobLogRetentionDays = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'JobLogRetentionDays' -DefaultValue 30
        JobRunsCsvRetentionDays = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'JobRunsCsvRetentionDays' -DefaultValue 90
        # Mail HTML copies (*.htm written by the common mail helper next to every script log):
        # removed from the whole LOG-ALL tree after this many hours (0 disables).
        LogAllRootPath = $(
            $logAllRoot = [string](Get-SmartM365ScriptConfigValue -Config $localConfig -Name 'LogAllRootPath' -DefaultValue '')
            if ($logAllRoot -match '\{\{[^}]+\}\}') { '' } else { $logAllRoot }
        )
        MailHtmlCopyRetentionHours = [math]::Max(0, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'MailHtmlCopyRetentionHours' -DefaultValue 24))
        OrchestratorTranscriptEnabled = Get-SmartM365ScriptConfigBool -Config $localConfig -Name 'OrchestratorTranscriptEnabled' -DefaultValue $true
        OrchestratorTranscriptFolderPath = (Join-Path -Path $logFolder -ChildPath 'Transcripts')
        OrchestratorTranscriptRetentionDays = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'OrchestratorTranscriptRetentionDays' -DefaultValue 14
        # 0 disables archiving. Archived requests are purged after the retention (0 keeps them),
        # which always exceeds the archive delay.
        PipelineRunArchiveDays = [math]::Max(0, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PipelineRunArchiveDays' -DefaultValue 2))
        PipelineRunArchiveRetentionDays = $(
            $archiveDays = [math]::Max(0, (Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PipelineRunArchiveDays' -DefaultValue 2))
            $archiveRetentionDays = Get-SmartM365ScriptConfigInt -Config $localConfig -Name 'PipelineRunArchiveRetentionDays' -DefaultValue 7
            if ($archiveRetentionDays -le 0) { 0 } else { [math]::Max($archiveDays + 1, $archiveRetentionDays) }
        )
        MailEnabled = ($mailConfigIssues.Count -eq 0)
        MailConfigIssue = $mailConfigIssueText
    }

    foreach ($folder in @($sharedDataFolder, $script:Settings.OrchestratorDataFolderPath, $script:Settings.OrchestratorLogFolderPath, $script:Settings.JobLogFolderPath, $script:Settings.JobRunsFolderPath, $script:Settings.ElectionFolderPath, $script:Settings.ElectionClaimsPath, $script:Settings.ConcurrencyLeasesPath, $script:Settings.PipelineRunsFolderPath)) {
        if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
    }

    foreach ($property in @('StatePath','SharePointMirrorStatePath','StopRequestPath','ElectionRebalanceRequestPath','JobsManifestPath')) {
        $script:Settings.$property = Resolve-SmartM365OwnedJsonPath -Path $script:Settings.$property -Owner ('Orchestrator:' + $property) -CompatibleJournalOwners @($(if ($property -eq 'StopRequestPath') { 'Orchestrator stop request' })) -Validate {
            param($document) if ($document -isnot [pscustomobject]) { throw 'Orchestrator persistent JSON must be an object.' }
            $required=switch($property){
                'StatePath'{@('Jobs')}
                'JobsManifestPath'{@('Jobs')}
                'SharePointMirrorStatePath'{@('Files')}
                'StopRequestPath'{@('RequestedAtUtc','RequestedBy','RequestedFrom')}
                'ElectionRebalanceRequestPath'{@('RequestId','RequestedAtUtc')}
            }
            foreach($field in $required){if(-not $document.PSObject.Properties[$field]){throw "Orchestrator $property ownership/schema missing $field."}}
        }
    }
    foreach ($property in @('HeartbeatPath','CapabilitiesPath','ElectionPlanPath')) {
        $names = Get-SmartM365JsonNames $script:Settings.$property
        if ((Get-SmartM365JsonTransportPolicy).Mode -eq 'JsonText') { $script:Settings.$property = $names.Preferred }
        else {
            $selected = Get-SmartM365JsonReadPath $names.Legacy -Optional
            if ($selected) { $script:Settings.$property = $selected }
        }
    }

    if ($script:Settings.CentralConfigurationEnabled) {
        $bootstrapJobsPath = $script:Settings.JobsManifestPath
        if (-not (Test-Path -LiteralPath $bootstrapJobsPath -PathType Leaf)) {
            $bootstrapJobsPath = Join-Path -Path $PSScriptRoot -ChildPath 'Orchestrator-Jobs.json.template'
        }
        $bootstrapCluster = [pscustomobject][ordered]@{
            SchemaVersion = 1
            ExpectedOrchestratorServers = @($expectedOrchestratorServers)
            ElectionWeightsByServer = if ($null -eq $electionWeightsByServer) { [pscustomobject]@{} } else { $electionWeightsByServer }
            ServerJobPolicies = if ($null -eq $serverJobPoliciesRaw) { [pscustomobject]@{} } else { $serverJobPoliciesRaw }
            # Servers declared at bootstrap are Active; servers added later are Inactive until activated.
            ServerStates = $(
                $bootstrapStates = [ordered]@{}
                foreach ($bootstrapServer in @($expectedOrchestratorServers | ForEach-Object { ([string]$_).Trim().ToUpperInvariant() } | Where-Object { $_ } | Sort-Object -Unique)) { $bootstrapStates[$bootstrapServer] = 'Active' }
                [pscustomobject]$bootstrapStates
            )
            PeerMonitoringEnabled = $script:Settings.PeerMonitoringEnabled
            PeerJobMonitoringEnabled = $script:Settings.PeerJobMonitoringEnabled
            PeerMonitoringCheckIntervalSeconds = $script:Settings.PeerMonitoringCheckIntervalSeconds
            PeerHeartbeatStaleMinutes = $script:Settings.PeerHeartbeatStaleMinutes
            PeerMonitoringConfirmationChecks = $script:Settings.PeerMonitoringConfirmationChecks
            PeerJobStartGraceMinutes = $script:Settings.PeerJobStartGraceMinutes
            PeerRecycleGraceMinutes = $script:Settings.PeerRecycleGraceMinutes
            PeerAlertReminderMinutes = $script:Settings.PeerAlertReminderMinutes
            PeerAlertMailRetryMinutes = $script:Settings.PeerAlertMailRetryMinutes
            PeerRecoveryEmailEnabled = $script:Settings.PeerRecoveryEmailEnabled
        }
        $committedJobsTemplatePath = Join-Path -Path $PSScriptRoot -ChildPath 'Orchestrator-Jobs.json.template'
        $centralSnapshot = Initialize-SmartM365OrchestratorCentralConfiguration -SharedDataFolderPath $sharedDataFolder -BootstrapJobsPath $bootstrapJobsPath -BootstrapClusterDocument $bootstrapCluster -TemplateJobsPath $committedJobsTemplatePath
        $script:Settings.JobsManifestPath = $centralSnapshot.Paths.JobsPath
        $script:Settings.CentralClusterPath = $centralSnapshot.Paths.ClusterPath
        $script:Settings.CentralVersionsFolderPath = $centralSnapshot.Paths.VersionsFolderPath
        $script:Settings.CentralAuditPath = $centralSnapshot.Paths.AuditPath
        Set-OrchestratorCentralClusterSettings -ClusterDocument $centralSnapshot.Cluster
        $script:CentralClusterHash = $centralSnapshot.ClusterHash
        $script:ServerStatesMigration = if ($centralSnapshot.PSObject.Properties['ServerStatesMigration']) { $centralSnapshot.ServerStatesMigration } else { $null }
    }

    $global:SmartM365MaintenanceMailContext = [pscustomobject]@{
        TenantKey = $global:SmartM365GlobalConfig.TenantKey
        ProfileKey = $global:SmartM365GlobalConfig.ProfileKey
        SharedDataFolderPath = $script:Settings.SharedDataFolderPath
    }
    $script:LogReady = $true
    $global:LogTextFile = Get-OrchestratorLogPath
    $global:SmartM365WarningCount = 0
    $global:SmartM365ErrorCount = 0
    $script:RuntimeUpdateBaseline = Get-OrchestratorRuntimeSnapshot
    if ($script:RuntimeUpdateBaseline.ScriptVersion -ne [version]$ScriptVersion) {
        throw "Running ScriptVersion $ScriptVersion does not match the orchestrator file version $($script:RuntimeUpdateBaseline.ScriptVersion)."
    }
}
catch {
    Write-Host ("Configuration error: {0}" -f $_.Exception.Message) -ForegroundColor Red
    $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(2); exit $smartM365RunGuard.ExitCode
}

# ==========================================================
# Main
# ==========================================================
$script:ExitCode = 0
$script:StartTime = Get-Date
$script:LifetimeDeadline = $script:StartTime.AddHours($script:Settings.MaxLifetimeHours)
$script:OrchestratorRunId = ''
$script:OrchestratorRunRegistered = $false
$script:OrchestratorStopReason = 'NormalShutdown'
$script:OrchestratorRunErrorText = ''

try {
    if ($Stop) {
        $script:ExitCode = Request-OrchestratorStop -TimeoutSeconds $StopTimeoutSeconds
        $script:OrchestratorStopReason = 'StopRequestSubmitted'
        $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=($script:ExitCode); exit $smartM365RunGuard.ExitCode
    }

    if ($SendExecutionSummary) {
        if ($ReportMailAudience) { Set-SmartM365ManualReportAudience -Audience $ReportMailAudience; $global:EnableSharePointUpload=$false; $global:SmartM365CollectorUploadPolicies=$null }
        Write-OrchestratorLog -Message ("Manual execution summary requested for tenant {0}; reading job-run CSVs without acquiring the resident lock or launching jobs." -f $Tenant)
        if (Send-OrchestratorExecutionSummary -Now (Get-Date)) {
            $script:OrchestratorStopReason = 'ExecutionSummary'
            Write-OrchestratorLog -Message 'Manual execution summary email completed successfully.'
        }
        else {
            $script:ExitCode = 1
            $script:OrchestratorStopReason = 'ExecutionSummaryFailed'
            $script:OrchestratorRunErrorText = 'Execution summary email could not be sent.'
            Write-OrchestratorLog -Message $script:OrchestratorRunErrorText -Level ERROR
        }
        $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=($script:ExitCode); exit $smartM365RunGuard.ExitCode
    }

    # Raw console of this instance (uncaught errors, module warnings and output that never reaches
    # the orchestrator log), one file per instance. The log stays the reference; the transcript is
    # kept OrchestratorTranscriptRetentionDays, never uploaded, and the lifecycle guard closes it.
    if ($script:Settings.OrchestratorTranscriptEnabled -and -not $DryRun) {
        try {
            if (-not (Test-Path -LiteralPath $script:Settings.OrchestratorTranscriptFolderPath)) { New-Item -ItemType Directory -Path $script:Settings.OrchestratorTranscriptFolderPath -Force | Out-Null }
            $transcriptPath = Join-Path -Path $script:Settings.OrchestratorTranscriptFolderPath -ChildPath ("{0}_{1}_{2}_{3}.transcript.log" -f $ScriptName, $env:COMPUTERNAME, (Get-Date).ToString('yyyyMMdd-HHmmss'), $PID)
            Start-SmartM365RunTranscript -Path $transcriptPath -UseMinimalHeader | Out-Null
            $script:TranscriptStarted = $true
        }
        catch {
            Write-OrchestratorLog -Message ("Console transcript could not be started; the orchestrator log is unaffected: {0}" -f $_.Exception.Message) -Level WARN
        }
    }
    Add-OrchestratorRunTracking
    Write-OrchestratorLog -Message ("{0} v{1} starting (PID {2}, tenant {3}, MaxConcurrency {4}, MaxLifetimeHours {5})." -f $ScriptName, $ScriptVersion, $PID, $Tenant, $script:Settings.MaxConcurrency, $script:Settings.MaxLifetimeHours)
    Write-OrchestratorLog -Message ("Runtime context: server={0}; user={1}; pid={2}; PowerShell={3}; edition={4}; process64bit={5}." -f $env:COMPUTERNAME, (Get-OrchestratorRunUserName), $PID, $PSVersionTable.PSVersion, $PSVersionTable.PSEdition, [Environment]::Is64BitProcess)
    $script:SystemInfo = Get-OrchestratorSystemInfo
    Import-OrchestratorResourceMetrics -Now (Get-Date)
    Write-OrchestratorLog -Message ("System info: os={0}; cpu={1}; logicalProcessors={2}; memoryGB={3}; C: sizeGB={4}, free={5}%.{6}" -f $script:SystemInfo.Os, $script:SystemInfo.Cpu, $script:SystemInfo.LogicalProcessors, $script:SystemInfo.MemoryGB, $script:SystemInfo.SystemDriveSizeGB, $script:SystemInfo.SystemDriveFreePercent, $(if ($script:SystemInfo.Error) { ' Unavailable: ' + $script:SystemInfo.Error } else { '' })) -Level $(if ($script:SystemInfo.Error) { 'WARN' } else { 'INFO' })
    Write-OrchestratorLog -Message ("Paths: scriptRoot={0}; currentDirectory={1}; data={2}; log={3}; jobLogs={4}; state={5}; heartbeat={6}; stopRequest={7}; runCsv={8}." -f $PSScriptRoot, (Get-Location).Path, $script:Settings.OrchestratorDataFolderPath, $script:Settings.OrchestratorLogFolderPath, $script:Settings.JobLogFolderPath, $script:Settings.StatePath, $script:Settings.HeartbeatPath, $script:Settings.StopRequestPath, $script:Settings.OrchestratorRunsCsvPath)
    Write-OrchestratorLog -Message ("Mail context: enabled={0}; mode={1}; graphConfigured={2}; smtpConfigured={3}; fromConfigured={4}; recipientConfigured={5}; jobMailMode={6}; dailySummary={7}." -f $script:Settings.MailEnabled, $script:Settings.SendMailMode, $script:Settings.GraphMailConfigured, $script:Settings.SmtpMailConfigured, (-not [string]::IsNullOrWhiteSpace($script:Settings.MailFrom)), (-not [string]::IsNullOrWhiteSpace($script:Settings.MailTo)), $script:Settings.JobMailMode, $script:Settings.SendDailySummaryEmail)

    Write-OrchestratorLog -Message ("Orchestrator upload context: sharePointEnabled={0}; target={1}; uploadIntervalMinutes={2}; dependencyWaitLogIntervalMinutes={3}; dependencyWaitTimeoutMinutes={4}; heartbeatLogIntervalMinutes={5}; runsCsvLockTimeoutSeconds={6}; atomicWriteRetrySeconds={7}." -f $script:Settings.SharePointUploadEnabled, $script:Settings.SharePointTargetFolderPath, $script:Settings.OrchestratorSharePointUploadIntervalMinutes, $script:Settings.DependencyWaitLogIntervalMinutes, $script:Settings.DependencyWaitTimeoutMinutes, $script:Settings.OrchestratorHeartbeatLogIntervalMinutes, $script:Settings.OrchestratorRunsCsvLockTimeoutSeconds, $script:Settings.AtomicWriteRetrySeconds)
    Write-OrchestratorLog -Message ("Authenticode context: enabled={0}; mode={1}; allowedThumbprints={2}; checkCoreModule={3}; checkWindowsPowerShellModule={4}; installTrustedCertificates={5}; trustedCertificatePaths={6}; installRoot={7}; installTrustedPublisher={8}." -f $script:Settings.AuthenticodeValidationEnabled, $script:Settings.AuthenticodeValidationMode, @($script:Settings.AuthenticodeAllowedThumbprints).Count, $script:Settings.AuthenticodeCheckCoreModule, $script:Settings.AuthenticodeCheckWindowsPowerShellModule, $script:Settings.AuthenticodeInstallTrustedCertificates, @($script:Settings.AuthenticodeTrustedCertificatePaths).Count, $script:Settings.AuthenticodeInstallTrustedRoot, $script:Settings.AuthenticodeInstallTrustedPublisher)
    Write-OrchestratorLog -Message ("Peer monitoring context: enabled={0}; jobMonitoring={1}; expectedServers={2}; checkIntervalSeconds={3}; heartbeatStaleMinutes={4}; confirmationChecks={5}; jobStartGraceMinutes={6}; reminderMinutes={7}; recycleGraceMinutes={8}." -f $script:Settings.PeerMonitoringEnabled, $script:Settings.PeerJobMonitoringEnabled, (@($script:Settings.ExpectedOrchestratorServers) -join ', '), $script:Settings.PeerMonitoringCheckIntervalSeconds, $script:Settings.PeerHeartbeatStaleMinutes, $script:Settings.PeerMonitoringConfirmationChecks, $script:Settings.PeerJobStartGraceMinutes, $script:Settings.PeerAlertReminderMinutes, (Get-OrchestratorPeerRecycleGrace))
    Write-OrchestratorLog -Message ("Runtime update context: autoRecycle={0}; checkIntervalSeconds={1}; stableChecks={2}; cooldownMinutes={3}; monitorCoreModule={4}; sendUpdateEmail={5}; baselineOrchestrator={6}; baselineCore={7}." -f $script:Settings.AutoRecycleOnRuntimeUpdate, $script:Settings.RuntimeUpdateCheckIntervalSeconds, $script:Settings.RuntimeUpdateStableChecks, $script:Settings.RuntimeUpdateCooldownMinutes, $script:Settings.MonitorCoreModuleVersion, $script:Settings.SendRuntimeUpdateEmail, $script:RuntimeUpdateBaseline.ScriptVersion, $script:RuntimeUpdateBaseline.CoreVersion)
    $diskSpaceThresholds = Get-OrchestratorDiskSpaceThresholds
    Write-OrchestratorLog -Message ("Disk space guard: enabled={0}; path={1}; pause below {2} %; resume at {3} %; warning below {4} %; check every {5} min (timeout {6} s); alert repeat {7} h." -f $script:Settings.DiskSpaceGuardEnabled, $script:Settings.DiskSpaceDataPath, $diskSpaceThresholds.Block, $diskSpaceThresholds.Resume, $diskSpaceThresholds.Warning, $script:Settings.DiskSpaceCheckMinutes, $script:Settings.DiskSpaceCheckTimeoutSeconds, $script:Settings.DiskSpaceAlertRepeatHours)
    if ([string]$script:Settings.AcceptanceDailyTime -notmatch '^([01]\d|2[0-3]):[0-5]\d$') {
        Write-OrchestratorLog -Message ("AcceptanceDailyTime '{0}' is not HH:mm; 17:00 is used." -f $script:Settings.AcceptanceDailyTime) -Level WARN
        $script:Settings.AcceptanceDailyTime = '17:00'
    }
    Write-OrchestratorLog -Message ("Daily server acceptance: enabled={0}; time={1} local + {2} min offset for this server; limit {3} min; script={4}." -f $script:Settings.AcceptanceDailyEnabled, $script:Settings.AcceptanceDailyTime, (Get-OrchestratorAcceptanceDailyOffsetMinutes), $script:Settings.AcceptanceDailyTimeoutMinutes, (Get-OrchestratorAcceptanceScriptPath))
    Write-OrchestratorLog -Message ("Retention context: orchestratorLogDays={0}; jobLogDays={1}; jobRunsCsvDays={2}; transcript={3}; transcriptDays={4}; transcriptFolder={5}; electionClaimDays={6}; pipelineRunArchiveDays={7}; pipelineRunArchiveRetentionDays={8}; mailHtmlCopyHours={9} (LOG-ALL configured={10})." -f $script:Settings.OrchestratorLogRetentionDays, $script:Settings.JobLogRetentionDays, $script:Settings.JobRunsCsvRetentionDays, $script:TranscriptStarted, $script:Settings.OrchestratorTranscriptRetentionDays, $script:Settings.OrchestratorTranscriptFolderPath, $script:Settings.ElectionClaimRetentionDays, $script:Settings.PipelineRunArchiveDays, $script:Settings.PipelineRunArchiveRetentionDays, $script:Settings.MailHtmlCopyRetentionHours, (-not [string]::IsNullOrWhiteSpace([string]$script:Settings.LogAllRootPath)))
    Install-OrchestratorAuthenticodeTrustedCertificates
    if (-not $script:Settings.MailEnabled) {
        Write-OrchestratorLog -Message ("Email notifications are disabled ({0})." -f $script:Settings.MailConfigIssue) -Level WARN
    }

    $manifestSync = if ($script:Settings.CentralConfigurationEnabled) {
        $centralSnapshot.ManifestSync
    }
    else {
        $manifestTemplatePath = Get-SmartM365JsonTemplateName $script:Settings.JobsManifestPath
        if (Test-Path -LiteralPath $manifestTemplatePath) {
            Sync-SmartM365OrchestratorJobsManifest -Path $script:Settings.JobsManifestPath -TemplatePath $manifestTemplatePath
        }
        else {
            $null
        }
    }
    if ($null -ne $manifestSync -and $manifestSync.Created) {
        Write-OrchestratorLog -Message ("Created jobs manifest from template: {0}. Adjust Enabled/Schedule locally; this runtime manifest stays out of Git." -f $script:Settings.JobsManifestPath) -Level WARN
    }
    elseif ($null -ne $manifestSync -and $manifestSync.Updated) {
        $addedJobNames = @($manifestSync.AddedJobNames | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        $updatedJobNames = @($manifestSync.UpdatedJobNames | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        $renamedJobNames = @(if ($manifestSync.PSObject.Properties['RenamedJobNames']) { $manifestSync.RenamedJobNames | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } })
        if ($renamedJobNames.Count -gt 0) {
            Write-OrchestratorLog -Message ("Renamed jobs from the committed template (local settings kept, dependencies updated, history restarts under the new name): {0}." -f ($renamedJobNames -join ', ')) -Level WARN
        }
        if ($addedJobNames.Count -gt 0) {
            Write-OrchestratorLog -Message ("Added missing jobs from the committed template without changing existing local job settings: {0}." -f ($addedJobNames -join ', ')) -Level WARN
        }
        if ($updatedJobNames.Count -gt 0) {
            Write-OrchestratorLog -Message ("Added missing template settings to existing jobs without overwriting local values: {0}." -f (($updatedJobNames | Sort-Object -Unique) -join ', ')) -Level WARN
        }
    }

    try {
        $script:Manifest = Read-JobsManifest -Path $script:Settings.JobsManifestPath
        Write-OrchestratorLog -Message ("Jobs manifest loaded: {0} ({1} jobs, {2} enabled)." -f $script:Settings.JobsManifestPath, @($script:Manifest.OrderedJobs).Count, @($script:Manifest.OrderedJobs | Where-Object { $_.Enabled }).Count)
        Write-OrchestratorTimeoutPolicySummary
        $script:ElectionPlan = Read-SharedElectionPlan
        if ($null -ne $script:ServerStatesMigration -and [bool]$script:ServerStatesMigration.Migrated) {
            Write-OrchestratorLog -Message ("Cluster configuration migrated to explicit server states: {0} stay Active (version {1}); servers added later are Inactive until activated." -f (@($script:ServerStatesMigration.ActiveServers) -join ', '), $script:ServerStatesMigration.VersionId)
        }
        elseif ($null -ne $script:ServerStatesMigration -and -not [string]::IsNullOrWhiteSpace([string]$script:ServerStatesMigration.Error)) {
            Write-OrchestratorLog -Message ("Explicit server states could not be published yet; every declared server stays Active until a later start migrates them: {0}" -f $script:ServerStatesMigration.Error) -Level WARN
        }
        Write-OrchestratorLog -Message ("Server state: {0} ({1})." -f (Get-OrchestratorLocalServerState), $env:COMPUTERNAME)
        Write-ServerAllowlistSummary
    }
    catch {
        Write-OrchestratorLog -Message $_.Exception.Message -Level ERROR
        Send-OrchestratorFatalEmail -ErrorText $_.Exception.Message
        $script:ExitCode = 2
        $script:OrchestratorStopReason = 'ManifestError'
        throw
    }

    $script:State = Read-OrchestratorState
    Invoke-OrchestratorJobLogLayoutMigration

    foreach ($requested in @($Force) + @($Only) + @($Skip)) {
        if (-not [string]::IsNullOrWhiteSpace($requested) -and -not $script:Manifest.JobsByName.ContainsKey($requested)) {
            Write-OrchestratorLog -Message ("Job name '{0}' from -Force/-Only/-Skip is not in the manifest." -f $requested) -Level WARN
        }
    }

    if ($DryRun) {
        Show-DryRunPlan
        $script:OrchestratorStopReason = 'DryRun'
        $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(0); exit $smartM365RunGuard.ExitCode
    }

    if (-not (Enter-OrchestratorLock)) {
        $script:ExitCode = 3
        $script:OrchestratorStopReason = 'LockConflict'
        $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(3); exit $smartM365RunGuard.ExitCode
    }
    $script:LockOwned = $true

    # Startup can take several minutes on a busy share: publish a Starting heartbeat at once and
    # refresh it between steps so peers do not report this server as stale.
    Write-OrchestratorHeartbeat
    $script:LastLongOperationHeartbeat = Get-Date
    Convert-SmartM365OrchestratorDistributedHistory -ClaimsRootPath $script:Settings.ElectionClaimsPath -LeasesRootPath $script:Settings.ConcurrencyLeasesPath -OnProgress { param($message) Write-OrchestratorLog -Message $message; Update-OrchestratorHeartbeatDuringLongOperation }

    Update-OrchestratorHeartbeatDuringLongOperation
    Update-OrchestratorServerCapabilities -ForceRefresh
    Update-OrchestratorHeartbeatDuringLongOperation
    Update-OrchestratorElectionPlan -ForceRefresh
    Write-ServerAllowlistSummary
    Update-OrchestratorHeartbeatDuringLongOperation
    Restore-RunningJobs
    Initialize-NewJobStates
    Update-OrchestratorMaintenance -Initialize
    Update-OrchestratorElectedOwnership -Now (Get-Date)
    Invoke-MissedRunCatchUp
    Update-OrchestratorHeartbeatDuringLongOperation
    Invoke-RetentionCleanup
    Update-OrchestratorHeartbeatDuringLongOperation
    $script:ForcedPending = @($Force | Where-Object { $script:Manifest.JobsByName.ContainsKey($_) })
    try {
        Update-OrchestratorPipelineRequests
    }
    catch {
        Write-OrchestratorLog -Message ("Initial pipeline request scan failed without stopping the scheduler: {0}" -f $_.Exception.Message) -Level ERROR
    }

    $lastCleanupDate = (Get-Date).Date
    $script:HeartbeatLifecycle = 'Running'
    while ($true) {
        $now = Get-Date
        if (Test-OrchestratorStopRequested) {
            $script:OrchestratorStopReason = 'ManualStopRequest'
            break
        }
        Update-OrchestratorCentralConfigurationIfChanged
        Update-JobsManifestIfChanged
        Update-OrchestratorServerCapabilities
        Update-OrchestratorElectionPlan
        Update-OrchestratorElectedOwnership -Now (Get-Date)
        Update-OrchestratorJobStopRequests
        Update-RunningJobs -Now $now
        Update-OrchestratorMaintenance -Now $now
        try {
            Update-OrchestratorPipelineRequests
        }
        catch {
            Write-OrchestratorLog -Message ("Pipeline request scan failed without stopping the scheduler: {0}" -f $_.Exception.Message) -Level ERROR
        }
        if (Test-OrchestratorRuntimeUpdate -Now $now) {
            $script:OrchestratorStopReason = 'RuntimeUpdate'
            break
        }
        try {
            Update-OrchestratorAcceptanceDaily -Now $now
        }
        catch {
            Write-OrchestratorLog -Message ("Daily server acceptance check failed without stopping the scheduler: {0}" -f $_.Exception.Message) -Level ERROR
        }
        try {
            Update-OrchestratorDiskSpaceGuard -Now $now
        }
        catch {
            Write-OrchestratorLog -Message ("Disk space guard check failed without stopping the scheduler; the previous decision is kept: {0}" -f $_.Exception.Message) -Level ERROR
        }
        if (Test-OrchestratorStatePersistenceReady) {
            Invoke-LaunchPhase -Now $now
        }
        try {
            Invoke-OrchestratorPrerequisiteMonitoring -Now $now
        }
        catch {
            Write-OrchestratorLog -Message ("Launch prerequisite monitoring failed without stopping the scheduler: {0}" -f $_.Exception.Message) -Level ERROR
        }
        try {
            Invoke-OrchestratorReportMailQueue
        } catch { Write-OrchestratorLog -Message ('Report mail queue failed: ' + $_.Exception.Message) -Level ERROR }
        Send-DailySummaryIfDue -Now $now
        Update-OrchestratorResourceMetrics -Now $now
        Write-OrchestratorHeartbeat
        try {
            Invoke-OrchestratorPeerMonitoring -Now $now
        }
        catch {
            Write-OrchestratorLog -Message ("Peer monitoring check failed without stopping the scheduler: {0}" -f $_.Exception.Message) -Level ERROR
        }
        Save-OrchestratorState

        try {
            Invoke-OrchestratorClaimRetention -Now $now
        }
        catch {
            Write-OrchestratorLog -Message ("Claim retention failed without stopping the scheduler: {0}" -f $_.Exception.Message) -Level ERROR
        }
        try {
            Invoke-OrchestratorPipelineRunArchive -Now $now
        }
        catch {
            Write-OrchestratorLog -Message ("Pipeline request archiving failed without stopping the scheduler: {0}" -f $_.Exception.Message) -Level ERROR
        }
        try {
            Invoke-OrchestratorMailHtmlRetention -Now $now
        }
        catch {
            Write-OrchestratorLog -Message ("Mail HTML copy retention failed without stopping the scheduler: {0}" -f $_.Exception.Message) -Level ERROR
        }
        Invoke-OrchestratorPeriodicSharePointUpload -Now $now
        if ($now.Date -ne $lastCleanupDate) {
            $previousLogDate = $lastCleanupDate
            Invoke-RetentionCleanup
            Invoke-OrchestratorSharePointUpload -LocalFilePath (Get-OrchestratorLogPath -Date $previousLogDate) -Reason 'daily orchestrator log rollover' -Force | Out-Null
            $lastCleanupDate = $now.Date
        }

        if ($Once) {
            Write-OrchestratorLog -Message "Single tick complete (-Once); exiting. Launched jobs keep running detached."
            $script:OrchestratorStopReason = 'Once'
            break
        }
        if ((Get-Date) -ge $script:LifetimeDeadline) {
            Write-OrchestratorLog -Message ("Maximum lifetime of {0} hour(s) reached; recycling. No new job will be launched by this instance." -f $script:Settings.MaxLifetimeHours)
            $script:OrchestratorStopReason = 'MaxLifetime'
            break
        }
        Start-Sleep -Seconds $script:Settings.TickSeconds
    }

    if ($script:RunningJobs.Count -gt 0) {
        foreach ($name in $script:RunningJobs.Keys) {
            $info = $script:RunningJobs[$name]
            if ($info.ContainsKey('RecoveryPending') -and $info.RecoveryPending) {
                Write-OrchestratorLog -Message ("Job {0}: leaving recorded PID {1} pending identity inspection; the next instance must retry re-adoption." -f $name, $info.RecordedPid) -Level WARN
                continue
            }
            Write-OrchestratorLog -Message ("Job {0}: left running detached (PID {1}, started {2}); the next orchestrator instance will re-adopt it." -f $name, $info.Process.Id, ([datetime]$info.StartTime).ToString('yyyy-MM-dd HH:mm:ss'))
        }
    }
    if (Test-OrchestratorPlannedRecycle) {
        # Task Scheduler restarts the orchestrator: tell peers this silence is expected.
        $script:HeartbeatLifecycle = 'Recycling'
        Write-OrchestratorHeartbeat
        Write-OrchestratorLog -Message ("Heartbeat published as Recycling ({0}); peers tolerate it for {1} minute(s)." -f $script:OrchestratorStopReason, $script:Settings.PeerRecycleGraceMinutes)
    }
    Write-OrchestratorLog -Message ("{0} exiting normally (exit code 0)." -f $ScriptName)

    $smartM365RunGuard.ReachedTerminal=$true
}
catch {
    if ($_.Exception -is [Management.Automation.PipelineStoppedException] -or $_.Exception -is [OperationCanceledException]) { throw }
    $smartM365RunGuard.ErrorRecord=$_

    if ($script:ExitCode -eq 0) { $script:ExitCode = 1 }
    $errorText = "{0}`n{1}" -f $_.Exception.Message, $_.ScriptStackTrace
    $script:OrchestratorRunErrorText = $errorText
    if ($script:OrchestratorStopReason -eq 'NormalShutdown') {
        $script:OrchestratorStopReason = 'FatalError'
    }
    Write-OrchestratorLog -Message ("Fatal orchestrator error: {0}" -f $errorText) -Level ERROR
    if ($script:ExitCode -eq 1) { Send-OrchestratorFatalEmail -ErrorText $errorText }
}
finally {
    $smartM365RunGuard.InCleanup=$true

    if ($null -ne $script:State -and -not $DryRun) {
        try { Save-OrchestratorState } catch { }
    }
    if ($null -ne $script:State -and -not $DryRun -and (Test-OrchestratorPlannedRecycle)) {
        try { Save-OrchestratorDeferredSharePointUploads } catch { Write-OrchestratorLog -Level WARN -Message ("Deferred SharePoint list could not be saved: {0}" -f $_.Exception.Message) }
    }
    Exit-OrchestratorLock
    $runStatus = 'Failed'
    if (-not $smartM365RunGuard.ReachedTerminal -and -not $smartM365RunGuard.ErrorRecord) {
        $script:ExitCode=130
        $script:OrchestratorStopReason='OperatorCancelled'
        Disable-SmartM365InterruptedPublication $smartM365RunGuard
    }
    if ($script:ExitCode -eq 0) { $runStatus = 'Success' }
    elseif ($script:ExitCode -eq 3) { $runStatus = 'Rejected' }
    elseif ($script:ExitCode -eq 130) { $runStatus = 'Interrupted' }
    try {
        Complete-OrchestratorRunTracking -Status $runStatus -ExitCode $script:ExitCode -StopReason $script:OrchestratorStopReason -ErrorMessage $script:OrchestratorRunErrorText
    }
    catch {
        Write-OrchestratorLog -Message ("Failed to finalize orchestrator lifecycle tracking: {0}" -f $_.Exception.Message) -Level WARN
    }
    if ($script:ExitCode -ne 130 -and -not $DryRun -and -not $Stop -and -not $SendExecutionSummary) {
        try {
            # A planned recycle only publishes logs and state; the next instance runs the mirror.
            Invoke-OrchestratorPeriodicSharePointUpload -Now (Get-Date) -RunNow -SkipMirror:(Test-OrchestratorPlannedRecycle)
        }
        catch {
            Write-OrchestratorLog -Message ("Final orchestrator SharePoint upload failed: {0}" -f $_.Exception.Message) -Level ERROR
        }
    }
    $warningVariable = Get-Variable -Name SmartM365WarningCount -Scope Global -ErrorAction SilentlyContinue
    $errorVariable = Get-Variable -Name SmartM365ErrorCount -Scope Global -ErrorAction SilentlyContinue
    $baseWarningCount = if ($warningVariable) { [int]$warningVariable.Value } else { 0 }
    $baseErrorCount = if ($errorVariable) { [int]$errorVariable.Value } else { 0 }
    $completionStatus = if ($script:ExitCode -eq 130) { 'Cancelled' } elseif ($script:ExitCode -eq 0) { 'Auto' } elseif ($script:ExitCode -eq 3) { 'CompletedWithWarnings' } else { 'Failed' }
    $completionWarnings = if ($script:ExitCode -eq 3) { [Math]::Max(1, $baseWarningCount) } else { $baseWarningCount }
    $completionErrors = if ($script:ExitCode -notin @(0, 3, 130)) { [Math]::Max(1, $baseErrorCount) } else { $baseErrorCount }
    Write-SmartM365CompletionBanner -Status $completionStatus -ScriptName $ScriptName -StartedAt $script:StartTime -WarningCount $completionWarnings -ErrorCount $completionErrors -LogPath $global:LogTextFile
}

$smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=($script:ExitCode); exit $smartM365RunGuard.ExitCode
    $smartM365RunGuard.ReachedTerminal=$true
    $smartM365RunGuard.ReturnedNormally=$true
} catch {
    if ($_.Exception -isnot [Management.Automation.PipelineStoppedException] -and $_.Exception -isnot [OperationCanceledException]) { $smartM365RunGuard.ErrorRecord=$_ }
    throw
} finally {
    Complete-SmartM365InventoryRun -State $smartM365RunGuard
    if($smartM365RunGuard.ExitCode -eq 130){exit 130}
}
if($smartM365RunGuard.ExitCode -ne 0){exit $smartM365RunGuard.ExitCode}

# SIG # Begin signature block
# MIIfPQYJKoZIhvcNAQcCoIIfLjCCHyoCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB106r7Cy24ahbj
# AbRsx73Jy2hgRWV7GpYTeZV+aj1K5aCCGNgwggS9MIIDJaADAgECAhAebu87xzjh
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
# ztcaoVD7a8ggHP1Vdp/rnafM4GtyCAE6b7U9Yzgvp1/a1kh7XffmqVhRRjCCBoIw
# ggRqoAMCAQICEDbCsL18Gzrno7PdNsvJdWgwDQYJKoZIhvcNAQEMBQAwgYgxCzAJ
# BgNVBAYTAlVTMRMwEQYDVQQIEwpOZXcgSmVyc2V5MRQwEgYDVQQHEwtKZXJzZXkg
# Q2l0eTEeMBwGA1UEChMVVGhlIFVTRVJUUlVTVCBOZXR3b3JrMS4wLAYDVQQDEyVV
# U0VSVHJ1c3QgUlNBIENlcnRpZmljYXRpb24gQXV0aG9yaXR5MB4XDTIxMDMyMjAw
# MDAwMFoXDTM4MDExODIzNTk1OVowVzELMAkGA1UEBhMCR0IxGDAWBgNVBAoTD1Nl
# Y3RpZ28gTGltaXRlZDEuMCwGA1UEAxMlU2VjdGlnbyBQdWJsaWMgVGltZSBTdGFt
# cGluZyBSb290IFI0NjCCAiIwDQYJKoZIhvcNAQEBBQADggIPADCCAgoCggIBAIid
# 2LlFZ50d3ei5JoGaVFTAfEkFm8xaFQ/ZlBBEtEFAgXcUmanU5HYsyAhTXiDQkiUv
# pVdYqZ1uYoZEMgtHES1l1Cc6HaqZzEbOOp6YiTx63ywTon434aXVydmhx7Dx4IBr
# Aou7hNGsKioIBPy5GMN7KmgYmuu4f92sKKjbxqohUSfjk1mJlAjthgF7Hjx4vvyV
# DQGsd5KarLW5d73E3ThobSkob2SL48LpUR/O627pDchxll+bTSv1gASn/hp6IuHJ
# orEu6EopoB1CNFp/+HpTXeNARXUmdRMKbnXWflq+/g36NJXB35ZvxQw6zid61qmr
# lD/IbKJA6COw/8lFSPQwBP1ityZdwuCysCKZ9ZjczMqbUcLFyq6KdOpuzVDR3ZUw
# xDKL1wCAxgL2Mpz7eZbrb/JWXiOcNzDpQsmwGQ6Stw8tTCqPumhLRPb7YkzM8/6N
# nWH3T9ClmcGSF22LEyJYNWCHrQqYubNeKolzqUbCqhSqmr/UdUeb49zYHr7ALL8b
# AJyPDmubNqMtuaobKASBqP84uhqcRY/pjnYd+V5/dcu9ieERjiRKKsxCG1t6tG9o
# j7liwPddXEcYGOUiWLm742st50jGwTzxbMpepmOP1mLnJskvZaN5e45NuzAHteOR
# lsSuDt5t4BBRCJL+5EZnnw0ezntk9R8QJyAkL6/bAgMBAAGjggEWMIIBEjAfBgNV
# HSMEGDAWgBRTeb9aqitKz1SA4dibwJ3ysgNmyzAdBgNVHQ4EFgQU9ndq3T/9ARP/
# FqFsggIv0Ao9FCUwDgYDVR0PAQH/BAQDAgGGMA8GA1UdEwEB/wQFMAMBAf8wEwYD
# VR0lBAwwCgYIKwYBBQUHAwgwEQYDVR0gBAowCDAGBgRVHSAAMFAGA1UdHwRJMEcw
# RaBDoEGGP2h0dHA6Ly9jcmwudXNlcnRydXN0LmNvbS9VU0VSVHJ1c3RSU0FDZXJ0
# aWZpY2F0aW9uQXV0aG9yaXR5LmNybDA1BggrBgEFBQcBAQQpMCcwJQYIKwYBBQUH
# MAGGGWh0dHA6Ly9vY3NwLnVzZXJ0cnVzdC5jb20wDQYJKoZIhvcNAQEMBQADggIB
# AA6+ZUHtaES45aHF1BGH5Lc7JYzrftrIF5Ht2PFDxKKFOct/awAEWgHQMVHol9ZL
# Syd/pYMbaC0IZ+XBW9xhdkkmUV/KbUOiL7g98M/yzRyqUOZ1/IY7Ay0YbMniIibJ
# rPcgFp73WDnRDKtVutShPSZQZAdtFwXnuiWl8eFARK3PmLqEm9UsVX+55DbVIz33
# Mbhba0HUTEYv3yJ1fwKGxPBsP/MgTECimh7eXomvMm0/GPxX2uhwCcs/YLxDnBdV
# VlxvDjHjO1cuwbOpkiJGHmLXXVNbsdXUC2xBrq9fLrfe8IBsA4hopwsCj8hTuwKX
# JlSTrZcPRVSccP5i9U28gZ7OMzoJGlxZ5384OKm0r568Mo9TYrqzKeKZgFo0fj2/
# 0iHbj55hc20jfxvK3mQi+H7xpbzxZOFGm/yVQkpo+ffv5gdhp+hv1GDsvJOtJinJ
# mgGbBFZIThbqI+MHvAmMmkfb3fTxmSkop2mSJL1Y2x/955S29Gu0gSJIkc3z30vU
# /iXrMpWx2tS7UVfVP+5tKuzGtgkP7d/doqDrLF1u6Ci3TpjAZdeLLlRQZm867eVe
# XED58LXd1Dk6UvaAhvmWYXoiLz4JA5gPBcz7J311uahxCweNxE+xxxR3kT0WKzAS
# o5G/PyDez6NHdIUKBeE3jDPs2ACc6CkJ1Sji4PKWVT0/MIIGpzCCBI+gAwIBAgIR
# AJCsCHIg/cWnxGtcxw33PQYwDQYJKoZIhvcNAQEMBQAwVzELMAkGA1UEBhMCR0Ix
# GDAWBgNVBAoTD1NlY3RpZ28gTGltaXRlZDEuMCwGA1UEAxMlU2VjdGlnbyBQdWJs
# aWMgVGltZSBTdGFtcGluZyBSb290IFI0NjAeFw0yNjAzMjUwMDAwMDBaFw00MTAz
# MjQyMzU5NTlaMFUxCzAJBgNVBAYTAkdCMRgwFgYDVQQKEw9TZWN0aWdvIExpbWl0
# ZWQxLDAqBgNVBAMTI1NlY3RpZ28gUHVibGljIFRpbWUgU3RhbXBpbmcgQ0EgUjQx
# MIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKCAgEAruRKogGtghxi+WYtW5oD
# zPDVF8GGSfgbUKh6bONxi0wvrI1S8qbAYfvLr/ky5ILVRg//70pgNKq8xC3/WEQo
# djEwAP2hmkGShoNAUQps4kd6Wwp74Fo7RlwQ1Mp949ytpWQDvCsYBbZccDmBAJC/
# ggqiuL/c805fGcMw6TzIgyBWuUx5PGp9YnheSNPXFzaz0MPtREdZYk4WhtM+hazq
# asMWVpj0WUAcNhN9vO/FAdWy9Gafdb7lmYLDKTTYjwqAY9P9RfixPPjUaJH6mnBS
# NBdrX7a0Qdlux0ApS0fc48RW1m+W3tq3HiHzch1FHyhiLzCNjc6MUpcV5xalBvPO
# w/FtQo/AxaJOvPCSsVrx0f/WkMpEm3fvVbrY9+oo9rIKv9ducE6VGfwIAtKYedG0
# bO4Ba1MmlxPcErDqjLwggvrBJu73fwXpkhtE0hzV0psgm2vhQs3pHll9N00SHBdy
# 2qndEcNuDh+46XouM2hoXCO533YQQOHPEUnMTWOo3hyxx5kjDE5PVqp+x+HS4VAT
# +WBMG4GzeLr9YvZbU5x5YvLdcR1dErV/QRYK55rp019fZFF2NR+TkSW0WcmQ3b5t
# aGcrXg49EpzKM6/mEpnSJXg1E13X6GO29rWs/LNvkGzsS8XGoRCGBls6ruofeebS
# sHADR3GeIE5gIU927bjokLECAwEAAaOCAW4wggFqMB8GA1UdIwQYMBaAFPZ3at0/
# /QET/xahbIICL9AKPRQlMB0GA1UdDgQWBBQ6dKUMZ8ZCUML9tfzHuyk0gvR6uTAO
# BgNVHQ8BAf8EBAMCAYYwEgYDVR0TAQH/BAgwBgEB/wIBADATBgNVHSUEDDAKBggr
# BgEFBQcDCDAjBgNVHSAEHDAaMAgGBmeBDAEEAjAOBgwrBgEEAbIxAQIBAwgwTAYD
# VR0fBEUwQzBBoD+gPYY7aHR0cDovL2NybC5zZWN0aWdvLmNvbS9TZWN0aWdvUHVi
# bGljVGltZVN0YW1waW5nUm9vdFI0Ni5jcmwwfAYIKwYBBQUHAQEEcDBuMEcGCCsG
# AQUFBzAChjtodHRwOi8vY3J0LnNlY3RpZ28uY29tL1NlY3RpZ29QdWJsaWNUaW1l
# U3RhbXBpbmdSb290UjQ2LnA3YzAjBggrBgEFBQcwAYYXaHR0cDovL29jc3Auc2Vj
# dGlnby5jb20wDQYJKoZIhvcNAQEMBQADggIBADLeUkdm8Z4DZvjfKHOhqu+hsdXN
# t+X5F+48PB6PTAJCRgA3qxxO3YbAV7baps4K/+2WWoWUspBkT4T2NXK49NvJAfCs
# ztHSgtqkAQMLX4KjCypJF/+m2Ktrk993g+gcgKdv1yg9C3JmYdJCnnL0ga+pZ/Wo
# 1+rtXZ8dnwO8RCstTN6gYX0ElFi7Y7NpxbdBC1S6bc05V/SA9HC/ojj33W6Gdwnp
# U/iVylSkdkoHtHeGIhQLT2ZH0qPM9Wdce8v2fZsDCJQQJ8rll7OGLDbsXa2CLf0M
# RN9TwzifQ3rEuAXOx/TkzkZRFfwL34hf1XqSmaYq2tTMy2LgsPrqC2Z/6ZKb3fgr
# zU0vphB4wSTWulitY/KlxbvoyKvrBvUCCx4sgeqf8aR65CbvM5MN/d/lahfXipU2
# NlY0cXcnGS61XpmeGKd8It92/lufApZR9x6o5qMJWe0jq4JsfGMGDpIKx7FzkB8g
# aejuBUW/CJ9Phc40+xJRonvVewn4S9yJVRWeM47irGbR9YlN3xruM/yZzhk+rAm9
# AW06nv7ob6RQkAXR+cTxiAPy620FF41NrViYB4UyKpzfx7x8jh4ubTOMz954YIdq
# yeiqqtsbBwXjWLP0dfMUPA3iIPnPdBKGnodGJTdSlPAMmKJdyvTPqmOXs/LMnf+2
# Za0Z6FXsIB9z9aXLMIIG4jCCBMqgAwIBAgIRAOdO8lWwUE/626bf9/yLoxUwDQYJ
# KoZIhvcNAQEMBQAwVTELMAkGA1UEBhMCR0IxGDAWBgNVBAoTD1NlY3RpZ28gTGlt
# aXRlZDEsMCoGA1UEAxMjU2VjdGlnbyBQdWJsaWMgVGltZSBTdGFtcGluZyBDQSBS
# NDEwHhcNMjYwMzI1MDAwMDAwWhcNMzcwNjI0MjM1OTU5WjByMQswCQYDVQQGEwJH
# QjEXMBUGA1UECBMOR3JlYXRlciBMb25kb24xGDAWBgNVBAoTD1NlY3RpZ28gTGlt
# aXRlZDEwMC4GA1UEAxMnU2VjdGlnbyBQdWJsaWMgVGltZSBTdGFtcGluZyBTaWdu
# ZXIgUjM3MIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKCAgEAsv/DbUvcUNlF
# LQURd9m4+1St5+JudFKo5P803Iks4mFeNB9SymodP6BJJWBuNhOFQj9w77AVAeg5
# qQpA2dIwp2QTyBHr2h9eWSTkMBVj9mV6+WI5SaW+vDZW7PhJTbysd9v9WB3Xt6ql
# Ei8m47pcTy8+k/OfhziKiuzNQXqfC7KcoRD/6up8OZBsU0qxr7n5nh/iRfAp1QXF
# TBQONBZSGIdHAyVRYYX033VoC8v71rizEKCpH97Pxbwcn9eq9K7W8h5v4npsMUoq
# CS/c8mQwylDQGx15dHYV6NlcVFdjXD11l7qCrIy/unH5OlZtgx58QJRXRbGgQyBd
# STpEpwuj3i5Qc52Z9m7hd7yCGCXKujf83hUQpOPx1w8+84EbEUTHVAfq4cpORaGW
# gY8NJy6txmd3wpS1MeXrOaVAMczTgzAZ+yZBWIqdgQBgTxEeXldEToZOrRkxvn1I
# jIlfr4I4NWJz+Rb52FshLVnkA/wdoad789Eb7XZDNKd4oMmnc636TgauaaVZP2LL
# oU0JD/fYr53hwBn4uXu5ZsSfpnqAT60S7szJm/Na882xEoyRzLJ+UVbXOlHLO63D
# KkAtdz1CDuwWxgRE1drnwplepT06dz+1yTr5p1AkUz21bzE6cT/8/kjh4OPzggYY
# qrOBQPfuKEL5ZJPcN9jRgEpYvRlq5ucCAwEAAaOCAY4wggGKMB8GA1UdIwQYMBaA
# FDp0pQxnxkJQwv21/Me7KTSC9Hq5MB0GA1UdDgQWBBRhEOl6Eq9RxIXU8s+kdA9Q
# zSCv+DAOBgNVHQ8BAf8EBAMCBsAwDAYDVR0TAQH/BAIwADAWBgNVHSUBAf8EDDAK
# BggrBgEFBQcDCDBKBgNVHSAEQzBBMAgGBmeBDAEEAjA1BgwrBgEEAbIxAQIBAwgw
# JTAjBggrBgEFBQcCARYXaHR0cHM6Ly9zZWN0aWdvLmNvbS9DUFMwSgYDVR0fBEMw
# QTA/oD2gO4Y5aHR0cDovL2NybC5zZWN0aWdvLmNvbS9TZWN0aWdvUHVibGljVGlt
# ZVN0YW1waW5nQ0FSNDEuY3JsMHoGCCsGAQUFBwEBBG4wbDBFBggrBgEFBQcwAoY5
# aHR0cDovL2NydC5zZWN0aWdvLmNvbS9TZWN0aWdvUHVibGljVGltZVN0YW1waW5n
# Q0FSNDEuY3J0MCMGCCsGAQUFBzABhhdodHRwOi8vb2NzcC5zZWN0aWdvLmNvbTAN
# BgkqhkiG9w0BAQwFAAOCAgEAA+o9jdGszfoZepOmygef1OlbkjrPd2QW9z3M8vVb
# QSCruPeO2eRsC9GhZ4CMZfhkrixayYD67gQkbyiRCbJu5L/i0NQjlQhBvbWfiEba
# +KHFKGud5YHRWhDZUtDeMIJGZG0BD7/sftZUo2Ifk+CXi/ZlM50+xK3OkqeXVi5G
# ubDD/5txmYuqCT3T3LAilmoB+5th9sQxiMhyQuT3R/aYb4vypoZJLYklUzTalXle
# W1nV9s4UROlE389CHDKAi/fepRSMnV8TghODDQxwzNGrOJZ04k/yhzHHDupfHPU5
# 1FYJqXIvWq9SAAWdlNV1JGIxhkp/TAtxBwz/Vd/VbgVb2d9/wRFfxFkka39O0+4x
# aZSl/oEK/1DqjxjJRO2Se9lGlJDScu21Zd23Cys3aYyB8y5H/+DFWtVe8PMKgr+V
# uIDp0Rk5bneVDAEW0TPAT8Ufwl2F6DJiDg/KZk5NmsYES+CxvF7bnISEnQh0ZrWn
# AJixquV0mElUx01wA5TuPIgyodxzNq/fC0hen9LBtdnfFfSZ+wt8A1Injsbio+DH
# Vq1voYiVNpBfO7+nh9NB4AhRXNldPgr3zgjJ+47s0uNYy2iDXAZSlkP3ym/7gy31
# jlu989SNpRWO14/LUNV2LSuXkRI1iLTPI6ZdXG0DnPPG7UftF0tk5m6BP9eNfr2t
# j1sxggW7MIIFtwIBATBiME4xHjAcBgNVBAMMFXdvcmtwbGFjZWNsb3VkaHViLmNv
# bTEsMCoGCSqGSIb3DQEJARYdY29udGFjdEB3b3JrcGxhY2VjbG91ZGh1Yi5jb20C
# EB5u7zvHOOGzRDjI8QMf4mgwDQYJYIZIAWUDBAIBBQCggYQwGAYKKwYBBAGCNwIB
# DDEKMAigAoAAoQKAADAZBgkqhkiG9w0BCQMxDAYKKwYBBAGCNwIBBDAcBgorBgEE
# AYI3AgELMQ4wDAYKKwYBBAGCNwIBFTAvBgkqhkiG9w0BCQQxIgQgpOJI9qxFZPPo
# ps47selqv6I83umJPiL+po9SVoPDx0AwDQYJKoZIhvcNAQEBBQAEggGAcxnqE8uj
# Dv8emKec1QHUbW2celjTa+rd9/sw06BcQpArE1ygXz8v0EBXVrpjU6BXJuQ5L/yI
# nTESnhxIHw7tpq8Fh62yUQ+NH7dzb4Abd8J5Tv8HT2rfRTRVXRMOXPSRAaEAhKHR
# 4MKcfjLqoD8lR6bIkmZe+ZVCLCbbWIuJm4F50TJx+yMUbxB+zn2K+hCsoDsySYDr
# XUtcmVyahwFsGOz394vG/jTscrrYbpq00uGJktl2jDBzNSN9/BoZIWQfVC57x1wX
# hHuNyw2PSHKpr8TtEmPD2/q6D0j5DNvtv65//klchU55gKiiMDhb9jtRIOImBvRZ
# tbftgvSq9YMjctZoBVE009i2f8V7SPc7fvThNMcKQEjQMsdnTDTZbsYRRjSkhWK9
# ccDsK9TtOWhxtquZIkc8FG0L+rCzTsP9xIhAwkCQGlWAX5rN9rb8UNsWD/X3CmuX
# r9pHg+in5vVgNp0uhm38Y3UO3TQTQ0XURLdsnoyUOKIj61ileREKjkvvoYIDIzCC
# Ax8GCSqGSIb3DQEJBjGCAxAwggMMAgEBMGowVTELMAkGA1UEBhMCR0IxGDAWBgNV
# BAoTD1NlY3RpZ28gTGltaXRlZDEsMCoGA1UEAxMjU2VjdGlnbyBQdWJsaWMgVGlt
# ZSBTdGFtcGluZyBDQSBSNDECEQDnTvJVsFBP+tum3/f8i6MVMA0GCWCGSAFlAwQC
# AgUAoHkwGAYJKoZIhvcNAQkDMQsGCSqGSIb3DQEHATAcBgkqhkiG9w0BCQUxDxcN
# MjYxMTE5MDgzNTIwWjA/BgkqhkiG9w0BCQQxMgQwYcmjldNoklEpF4lnmNuNu7hk
# A1E4MxKM3oECPmE2JPLgvIB8mDqKeWTyENLeD1w1MA0GCSqGSIb3DQEBAQUABIIC
# ADv6BLFz0XnHoVsuJBlALTrmH2MiHBzV6kQg8w2TslvPfPCsoxwrg/LyCVKMSLIt
# P4+jpWYLZzpRBxNo7eNa90rfkkzco0hFJaqVACv/XRaz5tbAZt6TliIqd1C4AkKj
# zmsK2qAQqnR54Y9Imvo+u9qvfx2SfSA6H4MTcq2Fiz5RN8yb4zN+QWZ+a4SJXXAd
# hGymoDU1hztP0mdnRWr0n/kW3kKYviJEGSYjb6D4UWKUz/0wqp98nRznYY+ZhWSq
# YRSUV17CUmSmSuIClMvJ5Wc1lg6xopzjTUT8DqTmTq8hd3qkMqMisZKT36NEROLr
# ytk5R9+Inyjn7YlTdGSRMKiiphmYH2+YYMNe+5M47XxtKqyM+BBzPzdGdK9mjlyp
# 64b9og/8EQdSMl2VGIsqxQkB7iHe4a/b6OZBlGudYwctir688FXO+sr6c6/fpDeF
# VD0xUtiNkRJT3XcDKRl8cNMKBQQa1huK+8uFjyS6SijY1kN3ga/3Lxx7aQCF10E9
# R5+GoZTxeSNewAW/hxLrLSvOZU+sQpXlkTNTa+q5JUuretxbCPYJcPXAhcs75r5A
# fvGCBbmOzLs9/OFWo0dsEcgc8gURJg5Fbx1kj/YFQW/u1MD8DUzGQZO7sSZ68DMN
# e3pQSul64Qwnu/FmvrJtqvDMl8CQWmlYsok0rHe93FNd
# SIG # End signature block
