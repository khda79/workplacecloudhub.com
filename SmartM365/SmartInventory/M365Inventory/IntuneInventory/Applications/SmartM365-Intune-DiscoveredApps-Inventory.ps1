<#
.SYNOPSIS
    Intune-DiscoveredApps-Inventory
    Retrieves discovered applications for all Intune platforms via Microsoft Graph API.

.DESCRIPTION
    Connects to Microsoft Graph using service principal with certificate authentication.
    Retrieves all discovered applications and their associated managed devices.
    Repeated catalog identities require two consecutive stable identity snapshots
    (at most four complete reads). Compatible name-case/count variants require
    full fresh relations; raw variants and page positions remain in the run log.
    Produces two CSV exports:
      - Summary            : one row per native app/version (name, publisher, platform, device count)
      - AppDeviceRelations : one compact row per app / device pair (TenantKey, AppId, DeviceId)
    Both files are written to the DATA-ALL output folder (DiscoveredAppsCsvLogFolderPath) and copied to DATA-LAST (LatestCsvFolderPath).

.PARAMETER OutputPath
    Overrides the default output path (local configuration DiscoveredAppsCsvLogFolderPath).
    If omitted, the path is resolved from the local configuration (DiscoveredAppsCsvLogFolderPath).

.PARAMETER Connect
    Forces a (re)connection to Microsoft Graph (disconnects any existing session first).

.PARAMETER MaxApps
    Optional. Limits the number of apps processed (0 = no limit).
    Use a small value (e.g. 10) for testing before a full run.

.PARAMETER DryRun
    If specified, collects and logs data but does not write CSV files.

.PARAMETER FreshDeviceDetails
    Starts a full app/device acquisition without reusing a previous checkpoint.
    Preserves previous checkpoint bytes and partial CSVs. Requires All mode and
    no item/app limit; cannot be combined with the destructive ResetResume switch.

.PARAMETER ResumeVerifiedFreshCheckpoint
    Explicitly resumes one verified full fresh checkpoint. Requires FreshDeviceDetails
    and the SHA-256 hashes of the checkpoint and its partial CSV. The old files are
    preserved; any mismatch stops before relation acquisition or publication.

.PARAMETER DelayMs
    Milliseconds to wait between each managedDevices Graph call to avoid throttling.
    Default: 300. Increase if 429 errors persist (e.g. 500 or 1000).

.PARAMETER RelationSource
    Graph (default) reads every app/device relation from Graph. Export reads them from
    the Intune AppInvRawData export (ApplicationKey and DeviceId only), then compares a
    Graph sample set by set: every catalog app absent from the export, the largest apps,
    catalog count mismatches and random apps. Every export key absent from the catalog is
    resolved by Graph: 404 = stale key (dropped); 200 = an app the catalog listing missed,
    added to the catalog only when its device set equals Graph exactly (1.43). Any other
    difference or failure falls back to the Graph method in the same run; nothing from the
    export is published then. Local key: RelationSource.

.PARAMETER RelationExportVerifyRandomApps
    Number of random apps compared with Graph in Export mode (default 50).

    Catalog listing: when a read repeats rows, the catalog is accepted only once two complete
    reads agree. Since 1.44 they need not be consecutive, provided every read in between only
    repeated rows of the agreed scope (more duplicates, no app outside it).
    Since 1.45 a repeated app id reported once with platform 'unknown' and once with a known
    platform keeps the known one; two different known platforms still stop the run.
    Version : 1.45

.VERSION
1.45
.REQUIREMENTS
    PowerShell 7+.
    Modules: SmartM365.Core; Microsoft.Graph.Authentication.
    Minimum Graph application permissions: DeviceManagementApps.Read.All; DeviceManagementManagedDevices.Read.All.
    Conditional: Sites.Selected write is required only when SharePoint upload is enabled.
.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Script  : Intune-DiscoveredApps-Inventory
    Version : 1.45
    Requires: Microsoft.Graph.Authentication module
              SmartM365.Core module (Modules\SmartM365.Core\SmartM365.Core.psd1)
    Local configuration: DiscoveredAppsCsvLogFolderPath -> output folder (DATA-ALL\M365-Inventory\Output-Windows-Discovered apps)
              LatestCsvFolderPath -> DATA-LAST folder (GlobalPath / copy destination)
    Graph permission required (application): DeviceManagementApps.Read.All
    Minimum application permissions: DeviceManagementApps.Read.All, DeviceManagementManagedDevices.Read.All
#>

param(
    [string]$Tenant = 'test',
[string]$OutputPath,
    [switch]$Connect,
    [ValidateRange(0, [int]::MaxValue)]
    [int]$MaxApps = 0,
    [switch]$DryRun,

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 5000)]
    [int]$DelayMs = 300,

    [Parameter(Mandatory = $false)]
    [ValidateSet('All', 'None', 'NonZero', 'Top')]
    [string]$DeviceDetailMode = 'All',

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, [int]::MaxValue)]
    [int]$TopAppsByDeviceCount = 500,

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, [int]::MaxValue)]
    [int]$ProgressEveryApps = 250,

    [Parameter(Mandatory = $false)]
    [switch]$ResetResume,

    [Parameter(Mandatory = $false)]
    [switch]$FreshDeviceDetails,

    [Parameter(Mandatory = $false)]
    [switch]$ResumeVerifiedFreshCheckpoint,

    [Parameter(Mandatory = $false)]
    [string]$ExpectedResumeCheckpointSha256,

    [Parameter(Mandatory = $false)]
    [string]$ExpectedResumePartialSha256,

    [Parameter(Mandatory = $false)]
    [switch]$RefreshDeviceDetailCache,

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, [int]::MaxValue)]
    [int]$DeviceDetailCacheMaxAgeDays = 7,

    [Parameter(Mandatory = $false)]
    [ValidateSet('Graph', 'Export')]
    [string]$RelationSource = 'Graph',

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 100000)]
    [int]$RelationExportVerifyRandomApps = 50,
    [int]$MaxItems = 0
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
if ($PSBoundParameters.ContainsKey('MaxItems') -and $MaxItems -gt 0) {
    $global:SmartM365MaxItems = [int]$MaxItems
    $global:SmartM365TestMaxItems = [int]$MaxItems
    $global:SmartM365IsMaxItemsRun = $true
    foreach ($smartM365LimitName in @('TopUsers','TopMailboxes','MaxDevices','MaxSites','MaxTeams','MaxApps','MaxPolicies','Limit','MaxPages')) {
        $smartM365LimitVariable = Get-Variable -Name $smartM365LimitName -Scope Script -ErrorAction SilentlyContinue
        if ($smartM365LimitVariable -and -not $PSBoundParameters.ContainsKey($smartM365LimitName) -and $null -ne $smartM365LimitVariable.Value) {
            Set-Variable -Name $smartM365LimitName -Value ([int]$MaxItems) -Scope Script
        }
    }
}
# A bounded app run must never replace canonical complete inventory files.
if ($MaxApps -gt 0) {
    $global:SmartM365MaxItems = [int]$MaxApps
    $global:SmartM365TestMaxItems = [int]$MaxApps
    $global:SmartM365IsMaxItemsRun = $true
}
$tenantContextPath = & {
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
. $tenantContextPath
$script:SmartM365GlobalConfig = Initialize-SmartM365TenantContext -Tenant $Tenant -StartPath $PSScriptRoot

# ==========================================================
# PowerShell 7 minimum
# ==========================================================
if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host "This script requires PowerShell 7 or later." -ForegroundColor Red
    Write-Host "Current PowerShell version: $($PSVersionTable.PSVersion)" -ForegroundColor Yellow
    $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(1); exit $smartM365RunGuard.ExitCode
}

# Avoid PS function-capacity issues
$MaximumFunctionCount = 32768

# ==========================================================
# App-only authentication parameters
# ==========================================================
function Get-ScriptLocalConfig {
    param()
    Read-SmartM365ScriptConfiguration -ScriptPath $PSCommandPath
}

function Resolve-SmartM365ConfigValue {
    param([AllowNull()]$Value)
    Resolve-SmartM365ConfigurationTokens -Value $Value -Config $script:SmartM365GlobalConfig
}
function Get-ScriptLocalConfigValue {
    param([Parameter(Mandatory)]$Config, [Parameter(Mandatory)][string]$Name, [AllowNull()]$DefaultValue = $null)
    Get-SmartM365ConfigurationValue -Name $Name -LocalConfig $Config -EffectiveConfig $script:SmartM365GlobalConfig -DefaultValue $DefaultValue -EffectiveFallback Blank
}

$ScriptLocalConfig = Get-ScriptLocalConfig


$global:RetentionMaxCSV = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'RetentionMaxCSV' -DefaultValue 30)
$global:RetentionMaxLogs = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'RetentionMaxLogs' -DefaultValue 30)

$global:EnableSharePointUpload = [bool](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'EnableSharePointUpload' -DefaultValue $false)
$global:SharePointSiteHostname = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'SharePointSiteHostname' -DefaultValue ''
$global:SharePointSitePath = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'SharePointSitePath' -DefaultValue ''
$global:SharePointLibraryDisplayName = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'SharePointLibraryDisplayName' -DefaultValue 'Documents'
$global:SharePointTargetFolderPath = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'SharePointTargetFolderPath' -DefaultValue ''
$AppId = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'AppId' -DefaultValue '00000000-0000-0000-0000-000000000000'
$TenantId = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'TenantId' -DefaultValue '00000000-0000-0000-0000-000000000000'
$Thumb = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'Thumb' -DefaultValue '0000000000000000000000000000000000000000'

# ==========================================================
# Import SmartM365.Core module
# ==========================================================
$modulePath = & { $d = $PSScriptRoot; while ($d) { $p = Join-Path $d 'Modules\SmartM365.Core\SmartM365.Core.psd1'; if (Test-Path -LiteralPath $p) { return $p }; $parent = Split-Path -Path $d -Parent; if ($parent -eq $d) { break }; $d = $parent }; throw 'SmartM365.Core module not found.' }
try {
    Import-Module -Name $modulePath -MinimumVersion '1.0.121' -ErrorAction Stop
} catch {
    Write-Host "Failed to import SmartM365.Core module from '$modulePath': $_" -ForegroundColor Red
    $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(1); exit $smartM365RunGuard.ExitCode
}

# ==========================================================
# Script metadata
# ==========================================================
$ScriptVersion = "1.45"
$TaskName      = "$([System.IO.Path]::GetFileNameWithoutExtension($PSCommandPath)) v$ScriptVersion"
$OutputPath = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'DiscoveredAppsCsvLogFolderPath' -DefaultValue $OutputPath
if (-not $PSBoundParameters.ContainsKey('DelayMs')) {
    $DelayMs = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'GraphRequestDelayMs' -DefaultValue 100)
}
if (-not $PSBoundParameters.ContainsKey('DeviceDetailMode')) {
    $DeviceDetailMode = [string](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'DeviceDetailMode' -DefaultValue 'All')
}
if ($DeviceDetailMode -notin @('All', 'None', 'NonZero', 'Top')) {
    throw "Invalid DeviceDetailMode '$DeviceDetailMode'. Valid values: All, None, NonZero, Top."
}
function Assert-DiscoveredAppsFreshDeviceDetailsOptions {
    [CmdletBinding()]
    param([switch]$FreshDeviceDetails, [string]$Mode, [int]$MaxApps, [int]$MaxItems, [switch]$ResetResume,
        [switch]$ResumeVerifiedFreshCheckpoint, [string]$ExpectedResumeCheckpointSha256, [string]$ExpectedResumePartialSha256,
        [switch]$DryRun)
    if ($ResumeVerifiedFreshCheckpoint) {
        if (-not $FreshDeviceDetails -or $DryRun -or $ResetResume) {
            throw 'ResumeVerifiedFreshCheckpoint requires FreshDeviceDetails and forbids DryRun and ResetResume.'
        }
        if ($ExpectedResumeCheckpointSha256 -cnotmatch '^[0-9A-Fa-f]{64}$' -or $ExpectedResumePartialSha256 -cnotmatch '^[0-9A-Fa-f]{64}$') {
            throw 'ResumeVerifiedFreshCheckpoint requires both 64-character SHA-256 hashes.'
        }
    } elseif ($ExpectedResumeCheckpointSha256 -or $ExpectedResumePartialSha256) {
        throw 'Resume hashes require ResumeVerifiedFreshCheckpoint.'
    }
    if (-not $FreshDeviceDetails) { return }
    if ($ResetResume) { throw 'FreshDeviceDetails cannot be combined with ResetResume; previous state must be preserved.' }
    if ($Mode -ne 'All' -or $MaxApps -ne 0 -or $MaxItems -ne 0) {
        throw 'FreshDeviceDetails requires DeviceDetailMode=All, MaxApps=0 and MaxItems=0.'
    }
}
Assert-DiscoveredAppsFreshDeviceDetailsOptions -FreshDeviceDetails:$FreshDeviceDetails -Mode $DeviceDetailMode -MaxApps $MaxApps -MaxItems $MaxItems -ResetResume:$ResetResume -ResumeVerifiedFreshCheckpoint:$ResumeVerifiedFreshCheckpoint -ExpectedResumeCheckpointSha256 $ExpectedResumeCheckpointSha256 -ExpectedResumePartialSha256 $ExpectedResumePartialSha256 -DryRun:$DryRun
if (-not $PSBoundParameters.ContainsKey('TopAppsByDeviceCount')) {
    $TopAppsByDeviceCount = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'TopAppsByDeviceCount' -DefaultValue 500)
}
if ($TopAppsByDeviceCount -lt 1) {
    throw "TopAppsByDeviceCount must be greater than 0."
}
if (-not $PSBoundParameters.ContainsKey('ProgressEveryApps')) {
    $ProgressEveryApps = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'ProgressEveryApps' -DefaultValue 250)
}
if (-not $PSBoundParameters.ContainsKey('DeviceDetailCacheMaxAgeDays')) {
    $DeviceDetailCacheMaxAgeDays = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'DeviceDetailCacheMaxAgeDays' -DefaultValue 7)
}
if (-not $PSBoundParameters.ContainsKey('RelationSource')) {
    $RelationSource = [string](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'RelationSource' -DefaultValue 'Graph')
}
if ($RelationSource -notin @('Graph', 'Export')) {
    throw "Invalid RelationSource '$RelationSource'. Valid values: Graph, Export."
}
if (-not $PSBoundParameters.ContainsKey('RelationExportVerifyRandomApps')) {
    $RelationExportVerifyRandomApps = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'RelationExportVerifyRandomApps' -DefaultValue 50)
}
$script:RelationExportVerifyTopApps = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'RelationExportVerifyTopApps' -DefaultValue 10)
$script:RelationExportVerifyMismatchApps = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'RelationExportVerifyMismatchApps' -DefaultValue 20)
$script:RelationExportJobTimeoutSeconds = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'RelationExportJobTimeoutSeconds' -DefaultValue 1800)
$script:RelationSourceUsed = 'Graph'
$script:UsePreviousDeviceDetailCache = -not $RefreshDeviceDetailCache -and $DeviceDetailMode -ne 'All'
$script:GraphMaxRetryAttempts = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'GraphMaxRetryAttempts' -DefaultValue 8)
$script:GraphBatchMaxRetryAttempts = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'GraphBatchMaxRetryAttempts' -DefaultValue 3)
$script:GraphRetryDefaultSeconds = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'GraphRetryDefaultSeconds' -DefaultValue 30)
$script:GraphRetryMaxSeconds = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'GraphRetryMaxSeconds' -DefaultValue 300)
# Statistics
$script:Stat_AppsTotal        = 0
$script:Stat_AppsWindows      = 0
$script:Stat_AppsProcessed    = 0
$script:Stat_AppsSkipped      = 0
$script:Stat_DeviceDetailRows = 0
$script:Stat_DetailAppsSkippedByResume = 0
$script:Stat_DetailAppsFromCache = 0
$script:Stat_DeviceDetailRowsFromCache = 0
$script:DeviceDetailResumePath = ''
$script:DeviceDetailPartialPath = ''
$script:DeviceDetailTimestampedPath = ''
$script:DeviceDetailCompleted = $false
$script:Stat_DetailAppsTargeted = 0
$script:Stat_GraphCalls       = 0
$script:Stat_ThrottleRetries  = 0
$script:Stat_BatchFallbackApps = 0
$script:DeviceDetailResumeContractVersion = 6

# ==========================================================
# Initialize script environment
# ==========================================================
try {
    $InitializeOutputPath = InitializeScriptEnvironment `
        -OutputPathInit $OutputPath `
        -LogFileName    ($MyInvocation.MyCommand.Name -replace '\.ps1$', '')
    . (Join-Path (Split-Path $modulePath -Parent) 'SmartM365-SharePointUploadPolicy.ps1')
    Initialize-SmartM365CollectorUploadContext -LocalConfig $ScriptLocalConfig -GlobalConfig $global:SmartM365GlobalConfig -DataAllRoot $InitializeOutputPath -DataLastRoot (Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LatestCsvFolderPath' -DefaultValue '') -LogAllRoot $global:LogPath -ExternalActionsAllowed (-not $DryRun)
        Start-SmartM365CmdbSourceReceipt -ScriptPath $PSCommandPath -SourceRootPath (Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LatestCsvFolderPath' -DefaultValue '') -ReadOnly:$DryRun
        # The weekly collection runs for about a day: DATA-LAST changes only when it completes.
        Enable-SmartM365StagedSourcePublication
    Start-SmartM365RunTranscript -Path $global:logTranscriptFile -Append

    WriteLog -Message "Script environment initialized at $InitializeOutputPath"
    $OutputPath = $InitializeOutputPath
    WriteLog -Message "Starting $TaskName..."
    WriteLog -Message "MaxApps            : $(if ($MaxApps -eq 0) { 'unlimited' } else { $MaxApps })"
    WriteLog -Message "DryRun             : $DryRun"
    WriteLog -Message "DelayMs            : $DelayMs"
    WriteLog -Message "DeviceDetailMode   : $DeviceDetailMode"
    WriteLog -Message "TopAppsByDeviceCount: $TopAppsByDeviceCount"
    WriteLog -Message "ProgressEveryApps  : $ProgressEveryApps"
    WriteLog -Message "Use previous DeviceDetail cache: $script:UsePreviousDeviceDetailCache"
    WriteLog -Message "DeviceDetail cache max age days: $DeviceDetailCacheMaxAgeDays"
    WriteLog -Message "Graph batch max retry attempts: $script:GraphBatchMaxRetryAttempts"
    WriteLog -Message "RefreshDeviceDetailCache: $RefreshDeviceDetailCache"
    WriteLog -Message "ResetResume        : $ResetResume"
    WriteLog -Message "FreshDeviceDetails : $FreshDeviceDetails"
    WriteLog -Message "ResumeVerifiedFreshCheckpoint: $ResumeVerifiedFreshCheckpoint"
    WriteLog -Message ("RelationSource     : {0} (verification: random={1}; top={2}; countMismatch={3}; jobTimeout={4}s)" -f $RelationSource, $RelationExportVerifyRandomApps, $script:RelationExportVerifyTopApps, $script:RelationExportVerifyMismatchApps, $script:RelationExportJobTimeoutSeconds)
} catch {
    Write-Host "Initialization failed: $_" -ForegroundColor Red
    $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(1); exit $smartM365RunGuard.ExitCode
}

# ==========================================================
# Helpers
# ==========================================================

# Graph connectivity check
function Test-GraphConnection {
    try {
        Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/organization" -ErrorAction Stop | Out-Null
        return $true
    } catch {
        return $false
    }
}

# Paginated Graph request with transient retry
function Get-ShortGraphErrorMessage {
    [CmdletBinding()]
    param([AllowNull()]$ErrorRecord)

    $message = if ($ErrorRecord -and $ErrorRecord.Exception) { [string]$ErrorRecord.Exception.Message } else { [string]$ErrorRecord }
    $message = ($message -replace '\s+', ' ').Trim()
    if ($message.Length -gt 500) { return ($message.Substring(0, 500) + '...') }
    return $message
}

function Get-DiscoveredAppsGraphHttpErrorMessage {
    [CmdletBinding()]
    param(
        [AllowNull()]$Response,
        [int]$StatusCode
    )

    $message = ''
    try { $message = [string]$Response.error.message } catch {}
    if ([string]::IsNullOrWhiteSpace($message)) { $message = "HTTP $StatusCode" }
    $message = ($message -replace '\s+', ' ').Trim()
    if ($message.Length -gt 500) { return ($message.Substring(0, 500) + '...') }
    return $message
}

function Get-GraphRetryDelaySeconds {
    [CmdletBinding()]
    param(
        [AllowNull()]$ErrorRecord,
        [int]$Attempt,
        [int]$DefaultSeconds = 30,
        [int]$MaximumSeconds = 300
    )

    $retryAfter = $null
    try {
        if ($ErrorRecord.Exception.Response -and $ErrorRecord.Exception.Response.Headers) {
            $retryAfter = @($ErrorRecord.Exception.Response.Headers.GetValues('Retry-After') | Select-Object -First 1)[0]
        }
    } catch {}
    if (-not $retryAfter) { try { $retryAfter = $ErrorRecord.Exception.Data['Retry-After'] } catch {} }

    $seconds = 0
    if ($retryAfter -and [int]::TryParse([string]$retryAfter, [ref]$seconds) -and $seconds -gt 0) {
        return [math]::Min($seconds, $MaximumSeconds)
    }

    $backoff = [math]::Min($MaximumSeconds, $DefaultSeconds * [math]::Pow(2, [math]::Max(0, $Attempt - 1)))
    return [int]($backoff + (Get-Random -Minimum 0 -Maximum 5))
}

function Get-GraphBatchResponseRetryDelaySeconds {
    [CmdletBinding()]
    param(
        [AllowNull()]$Response,
        [int]$Attempt,
        [int]$DefaultSeconds = 30,
        [int]$MaximumSeconds = 300
    )

    $retryAfter = $null
    try {
        $headers = $Response.headers
        if ($headers -is [System.Collections.IDictionary]) {
            foreach ($key in $headers.Keys) {
                if ([string]$key -ieq 'Retry-After') {
                    $retryAfter = $headers[$key]
                    break
                }
            }
        }
        elseif ($headers) {
            $headerProperty = $headers.PSObject.Properties['Retry-After']
            if ($headerProperty) { $retryAfter = $headerProperty.Value }
        }
    } catch {}

    $seconds = 0
    if ($retryAfter -and [int]::TryParse([string]$retryAfter, [ref]$seconds) -and $seconds -gt 0) {
        return [math]::Min($seconds, $MaximumSeconds)
    }

    $backoff = [math]::Min($MaximumSeconds, $DefaultSeconds * [math]::Pow(2, [math]::Max(0, $Attempt - 1)))
    return [int]($backoff + (Get-Random -Minimum 0 -Maximum 5))
}
function Invoke-GraphPagedRequest {
    param(
        [Parameter(Mandatory = $true)] [string]$InitialUri,
        [Parameter(Mandatory = $false)] [int]$MaxRetries = $script:GraphMaxRetryAttempts,
        [Parameter(Mandatory = $false)] [int]$DefaultRetrySeconds = $script:GraphRetryDefaultSeconds,
        [Collections.Generic.List[object]]$PageEvidence
    )

    if ($MaxRetries -lt 1) { $MaxRetries = 1 }
    $allItems = [System.Collections.Generic.List[psobject]]::new()
    $visitedUris = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $currentUri = $InitialUri
    $pageNumber = 0

    while ($null -ne $currentUri) {
        if (-not $visitedUris.Add([string]$currentUri)) {
            throw "Graph pagination returned a repeated @odata.nextLink; collection is incomplete. Uri=$currentUri"
        }
        $success = $false

        for ($attempt = 1; -not $success -and $attempt -le $MaxRetries; $attempt++) {
            try {
                $script:Stat_GraphCalls++
                $graphStatusCode = $null
                $graphResponseHeaders = $null
                $response = Invoke-MgGraphRequest -Method GET -Uri $currentUri -OutputType PSObject -SkipHttpErrorCheck -StatusCodeVariable graphStatusCode -ResponseHeadersVariable graphResponseHeaders -ErrorAction Stop
                $statusCode = 0
                try { $statusCode = [int]$graphStatusCode } catch {}
                if ($statusCode -lt 200 -or $statusCode -ge 300) {
                    $message = Get-DiscoveredAppsGraphHttpErrorMessage -Response $response -StatusCode $statusCode
                    $isTransient = $statusCode -notin @(401, 403) -and ($statusCode -in @(408, 409, 429, 500, 502, 503, 504) -or $message -match 'TooManyRequests|throttl|timeout|temporarily unavailable|InternalServerError')
                    if (-not $isTransient -or $attempt -ge $MaxRetries) {
                        throw ("Graph request failed. Status={0}; Attempts={1}; Uri={2}; Message={3}" -f $statusCode, $attempt, $currentUri, $message)
                    }

                    # The HTTP-status path has no error record: Retry-After comes from the response headers.
                    $headerRecord = $null
                    $serverRetryAfter = $null
                    try { if ($graphResponseHeaders) { $serverRetryAfter = @($graphResponseHeaders['Retry-After'])[0] } } catch { $serverRetryAfter = $null }
                    if ($serverRetryAfter) {
                        $headerException = [Exception]::new('Retry-After from the Graph response.')
                        $headerException.Data['Retry-After'] = [string]$serverRetryAfter
                        $headerRecord = [Management.Automation.ErrorRecord]::new($headerException, 'GraphRetryAfter', 'NotSpecified', $null)
                    }
                    $retryAfter = Get-GraphRetryDelaySeconds -ErrorRecord $headerRecord -Attempt $attempt -DefaultSeconds $DefaultRetrySeconds -MaximumSeconds $script:GraphRetryMaxSeconds
                    $script:Stat_ThrottleRetries++
                    WriteLog -Message ("Graph transient failure on [$currentUri]. Status={0}; attempt {1}/{2}; waiting {3}s." -f $statusCode, $attempt, $MaxRetries, $retryAfter) 'INFO'
                    Start-Sleep -Seconds $retryAfter
                    continue
                }

                if ($null -eq $response -or $null -eq $response.PSObject.Properties['value']) {
                    throw "Graph collection response is invalid because the value property is missing. Uri=$currentUri"
                }
                if ($null -eq $response.value -or $response.value -isnot [System.Collections.IList]) {
                    throw "Graph collection value must be an array. Uri=$currentUri"
                }
                $pageNumber++
                $position = 0
                foreach ($item in $response.value) {
                    $position++
                    if ($null -eq $item) { throw "Graph collection contains a null record. Page=$pageNumber; Position=$position; Uri=$currentUri" }
                    $allItems.Add($item)
                    if ($null -ne $PageEvidence) {
                        $PageEvidence.Add([pscustomobject]@{ Page=$pageNumber; Position=$position; Record=$item })
                    }
                }

                $currentUri = if ($response.PSObject.Properties.Name -contains '@odata.nextLink') {
                    $response.'@odata.nextLink'
                } else { $null }
                if ($null -ne $currentUri -and ($currentUri -isnot [string] -or [string]::IsNullOrWhiteSpace($currentUri))) {
                    throw 'Graph pagination returned an invalid @odata.nextLink; collection is incomplete.'
                }

                $success = $true
            } catch {
                $classification = Test-SmartM365GraphRetryableError -ErrorRecord $_ -RetryConflict
                $statusCode = $classification.StatusCode
                $message = Get-ShortGraphErrorMessage -ErrorRecord $_
                if (-not $statusCode -and $message -match 'TooManyRequests|\b429\b') { $statusCode = 429 }
                $isTransient = $classification.Retry -or ($statusCode -eq 429)

                if (-not $isTransient -or $attempt -ge $MaxRetries) {
                    $statusText = if ($statusCode) { $statusCode } else { 'unknown' }
                    throw ("Graph request failed. Status={0}; Attempts={1}; Uri={2}; Message={3}" -f $statusText, $attempt, $currentUri, $message)
                }

                $retryAfter = Get-GraphRetryDelaySeconds -ErrorRecord $_ -Attempt $attempt -DefaultSeconds $DefaultRetrySeconds -MaximumSeconds $script:GraphRetryMaxSeconds
                $script:Stat_ThrottleRetries++
                $statusRetryText = if ($statusCode) { $statusCode } else { 'unknown' }
                WriteLog -Message ("Graph transient failure on [$currentUri]. Status={0}; attempt {1}/{2}; waiting {3}s." -f $statusRetryText, $attempt, $MaxRetries, $retryAfter) "INFO"
                Start-Sleep -Seconds $retryAfter
            }
        }
    }

    return $allItems
}

function ConvertTo-DiscoveredAppsCatalogSnapshot {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Occurrences,
        [int]$Attempt = 1
    )
    $groups = [Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($occurrence in $Occurrences) {
        $record = $occurrence.Record
        $location = "Snapshot=$Attempt; Page=$($occurrence.Page); Position=$($occurrence.Position)"
        foreach ($field in @('id','displayName','version','publisher','deviceCount','platform')) {
            if ($null -eq $record -or $null -eq $record.PSObject.Properties[$field]) {
                throw "Discovered application field missing: $field; $location"
            }
        }
        foreach ($field in @('id','displayName','platform')) {
            $value = $record.$field
            if ($value -isnot [string] -or [string]::IsNullOrWhiteSpace($value) -or
                ($field -ne 'displayName' -and $value -cne $value.Trim())) {
                throw "Invalid discovered application text identity: $field; $location"
            }
        }
        foreach ($field in @('version','publisher')) {
            if ($null -ne $record.$field -and $record.$field -isnot [string]) {
                throw "Invalid discovered application metadata type: $field; $location"
            }
        }
        $count = $record.deviceCount
        if (($count -isnot [int] -and $count -isnot [long]) -or $count -lt 0 -or $count -gt [int]::MaxValue) {
            throw "Invalid discovered application deviceCount; $location"
        }
        if (-not $groups.ContainsKey($record.id)) { $groups[$record.id] = [Collections.Generic.List[object]]::new() }
        $groups[$record.id].Add($occurrence)
    }
    $apps = [Collections.Generic.List[object]]::new()
    $identityRows = [Collections.Generic.List[string]]::new()
    $variantIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $duplicateIds = 0
    foreach ($id in @($groups.Keys | Sort-Object -CaseSensitive)) {
        $occurrencesForId = $groups[$id]
        $canonical = $occurrencesForId[0].Record
        if ($occurrencesForId.Count -gt 1) {
            $duplicateIds++
            foreach ($occurrence in $occurrencesForId) {
                # Raw variants and page positions stay in the private run log, not in public CSV schemas.
                WriteLog -Message ("Catalog duplicate evidence: Snapshot={0}; Page={1}; Position={2}; Record={3}" -f $Attempt, $occurrence.Page, $occurrence.Position, ($occurrence.Record | ConvertTo-Json -Compress -Depth 4)) 'INFO'
            }
            # Graph can repeat an app with platform 'unknown': missing information, not another platform.
            # The known platform is kept; two different known platforms still conflict below.
            $knownPlatformRecords = @($occurrencesForId | ForEach-Object { $_.Record } | Where-Object { $_.platform -cne 'unknown' })
            if ($knownPlatformRecords.Count -gt 0) { $canonical = $knownPlatformRecords[0] }
            $unknownPlatformMerged = $false
            foreach ($occurrence in $occurrencesForId) {
                $record = $occurrence.Record
                $platformMissing = $record.platform -ceq 'unknown' -and $canonical.platform -cne 'unknown'
                foreach ($field in @('id','version','publisher','platform')) {
                    if ($field -eq 'platform' -and $platformMissing) { continue }
                    if ($record.$field -cne $canonical.$field) {
                        throw "Conflicting discovered application identity: AppId=$id; Field=$field; Snapshot=$Attempt. Raw evidence is in the run log."
                    }
                }
                if (-not [string]::Equals($record.displayName, $canonical.displayName, [StringComparison]::OrdinalIgnoreCase)) {
                    throw "Conflicting discovered application identity: AppId=$id; Field=displayName; Snapshot=$Attempt. Raw evidence is in the run log."
                }
                if ($record.displayName -cne $canonical.displayName -or $record.deviceCount -ne $canonical.deviceCount -or $platformMissing) {
                    [void]$variantIds.Add($id)
                }
                if ($platformMissing) { $unknownPlatformMerged = $true; continue }
                # Deterministic presentation only; never choose or sum a reported counter as ground truth.
                if ([StringComparer]::Ordinal.Compare($record.displayName, $canonical.displayName) -lt 0) { $canonical = $record }
            }
            if ($unknownPlatformMerged) {
                WriteLog -Message ("Catalog platform 'unknown' ignored for a repeated app: Snapshot={0}; AppId={1}; Platform={2}. Its device count comes from fresh relations." -f $Attempt, $id, $canonical.platform) 'INFO'
            }
        }
        $apps.Add($canonical)
        # Counts are volatile. Stability compares the native ID set and compatible business identity.
        $identityRows.Add((@($canonical.id, $canonical.displayName.ToLowerInvariant(), $canonical.version, $canonical.publisher, $canonical.platform) | ConvertTo-Json -Compress))
    }
    $bytes = [Text.Encoding]::UTF8.GetBytes(($identityRows -join "`n"))
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $fingerprint = [BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-', '') } finally { $sha.Dispose() }
    [pscustomobject]@{ Apps=$apps.ToArray(); Fingerprint=$fingerprint; RawCount=$Occurrences.Count; DuplicateIds=$duplicateIds; VariantIds=@($variantIds) }
}

function Get-DiscoveredAppsStableCatalog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidateRange(2,4)][int]$MaxSnapshots = 4
    )
    $snapshots = [Collections.Generic.List[object]]::new()
    $requiresStability = $false
    $variantIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    for ($attempt = 1; $attempt -le $MaxSnapshots; $attempt++) {
        $evidence = [Collections.Generic.List[object]]::new()
        $null = Invoke-GraphPagedRequest -InitialUri $Uri -PageEvidence $evidence
        $snapshot = ConvertTo-DiscoveredAppsCatalogSnapshot -Occurrences $evidence.ToArray() -Attempt $attempt
        foreach ($id in $snapshot.VariantIds) { [void]$variantIds.Add($id) }
        $requiresStability = $requiresStability -or $snapshot.DuplicateIds -gt 0
        WriteLog -Message ("Catalog snapshot {0}: RawRows={1}; UniqueApps={2}; DuplicateIds={3}; VariantIds={4}." -f $attempt, $snapshot.RawCount, $snapshot.Apps.Count, $snapshot.DuplicateIds, $snapshot.VariantIds.Count) 'INFO'
        $agreed = -not $requiresStability
        if (-not $agreed) {
            $currentIds = [Collections.Generic.HashSet[string]]::new([string[]]@($snapshot.Apps | ForEach-Object { [string]$_.id }), [StringComparer]::OrdinalIgnoreCase)
            # Walk back to an earlier identical read. A read in between may only be paging drift:
            # more repeated rows than this read and no app outside this scope. Anything else stops the walk.
            for ($index = $snapshots.Count - 1; $index -ge 0; $index--) {
                $earlier = $snapshots[$index]
                if ($earlier.Fingerprint -ceq $snapshot.Fingerprint) {
                    $agreed = $true
                    if ($index -lt $snapshots.Count - 1) {
                        WriteLog -Message ("Catalog snapshot {0} matches snapshot {1}; the reads in between only repeated rows of this scope (paging drift)." -f $attempt, ($index + 1)) 'INFO'
                    }
                    break
                }
                if ($earlier.DuplicateIds -le $snapshot.DuplicateIds -or
                    @($earlier.Apps | Where-Object { -not $currentIds.Contains([string]$_.id) }).Count -gt 0) { break }
            }
        }
        if ($agreed) {
            return [pscustomobject]@{ Apps=$snapshot.Apps; RawCount=$snapshot.RawCount; SnapshotCount=$attempt; RequiresFreshRelations=($variantIds.Count -gt 0) }
        }
        $snapshots.Add($snapshot)
        if ($attempt -lt $MaxSnapshots) { WriteLog -Message 'Catalog repetition or coverage drift detected; reading the complete catalog again before accepting its scope.' 'INFO' }
    }
    throw "Discovered application catalog did not stabilize after $MaxSnapshots complete snapshots; refusing to publish incomplete or drifting coverage."
}

function Assert-DiscoveredAppsCatalogRelationScope {
    param([bool]$RequiresFreshRelations, [switch]$FreshDeviceDetails, [string]$Mode, [int]$MaxApps, [int]$MaxItems)
    if ($RequiresFreshRelations -and (-not $FreshDeviceDetails -or $Mode -ne 'All' -or $MaxApps -ne 0 -or $MaxItems -ne 0)) {
        throw 'Catalog contains compatible variants with ambiguous reported counts. Use -DeviceDetailMode All -FreshDeviceDetails without app or item limits; partial or reused relations cannot resolve these counts.'
    }
}

function Get-DiscoveredAppsValidatedDeviceIds {
    param([Parameter(Mandatory)][AllowNull()][AllowEmptyCollection()][object[]]$Devices, [Parameter(Mandatory)][string]$AppId)
    if ($null -eq $Devices) { throw "Invalid app/device relation identity: AppId=$AppId; null relation collection." }
    $ids = [Collections.Generic.List[string]]::new()
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($device in $Devices) {
        if ($null -eq $device -or $null -eq $device.PSObject.Properties['id'] -or
            $device.id -isnot [string] -or [string]::IsNullOrWhiteSpace($device.id) -or $device.id -cne $device.id.Trim()) {
            throw "Invalid app/device relation identity: AppId=$AppId; refusing to silently drop a device."
        }
        $ids.Add($device.id)
    }
    foreach ($id in $ids) {
        if (-not $seen.Add($id)) {
            throw "Repeated device identity in app relation pages: AppId=$AppId; coverage cannot be qualified."
        }
    }
    return $ids.ToArray()
}
function Get-DiscoveredAppsStableDeviceIds {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Devices,
        [Parameter(Mandatory)][string]$AppId,
        [Parameter(Mandatory)][string]$InitialUri,
        [ValidateRange(2, 6)][int]$MaxFreshReads = 4
    )
    try {
        return @(Get-DiscoveredAppsValidatedDeviceIds -Devices $Devices -AppId $AppId)
    } catch {
        if ($_.Exception.Message -notlike 'Repeated device identity in app relation pages:*') { throw }
        WriteLog -Message ("Repeated device identity for AppId={0}; rereading the complete relation from its first page." -f $AppId) 'WARNING'
    }
    $previousIds = @()
    $hasPrevious = $false
    for ($read = 1; $read -le $MaxFreshReads; $read++) {
        try {
            $ids = @(Get-DiscoveredAppsValidatedDeviceIds -Devices @(Invoke-GraphPagedRequest -InitialUri $InitialUri) -AppId $AppId)
        } catch {
            if ($_.Exception.Message -notlike 'Repeated device identity in app relation pages:*') { throw }
            $hasPrevious = $false
            WriteLog -Message ("Repeated device identity in fresh relation read {0}/{1}: AppId={2}." -f $read, $MaxFreshReads, $AppId) 'WARNING'
            continue
        }
        if ($hasPrevious) {
            $previousSet = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($id in $previousIds) { [void]$previousSet.Add([string]$id) }
            if ($previousSet.Count -eq $ids.Count -and $previousSet.SetEquals([string[]]$ids)) {
                WriteLog -Message ("Stable complete relation reads accepted: AppId={0}; Devices={1}; FreshReads={2}." -f $AppId, $ids.Count, $read) 'INFO'
                return $ids
            }
            WriteLog -Message ("Fresh relation reads disagree: AppId={0}; attempt={1}/{2}; no relation rows accepted yet." -f $AppId, $read, $MaxFreshReads) 'WARNING'
        }
        $previousIds = $ids
        $hasPrevious = $true
    }
    throw "Repeated or drifting device identities persisted after $MaxFreshReads complete fresh reads: AppId=$AppId; coverage cannot be qualified."
}

function Save-DiscoveredAppsHistoricalSummaries {
    param(
        [Parameter(Mandatory)][string]$WeeklyHistoryRoot,
        [Parameter(Mandatory)][string]$SummaryHistoryRoot,
        [ValidateRange(1, 520)][int]$RetentionWeeks
    )

    $weekFolders = @(Get-ChildItem -LiteralPath $WeeklyHistoryRoot -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '^\d{4}-W\d{2}$' })
    $now = Get-Date
    $currentWeek = '{0}-W{1:00}' -f [Globalization.ISOWeek]::GetYear($now), [Globalization.ISOWeek]::GetWeekOfYear($now)
    $keepWeeks = @(@($weekFolders.Name) + $currentWeek | Sort-Object -Unique -Descending | Select-Object -First $RetentionWeeks)

    foreach ($weekFolder in @($weekFolders | Where-Object { $_.Name -notin $keepWeeks } | Sort-Object Name)) {
        if (Test-Path -LiteralPath (Join-Path $weekFolder.FullName 'upload.pending') -PathType Leaf) {
            throw "Discovered Apps weekly history has a pending upload; detail retention was not applied: $($weekFolder.FullName)"
        }
        $source = Join-Path $weekFolder.FullName 'Intune_DiscoveredApps_Summary.csv'
        if (-not (Test-Path -LiteralPath $source -PathType Leaf)) {
            throw "Weekly Discovered Apps summary is missing; detail retention was not applied: $source"
        }
        $sourceItem = Get-Item -LiteralPath $source
        $sourceHash = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
        $destinationFolder = Join-Path $SummaryHistoryRoot $weekFolder.Name
        $destination = Join-Path $destinationFolder $sourceItem.Name
        $manifestPath = Join-Path $destinationFolder 'summary.manifest.json.txt'
        New-Item -ItemType Directory -Path $destinationFolder -Force -ErrorAction Stop | Out-Null

        if (Test-Path -LiteralPath $destination -PathType Leaf) {
            if ((Get-FileHash -LiteralPath $destination -Algorithm SHA256).Hash -ne $sourceHash) {
                throw "Archived Discovered Apps summary differs from its weekly source: $destination"
            }
        } else {
            Copy-SmartM365FileAtomically -SourcePath $source -DestinationPath $destination
            [IO.File]::SetLastWriteTimeUtc($destination, $sourceItem.LastWriteTimeUtc)
            if ((Get-FileHash -LiteralPath $destination -Algorithm SHA256).Hash -ne $sourceHash) {
                throw "Archived Discovered Apps summary failed SHA256 verification: $destination"
            }
        }

        $sourceTime = $sourceItem.LastWriteTimeUtc.ToString('o', [Globalization.CultureInfo]::InvariantCulture)
        if (Test-Path -LiteralPath $manifestPath -PathType Leaf) {
            $existingManifest = (Read-SmartM365JsonDocument -Path $manifestPath).Document
            if ($existingManifest.Week -ne $weekFolder.Name -or $existingManifest.SHA256 -ne $sourceHash -or
                $existingManifest.SourceLastWriteTimeUtc -ne $sourceTime) {
                throw "Archived Discovered Apps summary manifest differs from its weekly source: $manifestPath"
            }
        } else {
            $manifest = [ordered]@{
                SchemaVersion = 1
                Week = $weekFolder.Name
                FileName = $sourceItem.Name
                SHA256 = $sourceHash
                SourceLastWriteTimeUtc = $sourceTime
            }
            $manifestBytes = [Text.UTF8Encoding]::new($false).GetBytes(($manifest | ConvertTo-Json -Depth 4))
            $null = Write-SmartM365JsonBytesAtomically -Path $manifestPath -Bytes $manifestBytes -ExpectedSHA256 'ABSENT' -Validate {
                param($document)
                if ($document.SchemaVersion -ne 1 -or $document.Week -ne $weekFolder.Name -or $document.SHA256 -ne $sourceHash) {
                    throw 'Archived Discovered Apps summary manifest is invalid.'
                }
            }
        }

        if (Test-SmartM365CollectorUploadEnabled -Category DataAll -Policies $global:SmartM365CollectorUploadPolicies -RunEnabled ([bool]$global:EnableSharePointUpload)) {
            foreach ($path in @($destination, $manifestPath)) {
                $receipt = Invoke-SmartM365SharePointCsvUpload -LocalFilePath $path -EnsureParentFolders
                if (-not $receipt) { throw "Discovered Apps summary archive SharePoint publication failed; detail retention was not applied: $path" }
            }
        }
        WriteLog -Message "Discovered Apps weekly summary preserved before detail retention: $($weekFolder.Name); SHA256=$sourceHash" 'INFO'
    }
}

function Stop-DiscoveredAppsTranscript {
    [CmdletBinding()]
    param()

    try {
        if ($global:logTranscriptFile -and (Test-Path -LiteralPath $global:logTranscriptFile)) {
            Stop-SmartM365RunTranscript | Out-Null
        }
    } catch {}
}

function Get-DiscoveredAppDeviceRelationBatchMap {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Apps,
        [ValidateRange(0, 5000)][int]$DelayMs = 0,
        [int]$MaxRetries = $script:GraphBatchMaxRetryAttempts
    )

    if ($MaxRetries -lt 1) { $MaxRetries = 1 }
    $result = @{}
    $batchUri = "https://graph.microsoft.com/v1.0/" + '$batch'
    for ($offset = 0; $offset -lt $Apps.Count; $offset += 20) {
        if ($offset -gt 0 -and $DelayMs -gt 0) {
            Start-Sleep -Milliseconds $DelayMs
        }
        $last = [math]::Min($offset + 19, $Apps.Count - 1)
        $pendingApps = @($Apps[$offset..$last])

        for ($attempt = 1; $pendingApps.Count -gt 0 -and $attempt -le $MaxRetries; $attempt++) {
            $requests = [System.Collections.Generic.List[object]]::new()
            $requestAppMap = @{}
            $requestId = 1

            foreach ($app in $pendingApps) {
                $localId = [string]$requestId
                $appId = [string]$app.id
                $requestAppMap[$localId] = $app
                [void]$requests.Add(@{
                    id = $localId
                    method = 'GET'
                    url = "/deviceManagement/detectedApps/$appId/managedDevices?`$top=999&`$select=id"
                })
                $requestId++
            }

            $body = @{ requests = $requests } | ConvertTo-Json -Depth 6
            try {
                $script:Stat_GraphCalls++
                $batchStatusCode = $null
                $batchResponse = Invoke-MgGraphRequest -Method POST -Uri $batchUri -Body $body -ContentType 'application/json' -OutputType PSObject -SkipHttpErrorCheck -StatusCodeVariable batchStatusCode -ErrorAction Stop
                $batchHttpStatus = 0
                try { $batchHttpStatus = [int]$batchStatusCode } catch {}
                if ($batchHttpStatus -lt 200 -or $batchHttpStatus -ge 300) {
                    $message = Get-DiscoveredAppsGraphHttpErrorMessage -Response $batchResponse -StatusCode $batchHttpStatus
                    $isTransient = $batchHttpStatus -in @(408, 429, 500, 502, 503, 504) -or $message -match 'TooManyRequests|throttl|timeout|temporarily unavailable|InternalServerError'
                    if ($isTransient -and $attempt -lt $MaxRetries) {
                        $retryAfter = Get-GraphRetryDelaySeconds -ErrorRecord $null -Attempt $attempt -DefaultSeconds $script:GraphRetryDefaultSeconds -MaximumSeconds $script:GraphRetryMaxSeconds
                        $script:Stat_ThrottleRetries++
                        WriteLog -Message ("Discovered Apps relation batch transient failure at app offset {0}; HTTP={1}; attempt {2}/{3}; retrying {4} app(s) in {5}s." -f $offset, $batchHttpStatus, $attempt, $MaxRetries, $pendingApps.Count, $retryAfter) 'INFO'
                        Start-Sleep -Seconds $retryAfter
                        continue
                    }

                    $script:Stat_BatchFallbackApps += $pendingApps.Count
                    WriteLog -Message ("Discovered Apps relation batch path exhausted at app offset {0}; HTTP={1}; Attempts={2}. Sequential fallback will be used for {3} app(s): {4}" -f $offset, $batchHttpStatus, $attempt, $pendingApps.Count, $message) 'INFO'
                    break
                }
            }
            catch {
                $statusCode = $null
                try { if ($_.Exception.Response) { $statusCode = [int]$_.Exception.Response.StatusCode } } catch {}
                $message = Get-ShortGraphErrorMessage -ErrorRecord $_
                $isTransient = $statusCode -in @(408, 409, 429, 500, 502, 503, 504) -or $message -match 'TooManyRequests|throttl|timeout|temporarily unavailable|InternalServerError'
                if ($isTransient -and $attempt -lt $MaxRetries) {
                    $retryAfter = Get-GraphRetryDelaySeconds -ErrorRecord $_ -Attempt $attempt -DefaultSeconds $script:GraphRetryDefaultSeconds -MaximumSeconds $script:GraphRetryMaxSeconds
                    $script:Stat_ThrottleRetries++
                    WriteLog -Message ("Discovered Apps relation batch transient failure at app offset {0}; attempt {1}/{2}; retrying {3} app(s) in {4}s." -f $offset, $attempt, $MaxRetries, $pendingApps.Count, $retryAfter) 'INFO'
                    Start-Sleep -Seconds $retryAfter
                    continue
                }

                $script:Stat_BatchFallbackApps += $pendingApps.Count
                WriteLog -Message ("Discovered Apps relation batch path exhausted at app offset {0} after {1} attempt(s); sequential fallback will be used for {2} app(s): {3}" -f $offset, $attempt, $pendingApps.Count, $message) 'INFO'
                break
            }

            $responsesById = @{}
            foreach ($response in @($batchResponse.responses)) {
                $responsesById[[string]$response.id] = $response
            }

            $retryApps = @()
            $retryDelay = 0
            foreach ($requestIdKey in @($requestAppMap.Keys)) {
                $app = $requestAppMap[$requestIdKey]
                $appId = [string]$app.id
                $response = $responsesById[$requestIdKey]

                if (-not $response) {
                    if ($attempt -lt $MaxRetries) {
                        $retryApps += $app
                        $candidateDelay = Get-GraphBatchResponseRetryDelaySeconds -Response $null -Attempt $attempt -DefaultSeconds $script:GraphRetryDefaultSeconds -MaximumSeconds $script:GraphRetryMaxSeconds
                        $retryDelay = [math]::Max($retryDelay, $candidateDelay)
                    }
                    else {
                        $script:Stat_BatchFallbackApps++
                        WriteLog -Message ("Discovered Apps relation batch returned no sub-response after {0} attempt(s): AppId={1}. Sequential fallback will be used." -f $attempt, $appId) 'INFO'
                    }
                    continue
                }

                $statusCode = [int]$response.status
                if ($statusCode -eq 200) {
                    if ($null -eq $response.body -or $null -eq $response.body.PSObject.Properties['value']) {
                        $script:Stat_BatchFallbackApps++
                        WriteLog -Message ("Discovered Apps relation batch returned an invalid collection body: AppId={0}. Sequential fallback will be used." -f $appId) 'INFO'
                        continue
                    }
                    $devices = [System.Collections.Generic.List[object]]::new()
                    if ($null -eq $response.body.value -or $response.body.value -isnot [System.Collections.IList]) {
                        throw "Graph relation batch collection value must be an array: AppId=$appId"
                    }
                    foreach ($device in $response.body.value) { [void]$devices.Add($device) }
                    $nextLink = if ($response.body.PSObject.Properties['@odata.nextLink']) { $response.body.'@odata.nextLink' } else { $null }
                    if ($null -ne $nextLink -and ($nextLink -isnot [string] -or [string]::IsNullOrWhiteSpace($nextLink))) {
                        throw "Graph relation batch returned an invalid @odata.nextLink: AppId=$appId"
                    }
                    if ($null -ne $nextLink) {
                        foreach ($device in @(Invoke-GraphPagedRequest -InitialUri $nextLink)) { [void]$devices.Add($device) }
                    }
                    $result[$appId] = @($devices)
                    continue
                }

                $isTransient = $statusCode -in @(408, 409, 429, 500, 502, 503, 504)
                if ($isTransient -and $attempt -lt $MaxRetries) {
                    $retryApps += $app
                    $candidateDelay = Get-GraphBatchResponseRetryDelaySeconds -Response $response -Attempt $attempt -DefaultSeconds $script:GraphRetryDefaultSeconds -MaximumSeconds $script:GraphRetryMaxSeconds
                    $retryDelay = [math]::Max($retryDelay, $candidateDelay)
                    continue
                }

                $script:Stat_BatchFallbackApps++
                WriteLog -Message ("Discovered Apps relation batch path exhausted: AppId={0}; HTTP={1}; Attempts={2}. Sequential fallback will be used." -f $appId, $statusCode, $attempt) 'INFO'
            }

            if ($retryApps.Count -gt 0) {
                $script:Stat_ThrottleRetries++
                WriteLog -Message ("Discovered Apps relation batch transient sub-request(s): Apps={0}; attempt {1}/{2}; retrying in {3}s." -f $retryApps.Count, $attempt, $MaxRetries, $retryDelay) 'INFO'
                if ($retryDelay -gt 0) { Start-Sleep -Seconds $retryDelay }
                $pendingApps = @($retryApps)
            }
            else {
                $pendingApps = @()
            }
        }
    }

    return $result
}
function ConvertTo-DiscoveredAppsAppDeviceRelationRecord {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][object]$App,
        [Parameter(Mandatory = $true)][string]$DeviceId
    )

    [pscustomobject]@{
        AppId    = [string]$App.id
        DeviceId = $DeviceId
    }
}

function Write-DiscoveredAppsCsvRows {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows
    )

    $folder = Split-Path -Path $Path -Parent
    if (-not [string]::IsNullOrWhiteSpace($folder) -and -not (Test-Path -LiteralPath $folder)) {
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
    }
    if (-not $Rows -or $Rows.Count -eq 0) {
        if (-not (Test-Path -LiteralPath $Path)) {
            Set-Content -LiteralPath $Path -Value '"TenantKey","AppId","DeviceId"' -Encoding UTF8
        }
        return
    }
    foreach ($row in $Rows) {
        if ([string]::IsNullOrWhiteSpace([string]$row.AppId) -or [string]::IsNullOrWhiteSpace([string]$row.DeviceId)) {
            throw "AppDeviceRelations row validation failed: AppId and DeviceId are mandatory."
        }
    }
    $compactRows = @(
        $Rows |
            Add-SmartM365TenantKey |
            Select-Object TenantKey, AppId, DeviceId
    )
    if (Test-Path -LiteralPath $Path) {
        $compactRows | Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8 -Append
    } else {
        $compactRows | Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8
    }
}


function Get-DiscoveredAppsCsvDataRowCount {
    [CmdletBinding()]
    [OutputType([int64])]
    param([Parameter(Mandatory = $true)][string]$Path)

    [int64]$lineCount = 0
    $reader = [System.IO.StreamReader]::new($Path)
    try {
        while ($null -ne $reader.ReadLine()) { $lineCount++ }
    }
    finally {
        $reader.Dispose()
    }
    if ($lineCount -eq 0) { return 0L }
    return ($lineCount - 1L)
}
function Get-DiscoveredAppsAppDeviceCount {
    [CmdletBinding()]
    param([AllowNull()]$App)

    $count = 0
    try {
        if ($App -and $null -ne $App.deviceCount -and [int]::TryParse([string]$App.deviceCount, [ref]$count)) {
            return $count
        }
    } catch {}
    return 0
}

function Get-DiscoveredAppsTargetAppIdsHash {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$AppIds)

    $normalizedIds = @($AppIds |
        Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } |
        ForEach-Object { ([string]$_).Trim().ToLowerInvariant() } |
        Sort-Object -Unique)
    $payload = [System.Text.Encoding]::UTF8.GetBytes(($normalizedIds -join "`n"))
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        return ([System.BitConverter]::ToString($sha256.ComputeHash($payload))).Replace('-', '').ToLowerInvariant()
    }
    finally {
        $sha256.Dispose()
    }
}
function Get-DiscoveredAppsDeviceDetailCacheManifestPath {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$CsvPath)

    $directory = Split-Path -Path $CsvPath -Parent
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($CsvPath)
    return (Join-Path -Path $directory -ChildPath ("{0}.cache.json" -f $baseName))
}

function ConvertTo-DiscoveredAppsCacheStatsMap {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param([AllowNull()]$Stats)

    $map = @{}
    foreach ($entry in @($Stats)) {
        $id = ([string]$entry.AppId).Trim()
        if ([string]::IsNullOrWhiteSpace($id) -or $map.ContainsKey($id)) { continue }

        $map[$id] = [pscustomobject]@{
            AppId        = $id
            AppName      = [string]$entry.AppName
            AppVersion   = [string]$entry.AppVersion
            Publisher    = [string]$entry.Publisher
            Platform     = [string]$entry.Platform
            Rows         = [int]$entry.Rows
            DeviceRows   = [int]$entry.DeviceRows
            MetadataOk   = [bool]$entry.MetadataOk
            EnrichmentOk = [bool]$entry.EnrichmentOk
        }
    }
    return $map
}

function Read-DiscoveredAppsDeviceDetailCacheManifest {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param([Parameter(Mandatory = $true)][string]$CachePath)

    $manifestPath = Get-DiscoveredAppsDeviceDetailCacheManifestPath -CsvPath $CachePath
    $selectedManifest = Get-SmartM365JsonReadPath -Path $manifestPath -Optional
    if ($selectedManifest) {
        # Parse and resolve conflicting names before cache business-validation catches.
        $manifestDocument = Read-SmartM365JsonDocument -Path $manifestPath
        $manifestPath = $manifestDocument.Path
    }
    $result = [ordered]@{
        Used   = $false
        Path   = $manifestPath
        Stats  = @{}
        Reason = ''
    }

    if (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) {
        $result.Reason = 'manifest not found'
        return [pscustomobject]$result
    }

    try {
        $cacheItem = Get-Item -LiteralPath $CachePath -ErrorAction Stop
        $manifest = $manifestDocument.Document
        if ([int]$manifest.CacheManifestVersion -notin @(1, 2, 3)) {
            $result.Reason = "unsupported manifest version: $($manifest.CacheManifestVersion)"
            return [pscustomobject]$result
        }
        if ([int64]$manifest.SourceCsvLength -ne [int64]$cacheItem.Length) {
            $result.Reason = "manifest source length mismatch: manifest=$($manifest.SourceCsvLength); csv=$($cacheItem.Length)"
            return [pscustomobject]$result
        }

        $statsMap = ConvertTo-DiscoveredAppsCacheStatsMap -Stats $manifest.Stats
        if ($statsMap.Count -eq 0) {
            $result.Reason = 'manifest contains no stats'
            return [pscustomobject]$result
        }

        $result.Used = $true
        $result.Stats = $statsMap
        $result.Reason = 'manifest stats loaded'
        return [pscustomobject]$result
    }
    catch {
        $result.Reason = "failed to read manifest: $_"
        return [pscustomobject]$result
    }
}

function Write-DiscoveredAppsDeviceDetailCacheManifest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$CsvPath,
        [Parameter(Mandatory = $true)][hashtable]$StatsById
    )

    if (-not (Test-Path -LiteralPath $CsvPath -PathType Leaf)) {
        WriteLog -Message "DeviceDetail cache manifest skipped; CSV not found: $CsvPath" 'WARNING'
        return $null
    }

    $csvItem = Get-Item -LiteralPath $CsvPath -ErrorAction Stop
    $manifestPath = Get-DiscoveredAppsDeviceDetailCacheManifestPath -CsvPath $CsvPath
    $manifestFolder = Split-Path -Path $manifestPath -Parent
    if (-not (Test-Path -LiteralPath $manifestFolder)) { New-Item -ItemType Directory -Path $manifestFolder -Force | Out-Null }

    $stats = @($StatsById.Values | Sort-Object AppId | ForEach-Object {
        [pscustomobject]@{
            AppId        = [string]$_.AppId
            AppName      = [string]$_.AppName
            AppVersion   = [string]$_.AppVersion
            Publisher    = [string]$_.Publisher
            Platform     = [string]$_.Platform
            Rows         = [int]$_.Rows
            DeviceRows   = [int]$_.DeviceRows
            MetadataOk   = [bool]$_.MetadataOk
            EnrichmentOk = [bool]$_.EnrichmentOk
        }
    })

    $manifest = [ordered]@{
        CacheManifestVersion    = 3
        GeneratedAtUtc          = (Get-Date).ToUniversalTime().ToString('o')
        SourceCsvFileName       = $csvItem.Name
        SourceCsvLength         = [int64]$csvItem.Length
        SourceCsvLastWriteTimeUtc = $csvItem.LastWriteTimeUtc.ToString('o')
        AppCount                = $stats.Count
        TotalRows               = [int64](@($stats | Measure-Object -Property Rows -Sum).Sum)
        TotalDeviceRows         = [int64](@($stats | Measure-Object -Property DeviceRows -Sum).Sum)
        Stats                   = $stats
    }

    $receipt = Publish-SmartM365RegeneratedJsonBytes -Path $manifestPath -Owner 'DiscoveredApps cache' -Bytes ([Text.UTF8Encoding]::new($false).GetBytes(($manifest | ConvertTo-Json -Depth 6))) -Validate {
        param($document)
        if ([int]$document.CacheManifestVersion -notin @(1,2,3)) { throw 'Unsupported DiscoveredApps cache manifest version.' }
    }
    $manifestPath = $receipt.Path
    WriteLog -Message ("DeviceDetail cache manifest written: {0}; Apps={1}; Rows={2}" -f $manifestPath, $manifest.AppCount, $manifest.TotalRows) 'INFO'
    return $manifestPath
}
function Use-DiscoveredAppsDeviceDetailCache {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$CachePath,
        [Parameter(Mandatory = $true)][object[]]$TargetApps,
        [Parameter(Mandatory = $true)][string]$PartialPath,
        [Parameter(Mandatory = $true)]$ProcessedAppIds,
        [Parameter(Mandatory = $true)]$CachedAppIds,
        [Parameter(Mandatory = $true)]$ActualDeviceCountsByAppId,
        [int]$MaxAgeDays = 7
    )

    $result = [ordered]@{
        CachePath    = $CachePath
        Used         = $false
        Apps         = 0
        Rows         = 0
        ManifestUsed = $false
        ManifestPath = ''
        ManifestStats = @{}
        RejectedApps = 0
        RejectedRows = 0
        ExcessRows   = 0
        Reason       = ''
    }

    if (-not (Test-Path -LiteralPath $CachePath)) {
        $result.Reason = 'cache file not found'
        return [pscustomobject]$result
    }

    $cacheItem = Get-Item -LiteralPath $CachePath -ErrorAction Stop
    if ($MaxAgeDays -gt 0 -and $cacheItem.LastWriteTime -lt (Get-Date).AddDays(-1 * $MaxAgeDays)) {
        $result.Reason = ("cache file older than {0} day(s): {1}" -f $MaxAgeDays, $cacheItem.LastWriteTime)
        return [pscustomobject]$result
    }

    $targetById = @{}
    foreach ($app in @($TargetApps)) {
        $id = [string]$app.id
        if (-not [string]::IsNullOrWhiteSpace($id) -and -not $targetById.ContainsKey($id)) {
            $targetById[$id] = $app
        }
    }
    if ($targetById.Count -eq 0) {
        $result.Reason = 'no target apps'
        return [pscustomobject]$result
    }

    $statsById = @{}
    $statsScanAppIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $manifestResult = Read-DiscoveredAppsDeviceDetailCacheManifest -CachePath $CachePath
    if ($manifestResult.Used) {
        foreach ($manifestStatEntry in @($manifestResult.Stats.GetEnumerator())) {
            $manifestAppId = [string]$manifestStatEntry.Key
            if ($targetById.ContainsKey($manifestAppId)) {
                $statsById[$manifestAppId] = $manifestStatEntry.Value
            }
        }
        $result.ManifestPath = $manifestResult.Path
        if ($statsById.Count -eq $targetById.Count) {
            $result.ManifestUsed = $true
            WriteLog -Message ("App-device relation cache manifest loaded: {0}; TargetStatsApps={1}. Cache stats scan skipped." -f $manifestResult.Path, $statsById.Count) 'INFO'
        }
        else {
            $manifestCoveredApps = $statsById.Count
            $statsById = @{}
            foreach ($targetAppId in @($targetById.Keys)) {
                [void]$statsScanAppIds.Add([string]$targetAppId)
            }
            WriteLog -Message ("App-device relation cache manifest is incomplete and will not be trusted: {0}/{1} target app(s) covered. All target app stats will be rebuilt from the CSV." -f $manifestCoveredApps, $targetById.Count) 'WARNING'
        }
    }
    else {
        if (-not [string]::IsNullOrWhiteSpace([string]$manifestResult.Reason)) {
            WriteLog -Message ("App-device relation cache manifest not used: {0}; scanning the cache rows once." -f $manifestResult.Reason) 'INFO'
        }
        foreach ($targetAppId in @($targetById.Keys)) {
            [void]$statsScanAppIds.Add([string]$targetAppId)
        }
    }

    if ($statsScanAppIds.Count -gt 0) {
        try {
            Import-Csv -LiteralPath $CachePath | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.AppId) -and $statsScanAppIds.Contains([string]$_.AppId) } | ForEach-Object {
                $id = [string]$_.AppId
                $app = $targetById[$id]

                if (-not $statsById.ContainsKey($id)) {
                    $hasLegacyMetadata = $null -ne $_.PSObject.Properties['AppName']
                    $statsById[$id] = [pscustomobject]@{
                        AppId        = $id
                        AppName      = if ($hasLegacyMetadata) { [string]$_.AppName } else { [string]$app.displayName }
                        AppVersion   = if ($hasLegacyMetadata) { [string]$_.AppVersion } else { [string]$app.version }
                        Publisher    = if ($hasLegacyMetadata) { [string]$_.AppPublisher } else { [string]$app.publisher }
                        Platform     = if ($hasLegacyMetadata) { [string]$_.Platform } else { [string]$app.platform }
                        Rows         = 0
                        DeviceRows   = 0
                        MetadataOk   = $true
                        EnrichmentOk = $true
                    }
                }

                $stat = $statsById[$id]
                $stat.Rows++
                if (-not [string]::IsNullOrWhiteSpace([string]$_.DeviceId)) {
                    $stat.DeviceRows++
                }

                if ($null -ne $_.PSObject.Properties['AppName'] -and
                    ([string]$_.AppName -ne [string]$app.displayName -or
                     [string]$_.AppVersion -ne [string]$app.version -or
                     [string]$_.AppPublisher -ne [string]$app.publisher -or
                     [string]$_.Platform -ne [string]$app.platform)) {
                    $stat.MetadataOk = $false
                }
            }
        }
        catch {
            $result.Reason = "failed to read cache stats: $_"
            return [pscustomobject]$result
        }
    }
    $cacheable = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $normalizedStats = @{}
    foreach ($id in @($statsById.Keys)) {
        $stat = $statsById[$id]
        $app = $targetById[$id]
        $metadataMatchesCurrent = ([string]$stat.AppName -eq [string]$app.displayName -and
            [string]$stat.AppVersion -eq [string]$app.version -and
            [string]$stat.Publisher -eq [string]$app.publisher -and
            [string]$stat.Platform -eq [string]$app.platform)
        if (-not $metadataMatchesCurrent) { $stat.MetadataOk = $false }
        $expectedDeviceCount = Get-DiscoveredAppsAppDeviceCount -App $app
        $deviceCountOk = if ($expectedDeviceCount -eq 0) {
            [int]$stat.DeviceRows -eq 0
        } else {
            [int]$stat.DeviceRows -eq $expectedDeviceCount
        }

        if ($stat.MetadataOk -and $deviceCountOk) {
            [void]$cacheable.Add($id)
            $normalizedStats[$id] = [pscustomobject]@{
                AppId        = $id
                AppName      = [string]$app.displayName
                AppVersion   = [string]$app.version
                Publisher    = [string]$app.publisher
                Platform     = [string]$app.platform
                Rows         = [int]$stat.DeviceRows
                DeviceRows   = [int]$stat.DeviceRows
                MetadataOk   = $true
                EnrichmentOk = $true
            }
        }
        else {
            $result.RejectedApps++
            $result.RejectedRows += [int64]$stat.DeviceRows
            if ([int64]$stat.DeviceRows -gt [int64]$expectedDeviceCount) {
                $result.ExcessRows += ([int64]$stat.DeviceRows - [int64]$expectedDeviceCount)
            }
        }
    }

    if ($result.RejectedApps -gt 0) {
        if ($result.ManifestUsed) {
            WriteLog -Message ("App-device relation cache refresh required for {0} app(s), covering {1} cached relation row(s); current app metadata/device counts changed, including {2} excess cached row(s). These apps will be recollected from Graph." -f $result.RejectedApps, $result.RejectedRows, $result.ExcessRows) 'INFO'
        }
        else {
            WriteLog -Message ("App-device relation cache validation rejected {0} app(s), covering {1} cached relation row(s); excess rows detected: {2}. Rejected apps will be recollected from Graph." -f $result.RejectedApps, $result.RejectedRows, $result.ExcessRows) 'WARNING'
        }
    }

    if ($cacheable.Count -eq 0) {
        $result.Reason = 'no cache rows match current app metadata/device counts'
        return [pscustomobject]$result
    }

    $batch = New-Object 'System.Collections.Generic.List[object]'
    try {
        Import-Csv -LiteralPath $CachePath | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.AppId) -and $cacheable.Contains([string]$_.AppId) } | ForEach-Object {
            $deviceId = [string]$_.DeviceId
            if (-not [string]::IsNullOrWhiteSpace($deviceId)) {
                $id = [string]$_.AppId
                $batch.Add([pscustomobject]@{
                    AppId    = $id
                    DeviceId = $deviceId
                }) | Out-Null
                $result.Rows++
                if ($batch.Count -ge 5000) {
                    Write-DiscoveredAppsCsvRows -Path $PartialPath -Rows $batch.ToArray()
                    $batch.Clear()
                }
            }
        }
        if ($batch.Count -gt 0) {
            Write-DiscoveredAppsCsvRows -Path $PartialPath -Rows $batch.ToArray()
            $batch.Clear()
        }
    }
    catch {
        $result.Reason = "failed to copy cache rows: $_"
        return [pscustomobject]$result
    }

    foreach ($id in @($cacheable)) {
        [void]$ProcessedAppIds.Add($id)
        [void]$CachedAppIds.Add($id)
        $ActualDeviceCountsByAppId[$id] = [int]$normalizedStats[$id].DeviceRows
    }

    $result.Used = $true
    $result.Apps = $cacheable.Count
    $result.ManifestStats = $normalizedStats
    $result.Reason = 'cache rows reused and projected to compact app-device relations'
    return [pscustomobject]$result
}
function Get-DiscoveredAppsResumeState {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)

    $Path = Resolve-DiscoveredAppsResumePath -Path $Path
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    return (Read-SmartM365JsonDocument -Path $Path).Document
}

function Resolve-DiscoveredAppsResumePath {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $ownerRoot = [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Path))
    $validate = {
        param($document)
        if ([string]$document.Script -notmatch '^SmartM365-Intune-DiscoveredApps-Inventory v') { throw 'Resume checkpoint belongs to another script.' }
        foreach ($property in @('PartialPath','TimestampedPath')) {
            if ([IO.Path]::GetDirectoryName([IO.Path]::GetFullPath([string]$document.$property)) -ne $ownerRoot) { throw 'Resume checkpoint references another output root.' }
        }
        foreach ($property in @('ProcessedAppIds','ProcessedCount','PartialLength','TargetAppIdsHash','ResumeContractVersion')) {
            if (-not $document.PSObject.Properties[$property]) { throw "Resume checkpoint field missing: $property" }
        }
    }.GetNewClosure()
    Resolve-SmartM365OwnedJsonPath -Path $Path -Owner 'DiscoveredApps checkpoint' -Validate $validate
}

function Save-DiscoveredAppsPreviousCheckpoint {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $resolved = Resolve-DiscoveredAppsResumePath -Path $Path
    $document = Read-SmartM365JsonDocument $resolved
    $folder = Join-Path ([IO.Path]::GetDirectoryName($resolved)) 'ResumeHistory'
    $null = New-Item -ItemType Directory -Path $folder -Force -ErrorAction Stop
    $archive = Join-Path $folder ($document.SHA256 + '.json.txt')
    if (Test-Path -LiteralPath $archive) {
        if ((Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash -ne $document.SHA256) { throw 'Conflicting saved checkpoint; existing state preserved.' }
    } else {
        $bytes = [IO.File]::ReadAllBytes($resolved)
        $receipt = Write-SmartM365JsonBytesAtomically -Path $archive -Bytes $bytes -ExpectedSHA256 'ABSENT' -Validate { param($state) if (-not $state.PSObject.Properties['ProcessedAppIds']) { throw 'Saved checkpoint lacks processed IDs.' } }
        if ($receipt.SHA256 -ne $document.SHA256) { throw 'Checkpoint changed while preserving prior state.' }
    }
    WriteLog -Message "Previous checkpoint preserved: $archive. Its partial CSV remains in place." 'INFO'
    return $archive
}

function Test-DiscoveredAppsResumeStateCompatible {
    [CmdletBinding()]
    param(
        [AllowNull()]$State,
        [Parameter(Mandatory = $true)][string]$Mode,
        [Parameter(Mandatory = $true)][int]$TargetCount,
        [Parameter(Mandatory = $true)][string]$TargetAppIdsHash,
        [Parameter(Mandatory = $true)][int]$ResumeContractVersion,
        [switch]$FreshDeviceDetails
    )

    # A fresh run must query every app, even when the previous app set is identical.
    if ($FreshDeviceDetails -or -not $State) { return $false }
    $propertyNames = @($State.PSObject.Properties.Name)
    foreach ($requiredProperty in @('ResumeContractVersion','TargetAppIdsHash','TargetCount','DeviceDetailMode','PartialPath','PartialLength','TimestampedPath','ProcessedAppIds','ProcessedCount','SkippedCount','ActualDeviceCounts')) {
        if ($propertyNames -notcontains $requiredProperty) { return $false }
    }

    if ([int]$State.ResumeContractVersion -ne $ResumeContractVersion -or
        [string]$State.TargetAppIdsHash -ne $TargetAppIdsHash -or
        [int]$State.TargetCount -ne $TargetCount -or
        [string]$State.DeviceDetailMode -ne $Mode -or
        [string]::IsNullOrWhiteSpace([string]$State.PartialPath) -or
        [string]::IsNullOrWhiteSpace([string]$State.TimestampedPath) -or
        -not (Test-Path -LiteralPath ([string]$State.PartialPath))) {
        return $false
    }

    $partialItem = Get-Item -LiteralPath ([string]$State.PartialPath) -ErrorAction SilentlyContinue
    $checkpointLength = [int64]$State.PartialLength
    if (-not $partialItem -or $checkpointLength -le 0 -or [int64]$partialItem.Length -lt $checkpointLength) {
        return $false
    }

    $processedIds = @($State.ProcessedAppIds | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    $expectedProcessedIds = [int]$State.ProcessedCount
    if ($processedIds.Count -ne $expectedProcessedIds -or @($processedIds | Sort-Object -Unique).Count -ne $processedIds.Count) {
        return $false
    }
    $actualCountProperties = @($State.ActualDeviceCounts.PSObject.Properties)
    if ($actualCountProperties.Count -ne [int]$State.ProcessedCount) {
        return $false
    }

    return $true
}
function Assert-DiscoveredAppsVerifiedFreshCheckpoint {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$State,
        [Parameter(Mandatory)][string]$CheckpointPath,
        [Parameter(Mandatory)][string]$CheckpointSha256,
        [Parameter(Mandatory)][string]$PartialSha256,
        [Parameter(Mandatory)][string[]]$TargetAppIds,
        [Parameter(Mandatory)][string]$TenantKey
    )

    if ((Get-FileHash -LiteralPath $CheckpointPath -Algorithm SHA256).Hash -ne $CheckpointSha256) {
        throw 'Verified fresh recovery rejected: checkpoint SHA-256 differs from the operator-approved value.'
    }
    if (-not $State.PSObject.Properties['Updated'] -or [string]::IsNullOrWhiteSpace([string]$State.Updated)) {
        throw 'Verified fresh recovery rejected: checkpoint update time is missing.'
    }
    if ([int]$State.SkippedCount -ne 1 -or [int]$State.ProcessedCount -ne [int]$State.TargetCount - 1) {
        throw 'Verified fresh recovery requires exactly one previously failed application.'
    }
    $partialPath = [string]$State.PartialPath
    $partialItem = Get-Item -LiteralPath $partialPath -ErrorAction Stop
    if ([int64]$partialItem.Length -ne [int64]$State.PartialLength -or
        (Get-FileHash -LiteralPath $partialPath -Algorithm SHA256).Hash -ne $PartialSha256) {
        throw 'Verified fresh recovery rejected: partial CSV length or SHA-256 differs from the operator-approved evidence.'
    }
    $header = ([string](Get-Content -LiteralPath $partialPath -TotalCount 1 -ErrorAction Stop)).TrimStart([char]0xFEFF)
    if ($header -cne '"TenantKey","AppId","DeviceId"') {
        throw 'Verified fresh recovery rejected: unexpected partial CSV header.'
    }

    $targetIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($id in $TargetAppIds) {
        if ([string]::IsNullOrWhiteSpace($id) -or -not $targetIds.Add($id)) {
            throw 'Verified fresh recovery rejected: target application IDs are missing or repeated.'
        }
    }
    $processedIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($id in @($State.ProcessedAppIds)) {
        if ([string]::IsNullOrWhiteSpace([string]$id) -or -not $targetIds.Contains([string]$id) -or
            -not $processedIds.Add([string]$id)) {
            throw 'Verified fresh recovery rejected: processed application IDs are invalid or repeated.'
        }
    }
    if ($targetIds.Count -ne [int]$State.TargetCount -or $processedIds.Count -ne [int]$State.ProcessedCount) {
        throw 'Verified fresh recovery rejected: target or processed application count differs from the checkpoint.'
    }
    $expectedCounts = @{}
    $expectedRows = [int64]0
    foreach ($property in @($State.ActualDeviceCounts.PSObject.Properties)) {
        $appId = [string]$property.Name
        $count = [int64]$property.Value
        if (-not $processedIds.Contains($appId) -or $count -lt 0) {
            throw 'Verified fresh recovery rejected: actual device counts do not match processed applications.'
        }
        $expectedCounts[$appId] = $count
        $expectedRows += $count
    }
    if ($expectedCounts.Count -ne $processedIds.Count -or $expectedRows -ne [int64]$State.DeviceDetailRows) {
        throw 'Verified fresh recovery rejected: checkpoint device counts or total rows are inconsistent.'
    }

    $closedApps = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $currentApp = ''
    $currentDevices = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $currentCount = [int64]0
    $physicalRows = [int64]0
    Import-Csv -LiteralPath $partialPath -ErrorAction Stop | ForEach-Object {
        $row = $_
        $appId = [string]$row.AppId
        $deviceId = [string]$row.DeviceId
        if (@($row.PSObject.Properties).Count -ne 3 -or [string]$row.TenantKey -cne $TenantKey -or -not $processedIds.Contains($appId) -or
            [string]::IsNullOrWhiteSpace($deviceId) -or $deviceId -cne $deviceId.Trim()) {
            throw 'Verified fresh recovery rejected: partial CSV has an invalid tenant, application or device identity.'
        }
        if ($appId -cne $currentApp) {
            if ($currentApp) {
                if ($currentCount -ne [int64]$expectedCounts[$currentApp]) {
                    throw 'Verified fresh recovery rejected: partial CSV app count differs from the checkpoint.'
                }
                [void]$closedApps.Add($currentApp)
            }
            if ($closedApps.Contains($appId)) {
                throw 'Verified fresh recovery rejected: an application appears in noncontiguous CSV blocks.'
            }
            $currentApp = $appId
            $currentCount = 0
            $currentDevices.Clear()
        }
        if (-not $currentDevices.Add($deviceId)) {
            throw 'Verified fresh recovery rejected: repeated app/device pair in partial CSV.'
        }
        $currentCount++
        $physicalRows++
    }
    if ($currentApp -and $currentCount -ne [int64]$expectedCounts[$currentApp]) {
        throw 'Verified fresh recovery rejected: final partial CSV app count differs from the checkpoint.'
    }
    if ($physicalRows -ne $expectedRows -or
        (Get-FileHash -LiteralPath $partialPath -Algorithm SHA256).Hash -ne $PartialSha256 -or
        (Get-FileHash -LiteralPath $CheckpointPath -Algorithm SHA256).Hash -ne $CheckpointSha256) {
        throw 'Verified fresh recovery rejected: partial CSV row count or source hashes changed during validation.'
    }
    WriteLog -Message ("Verified fresh checkpoint accepted: ProcessedApps={0}; MissingApps=1; VerifiedRows={1}; CheckpointSHA256={2}; PartialSHA256={3}; CheckpointUpdated={4}." -f $processedIds.Count, $physicalRows, $CheckpointSha256, $PartialSha256, [string]$State.Updated) 'INFO'
}
function Repair-DiscoveredAppsResumePartialCsv {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][int64]$CheckpointLength
    )

    $item = Get-Item -LiteralPath $Path -ErrorAction Stop
    if ([int64]$item.Length -lt $CheckpointLength) {
        throw "Resume partial CSV is shorter than its checkpoint: FileLength=$($item.Length); CheckpointLength=$CheckpointLength; Path=$Path"
    }
    if ([int64]$item.Length -eq $CheckpointLength) { return 0L }

    $originalLength = [int64]$item.Length
    $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
    try {
        $stream.SetLength($CheckpointLength)
        $stream.Flush($true)
    }
    finally {
        $stream.Dispose()
    }

    $removedBytes = $originalLength - $CheckpointLength
    WriteLog -Message ("Resume partial CSV rolled back to its committed checkpoint: RemovedBytes={0}; CheckpointLength={1}; Path={2}" -f $removedBytes, $CheckpointLength, $Path) 'WARNING'
    return $removedBytes
}
function Save-DiscoveredAppsResumeState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$PartialPath,
        [Parameter(Mandatory = $true)][string]$TimestampedPath,
        [Parameter(Mandatory = $true)][string]$Mode,
        [Parameter(Mandatory = $true)][int]$TargetCount,
        [Parameter(Mandatory = $true)][int]$ResumeContractVersion,
        [Parameter(Mandatory = $true)][string]$TargetAppIdsHash,
        [Parameter(Mandatory = $true)][string[]]$ProcessedAppIds,
        [Parameter(Mandatory = $true)][int]$ProcessedCount,
        [Parameter(Mandatory = $true)][int]$SkippedCount,
        [Parameter(Mandatory = $true)][int]$DetailRows,
        [Parameter(Mandatory = $true)][hashtable]$ActualDeviceCounts
    )

    $partialLength = [int64](Get-Item -LiteralPath $PartialPath -ErrorAction Stop).Length
    $state = [ordered]@{
        Script           = $TaskName
        DeviceDetailMode = $Mode
        TargetCount      = $TargetCount
        ResumeContractVersion = $ResumeContractVersion
        TargetAppIdsHash = $TargetAppIdsHash
        PartialPath      = $PartialPath
        PartialLength    = $partialLength
        TimestampedPath  = $TimestampedPath
        ProcessedAppIds  = @($ProcessedAppIds)
        ProcessedCount   = $ProcessedCount
        SkippedCount     = $SkippedCount
        DeviceDetailRows = $DetailRows
        ActualDeviceCounts = $ActualDeviceCounts
        Updated          = (Get-Date).ToString('o')
    }
    $folder = Split-Path -Path $Path -Parent
    if (-not [string]::IsNullOrWhiteSpace($folder) -and -not (Test-Path -LiteralPath $folder)) {
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
    }
    $Path = Resolve-DiscoveredAppsResumePath -Path $Path
    $null = Write-SmartM365JsonBytesAtomically -Path $Path -Bytes ([Text.UTF8Encoding]::new($false).GetBytes(($state | ConvertTo-Json -Depth 5))) -Validate {
        param($document) if (-not $document.PSObject.Properties['ProcessedAppIds']) { throw 'Resume checkpoint lacks processed IDs.' }
    }
}

function Update-DiscoveredAppsSummaryDeviceCounts {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][System.Collections.IEnumerable]$SummaryRecords,
        [Parameter(Mandatory = $true)][hashtable]$ActualDeviceCountsByAppId,
        [switch]$RequireComplete
    )

    $summaryCount = 0
    $missingCount = 0
    $changedCount = 0
    [long]$netDelta = 0

    foreach ($summaryRecord in $SummaryRecords) {
        $summaryCount++
        $summaryAppId = [string]$summaryRecord.AppId
        if (-not $ActualDeviceCountsByAppId.ContainsKey($summaryAppId)) {
            $missingCount++
            continue
        }

        $reportedDeviceCount = [int]$summaryRecord.DeviceCount
        $actualDeviceCount = [int]$ActualDeviceCountsByAppId[$summaryAppId]
        if ($reportedDeviceCount -ne $actualDeviceCount) {
            $changedCount++
            $netDelta += ($actualDeviceCount - $reportedDeviceCount)
            $summaryRecord.DeviceCount = $actualDeviceCount
        }
    }

    if ($RequireComplete -and ($missingCount -gt 0 -or $ActualDeviceCountsByAppId.Count -ne $summaryCount)) {
        throw "Discovered Apps publication gate failed: actual DeviceDetail counts cover $($ActualDeviceCountsByAppId.Count) of $summaryCount Summary app(s); missing Summary counts: $missingCount."
    }

    return [pscustomobject]@{
        SummaryApps  = $summaryCount
        ComparedApps = $summaryCount - $missingCount
        ChangedApps  = $changedCount
        NetDelta     = $netDelta
    }
}

function Copy-DiscoveredAppsFileAtomically {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$SourcePath,
        [Parameter(Mandatory = $true)][string]$DestinationPath
    )

    if (-not (Test-Path -LiteralPath $SourcePath -PathType Leaf)) {
        throw "Atomic CSV publication source does not exist: $SourcePath"
    }
    $destinationParent = Split-Path -Path $DestinationPath -Parent
    if ([string]::IsNullOrWhiteSpace($destinationParent)) { $destinationParent = (Get-Location).Path }
    if (-not (Test-Path -LiteralPath $destinationParent)) {
        New-Item -ItemType Directory -Path $destinationParent -Force -ErrorAction Stop | Out-Null
    }
    $temporaryPath = Join-Path -Path $destinationParent -ChildPath (
        '{0}.{1}{2}' -f
        [IO.Path]::GetFileNameWithoutExtension($DestinationPath),
        [guid]::NewGuid().ToString('N'),
        [IO.Path]::GetExtension($DestinationPath)
    )
    try {
        Copy-Item -LiteralPath $SourcePath -Destination $temporaryPath -Force -ErrorAction Stop
        Move-Item -LiteralPath $temporaryPath -Destination $DestinationPath -Force -ErrorAction Stop
    }
    finally {
        if (Test-Path -LiteralPath $temporaryPath) {
            Remove-Item -LiteralPath $temporaryPath -Force -ErrorAction SilentlyContinue
        }
    }
}

function Complete-DiscoveredAppsStreamExport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$PartialPath,
        [Parameter(Mandatory = $true)][string]$TimestampedPath,
        [Parameter(Mandatory = $true)][string]$OutputPath,
        [Parameter(Mandatory = $true)][string]$GlobalPath,
        [Parameter(Mandatory = $true)][string]$BaseFileName,
        [Parameter(Mandatory = $true)][int64]$ExpectedDataRows
    )

    if (-not (Test-Path -LiteralPath $PartialPath)) {
        WriteLog -Message "DeviceDetail partial CSV not found; no DeviceDetail CSV to finalize: $PartialPath" "WARNING"
        return $null
    }

    if ([string]::IsNullOrWhiteSpace($GlobalPath)) { $GlobalPath = $OutputPath }
    if (-not (Test-Path -LiteralPath $OutputPath)) { New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $GlobalPath)) { New-Item -ItemType Directory -Path $GlobalPath -Force | Out-Null }

    $expectedHeader = '"TenantKey","AppId","DeviceId"'
    $actualHeader = [string](Get-Content -LiteralPath $PartialPath -TotalCount 1 -ErrorAction Stop)
    $actualHeader = $actualHeader.TrimStart([char]0xFEFF)
    if ($actualHeader -cne $expectedHeader) {
        throw "AppDeviceRelations publication gate failed: unexpected CSV header '$actualHeader'; expected '$expectedHeader'."
    }
    $criticalFields = @('TenantKey', 'AppId', 'DeviceId')
    $validationSample = @(
        Get-Content -LiteralPath $PartialPath -TotalCount 2 -ErrorAction Stop |
            ConvertFrom-Csv
    )
    if ($validationSample.Count -ne 1) {
        throw "AppDeviceRelations publication gate failed: expected one final validation sample row, got $($validationSample.Count)."
    }
    foreach ($criticalField in $criticalFields) {
        if ([string]::IsNullOrWhiteSpace([string]$validationSample[0].$criticalField)) {
            throw "AppDeviceRelations publication gate failed: final validation sample field '$criticalField' is empty."
        }
    }
    WriteLog -Message ("AppDeviceRelations final critical-field validation passed: SampleRows={0}; CriticalFields={1}." -f $validationSample.Count, ($criticalFields -join ', ')) 'INFO'

    $actualDataRows = Get-DiscoveredAppsCsvDataRowCount -Path $PartialPath
    if ($actualDataRows -ne $ExpectedDataRows) {
        throw "AppDeviceRelations publication gate failed: physical CSV rows=$actualDataRows; expected rows=$ExpectedDataRows. The partial CSV is preserved for diagnosis."
    }
    WriteLog -Message ("AppDeviceRelations physical row-count validation passed: PhysicalRows={0}." -f $actualDataRows) 'INFO'

    Copy-DiscoveredAppsFileAtomically -SourcePath $PartialPath -DestinationPath $TimestampedPath
    $localLatestPath = Join-Path -Path $OutputPath -ChildPath ("$BaseFileName.csv")
    $globalLatestPath = Join-Path -Path $GlobalPath -ChildPath ("$BaseFileName.csv")
    Copy-DiscoveredAppsFileAtomically -SourcePath $TimestampedPath -DestinationPath $localLatestPath
    # Staged runs write the DATA-LAST copy to source staging; it is promoted with the receipt.
    $globalWritePath = Resolve-SmartM365SourcePublicationPath -Path $globalLatestPath
    $globalStaged = $globalWritePath -cne $globalLatestPath
    Copy-DiscoveredAppsFileAtomically -SourcePath $TimestampedPath -DestinationPath $globalWritePath
    Register-SmartM365SourceCsv -Path $globalWritePath

    if (-not $global:csvGeneratedPaths) {
        $global:csvGeneratedPaths = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    }
    [void]$global:csvGeneratedPaths.Add($TimestampedPath)
    [void]$global:csvGeneratedPaths.Add($localLatestPath)
    [void]$global:csvGeneratedPaths.Add($globalLatestPath)

    if ($globalStaged) {
        Add-SmartM365StagedPublicationAction -Path $globalLatestPath -SharePointUpload
    }
    elseif (Get-Command -Name Invoke-SmartM365SharePointCsvUpload -ErrorAction SilentlyContinue) {
        Invoke-SmartM365SharePointCsvUpload -LocalFilePath $globalLatestPath | Out-Null
    }

    Remove-Item -LiteralPath $PartialPath -Force -ErrorAction SilentlyContinue
    WriteLog -Message "DeviceDetail CSV finalized: $TimestampedPath" "INFO"
    return $TimestampedPath
}
function Remove-LegacyDiscoveredAppsDeviceDetailExport {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory = $true)][string]$CurrentOutputPath,
        [Parameter(Mandatory = $true)][string]$LatestOutputPath
    )

    if (Test-SmartM365MaxItemsMode) {
        WriteLog -Message 'Legacy DiscoveredApps DeviceDetail retirement skipped during MaxItems validation.' 'INFO'
        return
    }

    $legacyFileName = 'Intune_DiscoveredApps_DeviceDetail.csv'
    if (-not $PSCmdlet.ShouldProcess($legacyFileName, 'Retire legacy DiscoveredApps DeviceDetail export after compact relation publication')) {
        return
    }

    $legacyLatestPath = Join-Path -Path $LatestOutputPath -ChildPath $legacyFileName
    if (Test-SmartM365CollectorUploadEnabled -Category DataLast -Policies $global:SmartM365CollectorUploadPolicies -RunEnabled ([bool]$global:EnableSharePointUpload)) {
        $removedFromSharePoint = Remove-SmartM365SharePointFile -LocalFilePath $legacyLatestPath
        if (-not $removedFromSharePoint) {
            WriteLog -Message 'Legacy DiscoveredApps DeviceDetail SharePoint file could not be confirmed as removed.' 'WARNING'
        }
    }

    $legacyPaths = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($legacyRoot in @($CurrentOutputPath, $LatestOutputPath)) {
        [void]$legacyPaths.Add((Join-Path -Path $legacyRoot -ChildPath $legacyFileName))
        [void]$legacyPaths.Add((Join-Path -Path $legacyRoot -ChildPath 'Intune_DiscoveredApps_DeviceDetail.cache.json'))
    }

    foreach ($legacyPath in $legacyPaths) {
        if (-not (Test-Path -LiteralPath $legacyPath)) { continue }
        try {
            Remove-Item -LiteralPath $legacyPath -Force -ErrorAction Stop
            WriteLog -Message ("Legacy DiscoveredApps DeviceDetail artifact removed: {0}" -f $legacyPath) 'INFO'
        }
        catch {
            throw ("Failed to remove legacy DiscoveredApps DeviceDetail artifact '{0}': {1}" -f $legacyPath, $_.Exception.Message)
        }
    }

    WriteLog -Message 'Legacy export Intune_DiscoveredApps_DeviceDetail.csv is disabled.' 'INFO'
}

# ==========================================================
# Relation source: Intune AppInvRawData export, verified against Graph
# ==========================================================
function Invoke-DiscoveredAppsGraphSingleRequest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][ValidateSet('GET', 'POST')][string]$Method,
        [Parameter(Mandatory = $true)][string]$Uri,
        [AllowNull()][string]$Body,
        [int[]]$AcceptedStatusCodes = @(),
        [int]$MaxRetries = $script:GraphMaxRetryAttempts
    )

    if ($MaxRetries -lt 1) { $MaxRetries = 1 }
    $safeUri = ($Uri -split '\?')[0]
    for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
        $graphStatusCode = $null
        $graphResponseHeaders = $null
        $response = $null
        $errorRecord = $null
        $statusCode = 0
        try {
            $script:Stat_GraphCalls++
            $request = @{
                Method                  = $Method
                Uri                     = $Uri
                OutputType              = 'PSObject'
                SkipHttpErrorCheck      = $true
                StatusCodeVariable      = 'graphStatusCode'
                ResponseHeadersVariable = 'graphResponseHeaders'
                ErrorAction             = 'Stop'
            }
            if (-not [string]::IsNullOrEmpty($Body)) {
                $request.Body = $Body
                $request.ContentType = 'application/json'
            }
            $response = Invoke-MgGraphRequest @request
            try { $statusCode = [int]$graphStatusCode } catch { $statusCode = 0 }
        }
        catch {
            $errorRecord = $_
        }

        if ($null -eq $errorRecord) {
            if (($statusCode -ge 200 -and $statusCode -lt 300) -or $AcceptedStatusCodes -contains $statusCode) {
                return [pscustomobject]@{ StatusCode = $statusCode; Body = $response }
            }
            $message = Get-DiscoveredAppsGraphHttpErrorMessage -Response $response -StatusCode $statusCode
            $isTransient = $statusCode -notin @(401, 403, 404) -and ($statusCode -in @(408, 429, 500, 502, 503, 504) -or $message -match 'TooManyRequests|throttl|timeout|temporarily unavailable')
            if (-not $isTransient -or $attempt -ge $MaxRetries) {
                throw ("Graph request failed. Method={0}; Status={1}; Attempts={2}; Uri={3}; Message={4}" -f $Method, $statusCode, $attempt, $safeUri, $message)
            }
            $headerRecord = $null
            $serverRetryAfter = $null
            try { if ($graphResponseHeaders) { $serverRetryAfter = @($graphResponseHeaders['Retry-After'])[0] } } catch { $serverRetryAfter = $null }
            if ($serverRetryAfter) {
                $headerException = [Exception]::new('Retry-After from the Graph response.')
                $headerException.Data['Retry-After'] = [string]$serverRetryAfter
                $headerRecord = [Management.Automation.ErrorRecord]::new($headerException, 'GraphRetryAfter', 'NotSpecified', $null)
            }
            $retryDelay = Get-GraphRetryDelaySeconds -ErrorRecord $headerRecord -Attempt $attempt -DefaultSeconds $script:GraphRetryDefaultSeconds -MaximumSeconds $script:GraphRetryMaxSeconds
        }
        else {
            $classification = Test-SmartM365GraphRetryableError -ErrorRecord $errorRecord
            $statusCode = $classification.StatusCode
            $message = Get-ShortGraphErrorMessage -ErrorRecord $errorRecord
            if (-not $statusCode -and $message -match 'TooManyRequests|\b429\b') { $statusCode = 429 }
            $isTransient = $classification.Retry -or ($statusCode -eq 429)
            if (-not $isTransient -or $attempt -ge $MaxRetries) {
                $statusText = if ($statusCode) { $statusCode } else { 'unknown' }
                throw ("Graph request failed. Method={0}; Status={1}; Attempts={2}; Uri={3}; Message={4}" -f $Method, $statusText, $attempt, $safeUri, $message)
            }
            $retryDelay = Get-GraphRetryDelaySeconds -ErrorRecord $errorRecord -Attempt $attempt -DefaultSeconds $script:GraphRetryDefaultSeconds -MaximumSeconds $script:GraphRetryMaxSeconds
        }

        $script:Stat_ThrottleRetries++
        WriteLog -Message ("Graph transient failure on [{0}]. Status={1}; attempt {2}/{3}; waiting {4}s." -f $safeUri, $statusCode, $attempt, $MaxRetries, $retryDelay) 'INFO'
        Start-Sleep -Seconds $retryDelay
    }
    throw "Graph request retries exhausted: $safeUri"
}

function Get-DiscoveredAppsRelationExportCsv {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$WorkingFolder,
        [ValidateRange(60, 86400)][int]$TimeoutSeconds = 1800,
        [ValidateRange(1, 300)][int]$PollSeconds = 10
    )

    $jobsUri = 'https://graph.microsoft.com/v1.0/deviceManagement/reports/exportJobs'
    # Only the two relation identifiers are requested: no device, user or mail column leaves Intune.
    $body = [ordered]@{
        reportName       = 'AppInvRawData'
        format           = 'csv'
        localizationType = 'ReplaceLocalizableValues'
        select           = @('ApplicationKey', 'DeviceId')
    } | ConvertTo-Json -Depth 4 -Compress
    $stopwatch = [Diagnostics.Stopwatch]::StartNew()
    $job = (Invoke-DiscoveredAppsGraphSingleRequest -Method POST -Uri $jobsUri -Body $body).Body
    $jobId = [string]$job.id
    if ([string]::IsNullOrWhiteSpace($jobId)) { throw 'AppInvRawData export job creation returned no job id.' }
    $requestDateTime = [string]$job.requestDateTime
    WriteLog -Message ("Relation export job created: JobId={0}; RequestDateTime={1}" -f $jobId, $requestDateTime) 'INFO'

    $deadline = [datetime]::UtcNow.AddSeconds($TimeoutSeconds)
    while ([string]$job.status -ne 'completed' -or [string]::IsNullOrWhiteSpace([string]$job.url)) {
        if ([string]$job.status -eq 'failed') { throw "AppInvRawData export job failed: JobId=$jobId." }
        if ([datetime]::UtcNow -ge $deadline) { throw "AppInvRawData export job timed out after ${TimeoutSeconds}s: JobId=$jobId; Status=$([string]$job.status)." }
        Start-Sleep -Seconds $PollSeconds
        $job = (Invoke-DiscoveredAppsGraphSingleRequest -Method GET -Uri ($jobsUri + '/' + [uri]::EscapeDataString($jobId))).Body
    }
    $jobSeconds = [int]$stopwatch.Elapsed.TotalSeconds

    $zipPath = Join-Path -Path $WorkingFolder -ChildPath 'AppInvRawData.zip'
    $extractPath = Join-Path -Path $WorkingFolder -ChildPath 'content'
    Invoke-SmartM365ExportFileDownload -Url ([string]$job.url) -OutFile $zipPath -Operation 'Intune export download (AppInvRawData)' | Out-Null
    Expand-Archive -LiteralPath $zipPath -DestinationPath $extractPath -Force
    $files = @(Get-ChildItem -LiteralPath $extractPath -File -Recurse)
    if ($files.Count -ne 1 -or $files[0].Extension -ne '.csv') {
        throw "AppInvRawData export must contain exactly one CSV file; found $($files.Count) file(s)."
    }
    WriteLog -Message ("Relation export downloaded: JobId={0}; JobSeconds={1}; TotalSeconds={2}; ZipBytes={3}; CsvBytes={4}" -f $jobId, $jobSeconds, [int]$stopwatch.Elapsed.TotalSeconds, (Get-Item -LiteralPath $zipPath).Length, $files[0].Length) 'INFO'
    return [pscustomobject]@{
        CsvPath         = $files[0].FullName
        JobId           = $jobId
        RequestDateTime = $requestDateTime
    }
}

function Read-DiscoveredAppsRelationExportCsv {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$CatalogAppIds
    )

    $canonicalIds = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::OrdinalIgnoreCase)
    $devicesByAppId = [Collections.Generic.Dictionary[string, Collections.Generic.List[string]]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($catalogAppId in $CatalogAppIds) {
        if ($canonicalIds.ContainsKey($catalogAppId)) { throw "Relation export catalog contains a repeated AppId: $catalogAppId." }
        $canonicalIds[$catalogAppId] = $catalogAppId
        $devicesByAppId[$catalogAppId] = [Collections.Generic.List[string]]::new()
    }
    $unknownKeys = [Collections.Generic.Dictionary[string, int64]]::new([StringComparer]::OrdinalIgnoreCase)
    # Relations of keys absent from the stable catalog are kept apart: Graph decides later whether each key is a
    # stale export key (404, dropped) or an application the catalog listing missed (verified, then added).
    $unknownDevicesByKey = [Collections.Generic.Dictionary[string, Collections.Generic.List[string]]]::new([StringComparer]::OrdinalIgnoreCase)
    $fieldPattern = '"(?:[^"]|"")*"|[^",]*'
    $linePattern = [regex]::new('^(' + $fieldPattern + '),(' + $fieldPattern + ')$', [Text.RegularExpressions.RegexOptions]::Compiled)
    $guidPattern = [regex]::new('^[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}$', [Text.RegularExpressions.RegexOptions]::Compiled)
    [int64]$dataRows = 0
    [int64]$acceptedRows = 0
    [int64]$unknownKeyRows = 0

    $reader = [IO.StreamReader]::new($Path, [Text.UTF8Encoding]::new($false), $true)
    try {
        $header = $reader.ReadLine()
        if ($null -eq $header) { throw 'Relation export CSV is empty.' }
        $header = $header.TrimStart([char]0xFEFF)
        $headerMatch = $linePattern.Match($header)
        if (-not $headerMatch.Success) { throw "Relation export CSV header is not the expected two-column header: $header" }
        $names = @(foreach ($groupIndex in 1, 2) {
            $value = $headerMatch.Groups[$groupIndex].Value
            if ($value.StartsWith('"')) { $value.Substring(1, $value.Length - 2).Replace('""', '"') } else { $value }
        })
        $keyIndex = [array]::IndexOf($names, 'ApplicationKey') + 1
        $deviceIndex = [array]::IndexOf($names, 'DeviceId') + 1
        if ($keyIndex -lt 1 -or $deviceIndex -lt 1) { throw "Relation export CSV header is unexpected: $header" }

        [int64]$lineNumber = 1
        while ($null -ne ($line = $reader.ReadLine())) {
            $lineNumber++
            $lineMatch = $linePattern.Match($line)
            if (-not $lineMatch.Success) { throw "Relation export CSV line $lineNumber is malformed." }
            $key = $lineMatch.Groups[$keyIndex].Value
            if ($key.StartsWith('"')) { $key = $key.Substring(1, $key.Length - 2).Replace('""', '"') }
            $deviceId = $lineMatch.Groups[$deviceIndex].Value
            if ($deviceId.StartsWith('"')) { $deviceId = $deviceId.Substring(1, $deviceId.Length - 2).Replace('""', '"') }
            if ([string]::IsNullOrWhiteSpace($key) -or $key -cne $key.Trim() -or -not $guidPattern.IsMatch($deviceId)) {
                throw "Relation export CSV line $lineNumber has an invalid ApplicationKey or DeviceId; refusing to drop it silently."
            }
            $dataRows++
            $canonicalId = $null
            if ($canonicalIds.TryGetValue($key, [ref]$canonicalId)) {
                $devicesByAppId[$canonicalId].Add($deviceId)
                $acceptedRows++
            }
            else {
                $previousRows = 0L
                [void]$unknownKeys.TryGetValue($key, [ref]$previousRows)
                $unknownKeys[$key] = $previousRows + 1
                if ($previousRows -eq 0) { $unknownDevicesByKey[$key] = [Collections.Generic.List[string]]::new() }
                $unknownDevicesByKey[$key].Add($deviceId)
                $unknownKeyRows++
            }
        }
    }
    finally {
        $reader.Dispose()
    }

    foreach ($entry in @($devicesByAppId.GetEnumerator()) + @($unknownDevicesByKey.GetEnumerator())) {
        $deviceIds = $entry.Value
        $deviceIds.Sort([StringComparer]::OrdinalIgnoreCase)
        for ($index = 1; $index -lt $deviceIds.Count; $index++) {
            if ([string]::Equals($deviceIds[$index - 1], $deviceIds[$index], [StringComparison]::OrdinalIgnoreCase)) {
                throw "Repeated app/device pair in the relation export: AppId=$($entry.Key); coverage cannot be qualified."
            }
        }
    }

    return [pscustomobject]@{
        DevicesByAppId = $devicesByAppId
        DataRows       = $dataRows
        AcceptedRows   = $acceptedRows
        UnknownKeyRows = $unknownKeyRows
        UnknownKeys    = [string[]]@($unknownKeys.Keys)
        UnknownDevicesByKey = $unknownDevicesByKey
    }
}

function Select-DiscoveredAppsRandomItems {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Items,
        [Parameter(Mandatory = $true)][int]$Count,
        [Parameter(Mandatory = $true)][Random]$Random
    )

    $pool = [object[]]$Items.Clone()
    $take = [math]::Min([math]::Max(0, $Count), $pool.Count)
    for ($index = 0; $index -lt $take; $index++) {
        $swap = $Random.Next($index, $pool.Count)
        $current = $pool[$index]
        $pool[$index] = $pool[$swap]
        $pool[$swap] = $current
    }
    if ($take -eq 0) { return @() }
    return @($pool[0..($take - 1)])
}

function Test-DiscoveredAppsRelationExportSample {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Apps,
        [Parameter(Mandatory = $true)]$DevicesByAppId,
        [AllowEmptyCollection()][string[]]$UnknownKeys = @(),
        $UnknownDevicesByKey = $null,
        [ValidateRange(0, 100000)][int]$RandomApps = 50,
        [ValidateRange(0, 100000)][int]$TopApps = 10,
        [ValidateRange(0, 100000)][int]$MismatchApps = 20,
        [ValidateRange(0, 100000)][int]$MaxUnknownKeys = 500,
        [ValidateRange(0, 100000)][int]$MaxAbsentApps = 500,
        [Parameter(Mandatory = $true)][int]$Seed
    )

    $random = [Random]::new($Seed)
    $absentApps = [Collections.Generic.List[object]]::new()
    $presentApps = [Collections.Generic.List[object]]::new()
    foreach ($app in $Apps) {
        if ($DevicesByAppId[[string]$app.id].Count -eq 0) { $absentApps.Add($app) } else { $presentApps.Add($app) }
    }
    $result = [ordered]@{ Passed = $false; Reason = ''; Seed = $Seed; AbsentApps = $absentApps.Count; CheckedApps = 0; CheckedPairs = 0L; CheckedUnknownKeys = 0; StaleUnknownKeys = 0; CatalogAdditions = @() }
    if ($absentApps.Count -gt $MaxAbsentApps) {
        $result.Reason = "Coverage: $($absentApps.Count) catalog app(s) are absent from the export (limit $MaxAbsentApps)."
        return [pscustomobject]$result
    }
    if (@($UnknownKeys).Count -gt $MaxUnknownKeys) {
        $result.Reason = "Coverage: $(@($UnknownKeys).Count) export key(s) are absent from the catalog (limit $MaxUnknownKeys)."
        return [pscustomobject]$result
    }

    $selected = [Collections.Specialized.OrderedDictionary]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($app in $absentApps) { $selected[[string]$app.id] = 'AbsentFromExport' }
    $presentArray = $presentApps.ToArray()
    foreach ($app in @($presentArray | Sort-Object -Property @{ Expression = { $DevicesByAppId[[string]$_.id].Count }; Descending = $true }, @{ Expression = { [string]$_.id } } | Select-Object -First $TopApps)) {
        if (-not $selected.Contains([string]$app.id)) { $selected[[string]$app.id] = 'Top' }
    }
    $countMismatchApps = @($presentArray | Where-Object { $DevicesByAppId[[string]$_.id].Count -ne (Get-DiscoveredAppsAppDeviceCount -App $_) })
    foreach ($app in @(Select-DiscoveredAppsRandomItems -Items $countMismatchApps -Count $MismatchApps -Random $random)) {
        if (-not $selected.Contains([string]$app.id)) { $selected[[string]$app.id] = 'CatalogCountMismatch' }
    }
    foreach ($app in @(Select-DiscoveredAppsRandomItems -Items $presentArray -Count $RandomApps -Random $random)) {
        if (-not $selected.Contains([string]$app.id)) { $selected[[string]$app.id] = 'Random' }
    }

    foreach ($appId in @($selected.Keys)) {
        $uri = 'https://graph.microsoft.com/v1.0/deviceManagement/detectedApps/' + $appId + '/managedDevices?$top=999&$select=id'
        $graphIds = [string[]]@(Get-DiscoveredAppsStableDeviceIds -Devices @(Invoke-GraphPagedRequest -InitialUri $uri) -AppId $appId -InitialUri $uri)
        $graphSet = [Collections.Generic.HashSet[string]]::new($graphIds, [StringComparer]::OrdinalIgnoreCase)
        $exportSet = [Collections.Generic.HashSet[string]]::new([string[]]$DevicesByAppId[$appId].ToArray(), [StringComparer]::OrdinalIgnoreCase)
        $result.CheckedApps++
        $result.CheckedPairs += $graphSet.Count
        if (-not $graphSet.SetEquals($exportSet)) {
            $onlyGraph = 0; foreach ($id in $graphSet) { if (-not $exportSet.Contains($id)) { $onlyGraph++ } }
            $onlyExport = 0; foreach ($id in $exportSet) { if (-not $graphSet.Contains($id)) { $onlyExport++ } }
            $result.Reason = "Mismatch: AppId=$appId; Check=$($selected[$appId]); GraphDevices=$($graphSet.Count); ExportDevices=$($exportSet.Count); OnlyGraph=$onlyGraph; OnlyExport=$onlyExport."
            return [pscustomobject]$result
        }
    }

    # Every export key absent from the catalog is resolved by Graph, never sampled:
    # 404 = stale export key (dropped); 200 = an application the catalog listing missed (paging drift or an app
    # published after the listing). Its device set must then equal Graph exactly before it is added to the catalog.
    $additions = [Collections.Generic.List[object]]::new()
    foreach ($key in @(@($UnknownKeys) | Sort-Object -CaseSensitive)) {
        $lookup = Invoke-DiscoveredAppsGraphSingleRequest -Method GET -Uri ('https://graph.microsoft.com/v1.0/deviceManagement/detectedApps/' + [uri]::EscapeDataString([string]$key) + '?$select=id,displayName,version,publisher,deviceCount,platform') -AcceptedStatusCodes @(404)
        $result.CheckedUnknownKeys++
        if ($lookup.StatusCode -eq 404) { $result.StaleUnknownKeys++; continue }
        $record = $lookup.Body
        $graphId = if ($null -ne $record -and $record.PSObject.Properties['id']) { [string]$record.id } else { '' }
        if (-not [string]::Equals($graphId, [string]$key, [StringComparison]::OrdinalIgnoreCase)) {
            $result.Reason = "UnknownKey: export key $key returned HTTP $($lookup.StatusCode) with application id '$graphId'."
            return [pscustomobject]$result
        }
        # Direct assignment: an if-expression would unroll a one-item list into a string.
        $exportDevices = $null
        if ($null -ne $UnknownDevicesByKey) { $exportDevices = $UnknownDevicesByKey[[string]$key] }
        if ($null -eq $exportDevices) {
            $result.Reason = "UnknownKey: export key $key has no relation list to verify."
            return [pscustomobject]$result
        }
        $uri = 'https://graph.microsoft.com/v1.0/deviceManagement/detectedApps/' + [uri]::EscapeDataString($graphId) + '/managedDevices?$top=999&$select=id'
        $graphIds = [string[]]@(Get-DiscoveredAppsStableDeviceIds -Devices @(Invoke-GraphPagedRequest -InitialUri $uri) -AppId $graphId -InitialUri $uri)
        $graphSet = [Collections.Generic.HashSet[string]]::new($graphIds, [StringComparer]::OrdinalIgnoreCase)
        $exportSet = [Collections.Generic.HashSet[string]]::new([string[]]@($exportDevices), [StringComparer]::OrdinalIgnoreCase)
        $result.CheckedPairs += $graphSet.Count
        if (-not $graphSet.SetEquals($exportSet)) {
            $onlyGraph = 0; foreach ($id in $graphSet) { if (-not $exportSet.Contains($id)) { $onlyGraph++ } }
            $onlyExport = 0; foreach ($id in $exportSet) { if (-not $graphSet.Contains($id)) { $onlyExport++ } }
            $result.Reason = "Mismatch: AppId=$graphId; Check=CatalogGap; GraphDevices=$($graphSet.Count); ExportDevices=$($exportSet.Count); OnlyGraph=$onlyGraph; OnlyExport=$onlyExport."
            return [pscustomobject]$result
        }
        $additions.Add([pscustomobject]@{
            id          = $graphId
            displayName = $record.displayName
            version     = $record.version
            publisher   = $record.publisher
            deviceCount = $record.deviceCount
            platform    = $record.platform
        })
    }
    $result.CatalogAdditions = $additions.ToArray()

    $result.Passed = $true
    $result.Reason = 'Verified'
    return [pscustomobject]$result
}

function Add-DiscoveredAppsCatalogGapApps {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Apps,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][Collections.Generic.List[psobject]]$SummaryRecords,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$GapApps,
        [Parameter(Mandatory = $true)][string]$CollectedAtUtc,
        [Parameter(Mandatory = $true)][string]$RelationCollectionScope
    )

    # Applications the catalog listing missed, confirmed by Graph with an identical device set, join the catalog
    # in the same id order as the catalog snapshot (Summary, relations and every gate then count them).
    $knownIds = [Collections.Generic.HashSet[string]]::new([string[]]@($Apps | ForEach-Object { [string]$_.id }), [StringComparer]::OrdinalIgnoreCase)
    $records = [Collections.Generic.List[psobject]]::new([psobject[]]@($SummaryRecords))
    foreach ($gapApp in $GapApps) {
        if (-not $knownIds.Add([string]$gapApp.id)) { throw "Catalog gap AppId is already in the catalog: $($gapApp.id)." }
        $records.Add([pscustomobject]@{
            AppId        = $gapApp.id
            AppName      = $gapApp.displayName
            AppVersion   = $gapApp.version
            AppPublisher = $gapApp.publisher
            Platform     = $gapApp.platform
            DeviceCount  = $gapApp.deviceCount
            CollectionScope = 'AllPlatforms'
            CollectedAtUtc = $CollectedAtUtc
            RelationCollectionScope = $RelationCollectionScope
            RelationEvidenceStatus = 'Pending'
        })
    }
    $sortedApps = @(@($Apps) + @($GapApps) | Sort-Object -Property @{ Expression = { [string]$_.id } } -CaseSensitive)
    $sortedRecords = [Collections.Generic.List[psobject]]::new([psobject[]]@($records | Sort-Object -Property @{ Expression = { [string]$_.AppId } } -CaseSensitive))
    return [pscustomobject]@{ Apps = $sortedApps; SummaryRecords = $sortedRecords }
}

function Write-DiscoveredAppsRelationExportRows {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Apps,
        [Parameter(Mandatory = $true)]$DevicesByAppId,
        [Parameter(Mandatory = $true)][string]$TenantKey
    )

    if ([string]::IsNullOrWhiteSpace($TenantKey)) { throw 'Relation export rows require a TenantKey.' }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Relation export partial CSV does not exist: $Path" }
    $header = ([string](Get-Content -LiteralPath $Path -TotalCount 1 -ErrorAction Stop)).TrimStart([char]0xFEFF)
    if ($header -cne '"TenantKey","AppId","DeviceId"' -or (Get-DiscoveredAppsCsvDataRowCount -Path $Path) -ne 0) {
        throw "Relation export rows require an empty partial CSV with the compact relation header: $Path"
    }

    $quotedTenantKey = '"' + $TenantKey.Replace('"', '""') + '"'
    $countsByAppId = @{}
    [int64]$rows = 0
    $writer = [IO.StreamWriter]::new($Path, $true, [Text.UTF8Encoding]::new($false))
    try {
        foreach ($app in $Apps) {
            $appId = [string]$app.id
            $deviceIds = $DevicesByAppId[$appId]
            if ($null -eq $deviceIds) { throw "Relation export has no device list for AppId=$appId." }
            $prefix = $quotedTenantKey + ',"' + $appId.Replace('"', '""') + '","'
            foreach ($deviceId in $deviceIds) {
                $writer.WriteLine($prefix + $deviceId + '"')
                $rows++
            }
            $countsByAppId[$appId] = $deviceIds.Count
        }
    }
    finally {
        $writer.Dispose()
    }
    return [pscustomobject]@{ Rows = $rows; CountsByAppId = $countsByAppId }
}

function Invoke-DiscoveredAppsRelationExportSource {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Apps,
        [ValidateRange(60, 86400)][int]$TimeoutSeconds = 1800,
        [ValidateRange(0, 100000)][int]$RandomApps = 50,
        [ValidateRange(0, 100000)][int]$TopApps = 10,
        [ValidateRange(0, 100000)][int]$MismatchApps = 20,
        [Parameter(Mandatory = $true)][int]$Seed
    )

    $workingFolder = Join-Path -Path ([IO.Path]::GetTempPath()) -ChildPath ('SmartM365-DiscoveredApps-Export-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $workingFolder -Force -ErrorAction Stop | Out-Null
    try {
        $exportFile = Get-DiscoveredAppsRelationExportCsv -WorkingFolder $workingFolder -TimeoutSeconds $TimeoutSeconds
        $read = Read-DiscoveredAppsRelationExportCsv -Path $exportFile.CsvPath -CatalogAppIds ([string[]]@($Apps | ForEach-Object { [string]$_.id }))
    }
    finally {
        Remove-Item -LiteralPath $workingFolder -Recurse -Force -ErrorAction SilentlyContinue
    }
    WriteLog -Message ("Relation export read: DataRows={0}; CatalogRows={1}; NonCatalogRows={2}; NonCatalogKeys={3}." -f $read.DataRows, $read.AcceptedRows, $read.UnknownKeyRows, $read.UnknownKeys.Count) 'INFO'

    $verification = Test-DiscoveredAppsRelationExportSample -Apps $Apps -DevicesByAppId $read.DevicesByAppId -UnknownKeys $read.UnknownKeys -UnknownDevicesByKey $read.UnknownDevicesByKey -RandomApps $RandomApps -TopApps $TopApps -MismatchApps $MismatchApps -Seed $Seed
    $catalogAdditions = @($verification.CatalogAdditions)
    WriteLog -Message ("Relation export Graph verification: Passed={0}; Seed={1}; AbsentApps={2}; CheckedApps={3}; CheckedPairs={4}; CheckedNonCatalogKeys={5}; StaleNonCatalogKeys={6}; CatalogGapApps={7}; Result={8}" -f $verification.Passed, $verification.Seed, $verification.AbsentApps, $verification.CheckedApps, $verification.CheckedPairs, $verification.CheckedUnknownKeys, $verification.StaleUnknownKeys, $catalogAdditions.Count, $verification.Reason) $(if ($verification.Passed) { 'INFO' } else { 'WARNING' })
    if ($verification.Passed) {
        foreach ($addition in $catalogAdditions) {
            $additionDevices = [Collections.Generic.List[string]]::new([string[]]$read.UnknownDevicesByKey[[string]$addition.id].ToArray())
            $read.DevicesByAppId[[string]$addition.id] = $additionDevices
            WriteLog -Message ("Catalog gap completed from the export: AppId={0}; Name={1}; Version={2}; Devices={3} (Graph-verified)." -f $addition.id, $addition.displayName, $addition.version, $additionDevices.Count) 'INFO'
        }
    }
    else { $catalogAdditions = @() }
    return [pscustomobject]@{
        Passed           = [bool]$verification.Passed
        Reason           = [string]$verification.Reason
        JobId            = $exportFile.JobId
        DevicesByAppId   = $read.DevicesByAppId
        CatalogAdditions = $catalogAdditions
    }
}
# ==========================================================
# MAIN TRY / CATCH / FINALLY
# ==========================================================
$connectedGraphInThisRun = $false
$stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
$script:RunError = $null

try {

    # ----------------------------------------------------------
    # Connect to Microsoft Graph
    # ----------------------------------------------------------
    $graphContext = $null
    if (Get-Command Get-MgContext -ErrorAction SilentlyContinue) {
        try { $graphContext = Get-MgContext -ErrorAction SilentlyContinue } catch {}
    }

    $needConnect = $false

    if ($Connect) {
        if ($graphContext) {
            WriteLog -Message "Connect switch specified: disconnecting the existing Graph session before reconnecting." "INFO"
            try { Disconnect-MgGraph -ErrorAction Stop | Out-Null; Set-SmartM365InventoryConnectionOwnership -Connection Graph -Owned $false } catch {
                WriteLog -Message ("Existing Graph session could not be disconnected cleanly before reconnecting: {0}" -f $_) "WARNING"
            }
        }
        else {
            WriteLog -Message "Connect switch specified: no existing Graph session to disconnect; establishing a new connection." "INFO"
        }
        $needConnect = $true
    } elseif ($graphContext -and (Test-GraphConnection)) {
        WriteLog -Message "Existing Microsoft Graph session detected. Reusing current connection." "INFO"
        $needConnect = $false
    } else {
        WriteLog -Message "No existing Graph session detected. Establishing a new connection..." "INFO"
        $needConnect = $true
    }

    if ($needConnect) {
        WriteLog -Message "Connecting to Microsoft Graph with app-only certificate authentication." "INFO"
        Connect-MgGraph -TenantId $TenantId -ClientId $AppId -CertificateThumbprint $Thumb -NoWelcome | Out-Null; Set-SmartM365InventoryConnectionOwnership -Connection Graph -Owned $true

        if (-not (Test-GraphConnection)) {
            throw "Failed to connect to Microsoft Graph."
        }
        $connectedGraphInThisRun = $true
        WriteLog -Message "Connected to Microsoft Graph successfully." "INFO"
    }

    # ----------------------------------------------------------
    Invoke-SmartM365Preflight -ScriptName $TaskName -OutputPaths @($OutputPath) -RequiredGraphApplicationPermissions @('DeviceManagementApps.Read.All','DeviceManagementManagedDevices.Read.All') -GraphProbeUris @('https://graph.microsoft.com/v1.0/deviceManagement/detectedApps?$top=1') | Out-Null

    # Retrieve all platforms without a diagnostic Windows-only filter.
    # ----------------------------------------------------------
    WriteLog -Message "Retrieving all discovered apps from Intune (all platforms)..." "INFO"
    $appsUri    = 'https://graph.microsoft.com/v1.0/deviceManagement/detectedApps?$top=999&$select=id,displayName,version,publisher,deviceCount,platform'
    $catalog = Get-DiscoveredAppsStableCatalog -Uri $appsUri
    Assert-DiscoveredAppsCatalogRelationScope -RequiresFreshRelations $catalog.RequiresFreshRelations -FreshDeviceDetails:$FreshDeviceDetails -Mode $DeviceDetailMode -MaxApps $MaxApps -MaxItems $MaxItems

    $script:Stat_AppsTotal   = $catalog.Apps.Count
    # The legacy variable name is retained internally; its scope is now all platforms.
    $windowsApps = @($catalog.Apps)
    $script:Stat_AppsWindows = @($windowsApps | Where-Object platform -eq 'windows').Count
    $appsCollectedAtUtc = [datetime]::UtcNow.ToString('o')

    WriteLog -Message "Total apps retrieved (all platforms) : $($script:Stat_AppsTotal)" "INFO"
    WriteLog -Message "Windows apps within the all-platform scope: $($script:Stat_AppsWindows)" "INFO"

    if ($windowsApps.Count -eq 0) {
        if (-not $DryRun) {
            $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
            $latest = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LatestCsvFolderPath' -DefaultValue ''
            Export-SmartM365Csv -Data @() -Columns @('AppId','AppName','AppVersion','AppPublisher','Platform','DeviceCount','CollectionScope','CollectedAtUtc','RelationCollectionScope','RelationEvidenceStatus') `
                -TimestampedPath (Join-Path $OutputPath "Intune_DiscoveredApps_Summary_$stamp.csv") -LatestPath (Join-Path $latest 'Intune_DiscoveredApps_Summary.csv') -NoWeeklyHistory | Out-Null
            Export-SmartM365Csv -Data @() -Columns @('AppId','DeviceId') `
                -TimestampedPath (Join-Path $OutputPath "Intune_DiscoveredApps_AppDeviceRelations_$stamp.csv") -LatestPath (Join-Path $latest 'Intune_DiscoveredApps_AppDeviceRelations.csv') -NoWeeklyHistory | Out-Null
        }
        WriteLog -Message 'Successful empty all-platform application scope. No old application rows retained.' -Level INFO
        $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; return
    }

    # Apply MaxApps limit if set
    if ($MaxApps -gt 0 -and $windowsApps.Count -gt $MaxApps) {
        WriteLog -Message "MaxApps=$($MaxApps): limiting processing to first $($MaxApps) apps." "WARNING"
        $windowsApps = $windowsApps | Select-Object -First $MaxApps
    }

    # ----------------------------------------------------------
    # Build Summary records, but publish only after DeviceDetail is complete
    # ----------------------------------------------------------
    WriteLog -Message "Building Summary records..." "INFO"
    $summaryRecords = [System.Collections.Generic.List[psobject]]::new()
    foreach ($app in $windowsApps) {
        $summaryRecords.Add([pscustomobject]@{
            AppId        = $app.id
            AppName      = $app.displayName
            AppVersion   = $app.version
            AppPublisher = $app.publisher
            Platform     = $app.platform
            DeviceCount  = $app.deviceCount
            CollectionScope = 'AllPlatforms'
            CollectedAtUtc = $appsCollectedAtUtc
            RelationCollectionScope = $DeviceDetailMode
            RelationEvidenceStatus = 'Pending'
        })
    }
    WriteLog -Message "Summary records built: $($summaryRecords.Count) rows." "INFO"

    $globalPath = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LatestCsvFolderPath' -DefaultValue ''
    WriteLog -Message "Summary publication deferred until the DeviceDetail dataset is complete and finalized." "INFO"

    # ----------------------------------------------------------
    # Build DeviceDetail records with streaming export and resume support
    # ----------------------------------------------------------
    $detailRecords = [System.Collections.Generic.List[psobject]]::new()
    $actualDeviceCountsByAppId = @{}
    $deviceDetailManifestStatsById = @{}
    $detailApps = switch ($DeviceDetailMode) {
        'None' { @() }
        'NonZero' { @($windowsApps | Where-Object { [int]($_.deviceCount) -gt 0 }) }
        'Top' {
            @($windowsApps |
                Sort-Object -Property @{ Expression = { [int]($_.deviceCount) }; Descending = $true }, displayName, version |
                Select-Object -First $TopAppsByDeviceCount)
        }
        default { @($windowsApps) }
    }

    $script:Stat_DetailAppsTargeted = $detailApps.Count
    WriteLog -Message ("Device detail mode '{0}' selected {1} app(s) out of {2} apps." -f $DeviceDetailMode, $detailApps.Count, $windowsApps.Count) "INFO"

    if ($DeviceDetailMode -eq 'None') {
        WriteLog -Message "DeviceDetailMode=None; skipping per-app managedDevices retrieval." "INFO"
    } elseif ($detailApps.Count -eq 0) {
        WriteLog -Message "No applications selected for DeviceDetail export (mode=$DeviceDetailMode)." "INFO"
    } else {
        WriteLog -Message "Building DeviceDetail records for $($detailApps.Count) applications (mode=$DeviceDetailMode)..." "INFO"

        $detailBaseFileName = Add-SmartM365MaxItemsSuffixToBaseName -BaseFileName 'Intune_DiscoveredApps_AppDeviceRelations'
        $legacyDetailBaseFileName = Add-SmartM365MaxItemsSuffixToBaseName -BaseFileName 'Intune_DiscoveredApps_DeviceDetail'
        $detailTargetAppIdsHash = Get-DiscoveredAppsTargetAppIdsHash -AppIds @($detailApps | ForEach-Object { [string]$_.id })
        $detailTimestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
        $script:DeviceDetailResumePath = Join-Path -Path $OutputPath -ChildPath "$detailBaseFileName.resume.json"
        if (-not $DryRun) { $script:DeviceDetailResumePath = Resolve-DiscoveredAppsResumePath -Path $script:DeviceDetailResumePath }
        $processedAppIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $cachedAppIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $streamingEnabled = -not $DryRun

        if ($streamingEnabled -and $ResetResume) {
            $oldState = Get-DiscoveredAppsResumeState -Path $script:DeviceDetailResumePath
            if ($oldState -and $oldState.PartialPath) { Remove-Item -LiteralPath ([string]$oldState.PartialPath) -Force -ErrorAction SilentlyContinue }
            if ($oldState -and $oldState.TimestampedPath) { Remove-Item -LiteralPath ([string]$oldState.TimestampedPath) -Force -ErrorAction SilentlyContinue }
            Remove-Item -LiteralPath $script:DeviceDetailResumePath -Force -ErrorAction SilentlyContinue
            WriteLog -Message "ResetResume enabled; previous DeviceDetail resume state removed." "INFO"
        }

        $resumeState = if ($streamingEnabled) { Get-DiscoveredAppsResumeState -Path $script:DeviceDetailResumePath } else { $null }
        $resumeStateCompatible = Test-DiscoveredAppsResumeStateCompatible -State $resumeState -Mode $DeviceDetailMode -TargetCount $script:Stat_DetailAppsTargeted -TargetAppIdsHash $detailTargetAppIdsHash -ResumeContractVersion $script:DeviceDetailResumeContractVersion -FreshDeviceDetails:($FreshDeviceDetails -and -not $ResumeVerifiedFreshCheckpoint)
        if ($ResumeVerifiedFreshCheckpoint) {
            if (-not $resumeStateCompatible) {
                throw 'Verified fresh recovery rejected: checkpoint, partial CSV or current catalog is incompatible. Existing files are preserved.'
            }
            Assert-DiscoveredAppsVerifiedFreshCheckpoint -State $resumeState -CheckpointPath $script:DeviceDetailResumePath `
                -CheckpointSha256 $ExpectedResumeCheckpointSha256 -PartialSha256 $ExpectedResumePartialSha256 `
                -TargetAppIds @($detailApps | ForEach-Object { [string]$_.id }) -TenantKey ([string]$global:SmartM365TenantKey)
        }

        if ($resumeStateCompatible) {
            if ($ResumeVerifiedFreshCheckpoint) {
                $null = Save-DiscoveredAppsPreviousCheckpoint -Path $script:DeviceDetailResumePath
                $script:DeviceDetailPartialPath = Join-Path -Path $OutputPath -ChildPath "$detailBaseFileName`_$detailTimestamp.partial.csv"
                $script:DeviceDetailTimestampedPath = Join-Path -Path $OutputPath -ChildPath "$detailBaseFileName`_$detailTimestamp.csv"
                if (Test-Path -LiteralPath $script:DeviceDetailPartialPath) {
                    throw 'Verified fresh recovery copy path already exists; existing files are preserved.'
                }
                Copy-Item -LiteralPath ([string]$resumeState.PartialPath) -Destination $script:DeviceDetailPartialPath -ErrorAction Stop
                if ((Get-FileHash -LiteralPath $script:DeviceDetailPartialPath -Algorithm SHA256).Hash -ne $ExpectedResumePartialSha256) {
                    throw 'Verified fresh recovery copy SHA-256 differs from the approved partial CSV.'
                }
                WriteLog -Message "Verified fresh recovery uses a separate partial CSV copy: $script:DeviceDetailPartialPath" 'INFO'
            } else {
                $script:DeviceDetailPartialPath = [string]$resumeState.PartialPath
                $script:DeviceDetailTimestampedPath = [string]$resumeState.TimestampedPath
                Repair-DiscoveredAppsResumePartialCsv -Path $script:DeviceDetailPartialPath -CheckpointLength ([int64]$resumeState.PartialLength) | Out-Null
            }
            foreach ($id in @($resumeState.ProcessedAppIds)) {
                if (-not [string]::IsNullOrWhiteSpace([string]$id)) { [void]$processedAppIds.Add([string]$id) }
            }
            foreach ($property in @($resumeState.ActualDeviceCounts.PSObject.Properties)) {
                $actualDeviceCountsByAppId[[string]$property.Name] = [int]$property.Value
            }
            $script:Stat_AppsProcessed = [int]$resumeState.ProcessedCount
            $script:Stat_AppsSkipped = if ($ResumeVerifiedFreshCheckpoint) { 0 } else { [int]$resumeState.SkippedCount }
            $script:Stat_DeviceDetailRows = [int]$resumeState.DeviceDetailRows
            WriteLog -Message "Resuming DeviceDetail export from $($processedAppIds.Count) processed app ids; partial CSV: $script:DeviceDetailPartialPath" "INFO"
        } else {
            if ($resumeState) {
                $null = Save-DiscoveredAppsPreviousCheckpoint -Path $script:DeviceDetailResumePath
                WriteLog -Message 'Previous DeviceDetail checkpoint and partial CSV preserved. Preparing a new export for the current app set.' 'WARNING'
            }
            $script:DeviceDetailPartialPath = Join-Path -Path $OutputPath -ChildPath "$detailBaseFileName`_$detailTimestamp.partial.csv"
            $script:DeviceDetailTimestampedPath = Join-Path -Path $OutputPath -ChildPath "$detailBaseFileName`_$detailTimestamp.csv"
            if (Test-Path -LiteralPath $script:DeviceDetailPartialPath) { throw 'New partial CSV path already exists; preserving it instead of overwriting.' }
            # The old checkpoint remains until the first atomic new checkpoint publication.
            if ($streamingEnabled) {
                Write-DiscoveredAppsCsvRows -Path $script:DeviceDetailPartialPath -Rows @()
            }

            if ($streamingEnabled -and $script:UsePreviousDeviceDetailCache -and $DeviceDetailMode -ne 'None') {
                $cacheCandidates = New-Object 'System.Collections.Generic.List[string]'
                foreach ($cacheBaseFileName in @($detailBaseFileName, $legacyDetailBaseFileName)) {
                    if (-not [string]::IsNullOrWhiteSpace($globalPath)) {
                        $cacheCandidates.Add((Join-Path -Path $globalPath -ChildPath "$cacheBaseFileName.csv")) | Out-Null
                    }
                    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
                        $cacheCandidates.Add((Join-Path -Path $OutputPath -ChildPath "$cacheBaseFileName.csv")) | Out-Null
                    }
                }

                $cachePath = @($cacheCandidates | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1)[0]
                if ($cachePath) {
                    WriteLog -Message "Previous app-device relation cache candidate found: $cachePath" "INFO"
                    $cacheResult = Use-DiscoveredAppsDeviceDetailCache `
                        -CachePath $cachePath `
                        -TargetApps @($detailApps) `
                        -PartialPath $script:DeviceDetailPartialPath `
                        -ProcessedAppIds $processedAppIds `
                        -CachedAppIds $cachedAppIds `
                        -ActualDeviceCountsByAppId $actualDeviceCountsByAppId `
                        -MaxAgeDays $DeviceDetailCacheMaxAgeDays

                    if ($cacheResult.Used) {
                        $script:Stat_DetailAppsFromCache = [int]$cacheResult.Apps
                        $script:Stat_DeviceDetailRowsFromCache = [int]$cacheResult.Rows
                        $script:Stat_AppsProcessed += [int]$cacheResult.Apps
                        $script:Stat_DeviceDetailRows += [int]$cacheResult.Rows
                        foreach ($cacheStatEntry in @($cacheResult.ManifestStats.GetEnumerator())) {
                            $cacheStat = $cacheStatEntry.Value
                            if ($cacheStat -and -not [string]::IsNullOrWhiteSpace([string]$cacheStat.AppId)) {
                                $deviceDetailManifestStatsById[[string]$cacheStat.AppId] = $cacheStat
                            }
                        }
                        WriteLog -Message ("Previous app-device relation cache reused: Apps={0}; Rows={1}; ManifestUsed={2}; Cache={3}" -f $cacheResult.Apps, $cacheResult.Rows, $cacheResult.ManifestUsed, $cacheResult.CachePath) "INFO"
                    } else {
                        WriteLog -Message ("Previous app-device relation cache not reused: {0}" -f $cacheResult.Reason) "INFO"
                    }
                } else {
                    WriteLog -Message "No previous app-device relation cache found; falling back to DeviceDetailMode=$DeviceDetailMode Graph collection." "INFO"
                }
            } elseif ($RefreshDeviceDetailCache) {
                WriteLog -Message "RefreshDeviceDetailCache specified; previous DeviceDetail cache bypassed." "INFO"
            }
        }


        $relationExportUsed = $false
        if ($RelationSource -eq 'Export') {
            $relationExportBlockers = @(
                if (-not $streamingEnabled) { 'DryRun' }
                if ($DeviceDetailMode -ne 'All') { "DeviceDetailMode=$DeviceDetailMode" }
                if ($MaxApps -ne 0 -or $MaxItems -ne 0) { 'bounded app or item run' }
                if ($ResumeVerifiedFreshCheckpoint -or $resumeStateCompatible -or $processedAppIds.Count -gt 0) { 'resumed or reused relations' }
            )
            if ($relationExportBlockers.Count -gt 0) {
                $script:RelationSourceUsed = 'Graph (export not applicable: ' + ($relationExportBlockers -join ', ') + ')'
                WriteLog -Message ("Relation export not applicable ({0}); Graph relation collection is used." -f ($relationExportBlockers -join ', ')) 'WARNING'
            }
            else {
                $relationExportWriteStarted = $false
                try {
                    $relationExportSeed = Get-Random -Minimum 1 -Maximum ([int]::MaxValue)
                    $relationExport = Invoke-DiscoveredAppsRelationExportSource -Apps $detailApps -TimeoutSeconds $script:RelationExportJobTimeoutSeconds `
                        -RandomApps $RelationExportVerifyRandomApps -TopApps $script:RelationExportVerifyTopApps -MismatchApps $script:RelationExportVerifyMismatchApps -Seed $relationExportSeed
                    if ($relationExport.Passed) {
                        # From here a failure stops the run: scope and partial CSV are no longer those of the Graph path.
                        $relationExportWriteStarted = $true
                        $catalogGapApps = @($relationExport.CatalogAdditions)
                        if ($catalogGapApps.Count -gt 0) {
                            # Applications the catalog listing missed but Graph confirmed with an identical device set
                            # join the catalog scope: Summary, relations and every publication gate count them.
                            $completedCatalog = Add-DiscoveredAppsCatalogGapApps -Apps @($windowsApps) -SummaryRecords $summaryRecords -GapApps $catalogGapApps `
                                -CollectedAtUtc $appsCollectedAtUtc -RelationCollectionScope $DeviceDetailMode
                            $windowsApps = @($completedCatalog.Apps)
                            $summaryRecords = $completedCatalog.SummaryRecords
                            $detailApps = @($windowsApps)
                            $script:Stat_AppsTotal = $windowsApps.Count
                            $script:Stat_AppsWindows = @($windowsApps | Where-Object platform -eq 'windows').Count
                            $script:Stat_DetailAppsTargeted = $detailApps.Count
                            $detailTargetAppIdsHash = Get-DiscoveredAppsTargetAppIdsHash -AppIds @($detailApps | ForEach-Object { [string]$_.id })
                            WriteLog -Message ("Catalog completed from the relation export: {0} Graph-verified app(s) added; catalog scope is now {1} apps." -f $catalogGapApps.Count, $windowsApps.Count) 'INFO'
                        }
                        $relationTenantKey = [string](@([pscustomobject]@{ AppId = 'tenant-key'; DeviceId = 'tenant-key' } | Add-SmartM365TenantKey)[0].TenantKey)
                        $relationExportRows = Write-DiscoveredAppsRelationExportRows -Path $script:DeviceDetailPartialPath -Apps $detailApps -DevicesByAppId $relationExport.DevicesByAppId -TenantKey $relationTenantKey
                        foreach ($exportApp in $detailApps) {
                            $exportAppId = [string]$exportApp.id
                            $actualDeviceCountsByAppId[$exportAppId] = [int]$relationExportRows.CountsByAppId[$exportAppId]
                            [void]$processedAppIds.Add($exportAppId)
                        }
                        $script:Stat_AppsProcessed += $detailApps.Count
                        $script:Stat_DeviceDetailRows += $relationExportRows.Rows
                        $relationExportUsed = $true
                        $script:RelationSourceUsed = "AppInvRawData (JobId=$($relationExport.JobId); Graph-verified; catalog gaps completed: $($catalogGapApps.Count))"
                        WriteLog -Message ("Relation export published to the partial CSV: Apps={0}; Rows={1}; JobId={2}." -f $detailApps.Count, $relationExportRows.Rows, $relationExport.JobId) 'INFO'
                    }
                    else {
                        $script:RelationSourceUsed = 'Graph (export fallback: ' + $relationExport.Reason + ')'
                        WriteLog -Message ("Relation export rejected; Graph relation collection is used. Reason: {0}" -f $relationExport.Reason) 'WARNING'
                    }
                }
                catch {
                    # Once rows reach the partial CSV a failure cannot fall back safely: the run stops instead.
                    if ($relationExportWriteStarted) { throw }
                    $script:RelationSourceUsed = 'Graph (export fallback: ' + (Get-ShortGraphErrorMessage -ErrorRecord $_) + ')'
                    WriteLog -Message ("Relation export failed; Graph relation collection is used. Reason: {0}" -f (Get-ShortGraphErrorMessage -ErrorRecord $_)) 'WARNING'
                }
                $relationExport = $null
            }
        }
        $relationLoopApps = if ($relationExportUsed) { @() } else { $detailApps }

        $seenAppDevicePairs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $appsForRelationBatch = @($detailApps | Where-Object { -not $processedAppIds.Contains([string]$_.id) })
        $relationPrefetchAppCount = 200
        $relationChunkOffset = 0
        $appDeviceRelationMap = @{}
        $relationChunkAppIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        WriteLog -Message ("Device relation prefetch will stream {0} remaining app(s) in chunks of at most {1}." -f $appsForRelationBatch.Count, $relationPrefetchAppCount) 'INFO'

        $appIndex = 0
        foreach ($app in $relationLoopApps) {
            $appIndex++
            if ($processedAppIds.Contains([string]$app.id)) {
                if (-not $cachedAppIds.Contains([string]$app.id)) {
                    $script:Stat_DetailAppsSkippedByResume++
                }
                continue
            }
            if (-not $relationChunkAppIds.Contains([string]$app.id)) {
                if ($relationChunkOffset -ge $appsForRelationBatch.Count) {
                    throw "Internal DeviceDetail relation prefetch state is exhausted before AppId '$($app.id)'."
                }

                $relationChunkLast = [math]::Min($relationChunkOffset + $relationPrefetchAppCount - 1, $appsForRelationBatch.Count - 1)
                $relationChunkApps = @($appsForRelationBatch[$relationChunkOffset..$relationChunkLast])
                $relationChunkAppIds.Clear()
                foreach ($relationApp in $relationChunkApps) { [void]$relationChunkAppIds.Add([string]$relationApp.id) }
                $appDeviceRelationMap = Get-DiscoveredAppDeviceRelationBatchMap -Apps $relationChunkApps -DelayMs $DelayMs
                WriteLog -Message ("Device relation chunk completed: Apps={0}-{1}/{2}; BatchResults={3}. Rows will now be streamed and checkpointed." -f ($relationChunkOffset + 1), ($relationChunkLast + 1), $appsForRelationBatch.Count, $appDeviceRelationMap.Count) 'INFO'
                $relationChunkOffset = $relationChunkLast + 1
            }

            $pctComplete = [math]::Round(($appIndex / $detailApps.Count) * 100, 1)
            Write-Progress `
                -Activity "Collecting Intune discovered app device details" `
                -Status "App $appIndex / $($detailApps.Count): $($app.displayName) v$($app.version) ($pctComplete%)" `
                -PercentComplete $pctComplete

            if ($ProgressEveryApps -gt 0 -and (($appIndex % $ProgressEveryApps -eq 0) -or $appIndex -eq $detailApps.Count)) {
                WriteLog -Message ("Device detail progress: {0}/{1} apps ({2}%). DetailRows={3}; Processed={4}; Skipped={5}; CacheApps={6}; ResumedSkipped={7}; GraphCalls={8}; ThrottleRetries={9}" -f $appIndex, $detailApps.Count, $pctComplete, $script:Stat_DeviceDetailRows, $script:Stat_AppsProcessed, $script:Stat_AppsSkipped, $script:Stat_DetailAppsFromCache, $script:Stat_DetailAppsSkippedByResume, $script:Stat_GraphCalls, $script:Stat_ThrottleRetries) "INFO"
            }

            try {
                $devicesUri = 'https://graph.microsoft.com/v1.0/deviceManagement/detectedApps/' + $app.id + '/managedDevices' +
                    '?$top=999&$select=id'
                $devices = if ($appDeviceRelationMap.ContainsKey([string]$app.id)) {
                    @($appDeviceRelationMap[[string]$app.id])
                }
                else {
                    if ($DelayMs -gt 0) { Start-Sleep -Milliseconds $DelayMs }
                    Invoke-GraphPagedRequest -InitialUri $devicesUri
                }

                $appRows = [System.Collections.Generic.List[psobject]]::new()
                $validatedDeviceIds = @(Get-DiscoveredAppsStableDeviceIds -Devices @($devices) -AppId $app.id -InitialUri $devicesUri)
                foreach ($deviceId in $validatedDeviceIds) {
                    $pairKey = '{0}|{1}' -f $app.id, $deviceId
                    if (-not $seenAppDevicePairs.Add($pairKey)) { throw "Repeated app/device pair during acquisition: AppId=$($app.id); refusing to silently drop a relation." }
                    $appRows.Add((ConvertTo-DiscoveredAppsAppDeviceRelationRecord -App $app -DeviceId $deviceId))
                    $script:Stat_DeviceDetailRows++
                }
                $actualDeviceCountsByAppId[[string]$app.id] = $appRows.Count
                $appManifestDeviceRows = $appRows.Count
                $deviceDetailManifestStatsById[[string]$app.id] = [pscustomobject]@{
                    AppId        = [string]$app.id
                    AppName      = [string]$app.displayName
                    AppVersion   = [string]$app.version
                    Publisher    = [string]$app.publisher
                    Platform     = [string]$app.platform
                    Rows         = [int]$appRows.Count
                    DeviceRows   = [int]$appManifestDeviceRows
                    MetadataOk   = $true
                    EnrichmentOk = $true
                }

                if ($streamingEnabled) {
                    Write-DiscoveredAppsCsvRows -Path $script:DeviceDetailPartialPath -Rows @($appRows)
                } else {
                    foreach ($row in $appRows) { $detailRecords.Add($row) }
                }

                $script:Stat_AppsProcessed++
                [void]$processedAppIds.Add([string]$app.id)

                if ($streamingEnabled -and (($script:Stat_AppsProcessed + $script:Stat_AppsSkipped) % 25 -eq 0 -or $appIndex -eq $detailApps.Count)) {
                    Save-DiscoveredAppsResumeState `
                        -Path $script:DeviceDetailResumePath `
                        -PartialPath $script:DeviceDetailPartialPath `
                        -TimestampedPath $script:DeviceDetailTimestampedPath `
                        -Mode $DeviceDetailMode `
                        -TargetCount $script:Stat_DetailAppsTargeted `
                        -ResumeContractVersion $script:DeviceDetailResumeContractVersion `
                        -TargetAppIdsHash $detailTargetAppIdsHash `
                        -ProcessedAppIds @($processedAppIds) `
                        -ProcessedCount $script:Stat_AppsProcessed `
                        -SkippedCount $script:Stat_AppsSkipped `
                        -DetailRows $script:Stat_DeviceDetailRows `
                        -ActualDeviceCounts $actualDeviceCountsByAppId
                }
            } catch {
                WriteLog -Message "Failed to retrieve devices for app '$($app.displayName)' (Id=$($app.id)): $_" "WARNING"
                $script:Stat_AppsSkipped++
                if ($streamingEnabled) {
                    Save-DiscoveredAppsResumeState `
                        -Path $script:DeviceDetailResumePath `
                        -PartialPath $script:DeviceDetailPartialPath `
                        -TimestampedPath $script:DeviceDetailTimestampedPath `
                        -Mode $DeviceDetailMode `
                        -TargetCount $script:Stat_DetailAppsTargeted `
                        -ResumeContractVersion $script:DeviceDetailResumeContractVersion `
                        -TargetAppIdsHash $detailTargetAppIdsHash `
                        -ProcessedAppIds @($processedAppIds) `
                        -ProcessedCount $script:Stat_AppsProcessed `
                        -SkippedCount $script:Stat_AppsSkipped `
                        -DetailRows $script:Stat_DeviceDetailRows `
                        -ActualDeviceCounts $actualDeviceCountsByAppId
                }
            }
        }

        Write-Progress -Activity "Collecting Intune discovered app device details" -Completed

        if ($streamingEnabled) {
            Save-DiscoveredAppsResumeState `
                -Path $script:DeviceDetailResumePath `
                -PartialPath $script:DeviceDetailPartialPath `
                -TimestampedPath $script:DeviceDetailTimestampedPath `
                -Mode $DeviceDetailMode `
                -TargetCount $script:Stat_DetailAppsTargeted `
                -ResumeContractVersion $script:DeviceDetailResumeContractVersion `
                -TargetAppIdsHash $detailTargetAppIdsHash `
                -ProcessedAppIds @($processedAppIds) `
                -ProcessedCount $script:Stat_AppsProcessed `
                -SkippedCount $script:Stat_AppsSkipped `
                -DetailRows $script:Stat_DeviceDetailRows `
                -ActualDeviceCounts $actualDeviceCountsByAppId

            if ($script:Stat_AppsProcessed -eq $script:Stat_DetailAppsTargeted) {
                foreach ($manifestApp in @($detailApps)) {
                    $manifestAppId = [string]$manifestApp.id
                    if (-not $actualDeviceCountsByAppId.ContainsKey($manifestAppId)) {
                        throw "AppDeviceRelations manifest gate failed: missing actual device count for AppId '$manifestAppId'."
                    }
                    $manifestDeviceRows = [int]$actualDeviceCountsByAppId[$manifestAppId]
                    $deviceDetailManifestStatsById[$manifestAppId] = [pscustomobject]@{
                        AppId        = $manifestAppId
                        AppName      = [string]$manifestApp.displayName
                        AppVersion   = [string]$manifestApp.version
                        Publisher    = [string]$manifestApp.publisher
                        Platform     = [string]$manifestApp.platform
                        Rows         = $manifestDeviceRows
                        DeviceRows   = $manifestDeviceRows
                        MetadataOk   = $true
                        EnrichmentOk = $true
                    }
                }
                if ($deviceDetailManifestStatsById.Count -ne $script:Stat_DetailAppsTargeted) {
                    throw "AppDeviceRelations manifest gate failed: StatsApps=$($deviceDetailManifestStatsById.Count); TargetApps=$($script:Stat_DetailAppsTargeted)."
                }
                $expectedRelationRows = [int64](($actualDeviceCountsByAppId.Values | Measure-Object -Sum).Sum)
                if ($expectedRelationRows -ne [int64]$script:Stat_DeviceDetailRows) {
                    throw "AppDeviceRelations counter gate failed: ActualDeviceCountSum=$expectedRelationRows; DetailRowsCounter=$($script:Stat_DeviceDetailRows)."
                }

                $completedPath = Complete-DiscoveredAppsStreamExport `
                    -PartialPath $script:DeviceDetailPartialPath `
                    -TimestampedPath $script:DeviceDetailTimestampedPath `
                    -OutputPath $OutputPath `
                    -GlobalPath $globalPath `
                    -BaseFileName $detailBaseFileName `
                    -ExpectedDataRows $expectedRelationRows
                if ($completedPath) {
                    $script:DeviceDetailCompleted = $true
                    $deviceDetailManifestRoots = @($OutputPath, $(if ([string]::IsNullOrWhiteSpace($globalPath)) { $OutputPath } else { $globalPath })) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | Select-Object -Unique
                    foreach ($deviceDetailManifestRoot in $deviceDetailManifestRoots) {
                        $deviceDetailLatestForManifest = Join-Path -Path $deviceDetailManifestRoot -ChildPath ("$detailBaseFileName.csv")
                        if ((Resolve-SmartM365SourcePublicationPath -Path $deviceDetailLatestForManifest) -cne $deviceDetailLatestForManifest) {
                            # The cache manifest describes the promoted DATA-LAST file, so it follows the promotion.
                            Add-SmartM365StagedPublicationAction -Path $deviceDetailLatestForManifest -Callback {
                                param($CsvPath, $StatsById)
                                Write-DiscoveredAppsDeviceDetailCacheManifest -CsvPath $CsvPath -StatsById $StatsById | Out-Null
                            } -ArgumentList @($deviceDetailLatestForManifest, $deviceDetailManifestStatsById)
                        }
                        else {
                            Write-DiscoveredAppsDeviceDetailCacheManifest -CsvPath $deviceDetailLatestForManifest -StatsById $deviceDetailManifestStatsById | Out-Null
                        }
                    }
                    Remove-Item -LiteralPath $script:DeviceDetailResumePath -Force -ErrorAction SilentlyContinue
                }
            } else {
                WriteLog -Message "DeviceDetail export incomplete; partial CSV and resume state kept: $script:DeviceDetailPartialPath" "WARNING"
            }
        }
    }
    if ($DeviceDetailMode -eq 'All' -and $script:Stat_DetailAppsTargeted -ne $summaryRecords.Count) {
        throw "Discovered Apps publication gate failed: SummaryRows=$($summaryRecords.Count) DetailTargetApps=$($script:Stat_DetailAppsTargeted)."
    }
    if (-not $DryRun -and $script:Stat_DetailAppsTargeted -gt 0 -and -not $script:DeviceDetailCompleted) {
        throw "Discovered Apps publication gate failed: DeviceDetail is incomplete, so the newer Summary will not replace DATA-LAST. Resume state: $($script:DeviceDetailResumePath)"
    }
    $deviceCountReconciliation = Update-DiscoveredAppsSummaryDeviceCounts -SummaryRecords $summaryRecords -ActualDeviceCountsByAppId $actualDeviceCountsByAppId -RequireComplete:($DeviceDetailMode -eq 'All')
    $deviceCountReconciledApps = [int]$deviceCountReconciliation.ChangedApps
    foreach ($summaryRow in $summaryRecords) {
        $summaryRow.RelationEvidenceStatus = if ($DeviceDetailMode -eq 'None') { 'NotCollected' } elseif ($script:Stat_DetailAppsFromCache -gt 0 -or $script:Stat_DetailAppsSkippedByResume -gt 0) { 'ReusedEvidence' } else { 'Fresh' }
    }
    WriteLog -Message ("Summary DeviceCount reconciliation: ComparedApps={0}; ChangedApps={1}; NetDelta={2}." -f $deviceCountReconciliation.ComparedApps, $deviceCountReconciliation.ChangedApps, $deviceCountReconciliation.NetDelta) "INFO"



    if ($DryRun) {
        WriteLog -Message "DryRun enabled - Summary CSV export skipped." "INFO"
    } else {
        WriteLog -Message "DeviceDetail publication gate passed. Publishing the matching Summary generation ($($summaryRecords.Count) rows)..." "INFO"
        ExportAndCopyCsv `
            -BaseFileName "Intune_DiscoveredApps_Summary" `
            -OutputPath $OutputPath `
            -GlobalPath $globalPath `
            -Data $summaryRecords `
            -Encoding "UTF8" `
            -NoTypeInformation `
            -SkipWeeklyHistory

        $summaryBaseFileName = Add-SmartM365MaxItemsSuffixToBaseName -BaseFileName 'Intune_DiscoveredApps_Summary'
        $summaryLatestRoot = if ([string]::IsNullOrWhiteSpace($globalPath)) { $OutputPath } else { $globalPath }
        $summaryLatestPath = Join-Path -Path $summaryLatestRoot -ChildPath "$summaryBaseFileName.csv"
        # A staged run validates the copy that its completion will promote.
        $summaryWrittenPath = Resolve-SmartM365SourcePublicationPath -Path $summaryLatestPath
        if (-not (Test-Path -LiteralPath $summaryWrittenPath -PathType Leaf)) {
            throw "Discovered Apps publication gate failed: Summary latest CSV was not created: $summaryWrittenPath"
        }
        $publishedSummary = @(Import-Csv -LiteralPath $summaryWrittenPath)
        if ($publishedSummary.Count -ne $summaryRecords.Count) {
            throw "Discovered Apps publication gate failed: Summary latest row count is $($publishedSummary.Count); expected $($summaryRecords.Count). Path: $summaryLatestPath"
        }
        $publishedSummaryByAppId = @{}
        foreach ($publishedRow in $publishedSummary) {
            $publishedSummaryByAppId[[string]$publishedRow.AppId] = [int]$publishedRow.DeviceCount
        }
        $publishedCountMismatchAppId = @($actualDeviceCountsByAppId.Keys | Where-Object {
            -not $publishedSummaryByAppId.ContainsKey([string]$_) -or
            [int]$publishedSummaryByAppId[[string]$_] -ne [int]$actualDeviceCountsByAppId[[string]$_]
        } | Select-Object -First 1)
        if ($publishedCountMismatchAppId.Count -gt 0) {
            $mismatchAppId = [string]$publishedCountMismatchAppId[0]
            throw "Discovered Apps publication gate failed: published Summary DeviceCount does not match finalized DeviceDetail for AppId '$mismatchAppId'."
        }
        WriteLog -Message "Summary publication completed and validated: Rows=$($publishedSummary.Count); ReconciledDeviceCounts=$deviceCountReconciledApps; Path=$summaryLatestPath" "INFO"
        if ($script:DeviceDetailCompleted -and -not (Test-SmartM365MaxItemsMode)) {
            $deviceDetailLatestRoot = if ([string]::IsNullOrWhiteSpace($globalPath)) { $OutputPath } else { $globalPath }
            $deviceDetailLatestPath = Join-Path -Path $deviceDetailLatestRoot -ChildPath "$detailBaseFileName.csv"
            $deviceDetailWrittenPath = Resolve-SmartM365SourcePublicationPath -Path $deviceDetailLatestPath
            if (-not (Test-Path -LiteralPath $deviceDetailWrittenPath -PathType Leaf)) {
                throw "Discovered Apps publication gate failed: finalized AppDeviceRelations latest CSV was not found for WeeklyHistory: $deviceDetailWrittenPath"
            }

            $weeklyHistoryRoot = Join-Path -Path $OutputPath -ChildPath 'WeeklyHistory'
            $weeklySummaryHistoryRoot = Join-Path -Path $OutputPath -ChildPath 'SummaryHistory'
            $weeklyRetentionWeeks = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'WeeklyHistoryRetentionWeeks' -DefaultValue 5)
            Save-DiscoveredAppsHistoricalSummaries -WeeklyHistoryRoot $weeklyHistoryRoot -SummaryHistoryRoot $weeklySummaryHistoryRoot -RetentionWeeks $weeklyRetentionWeeks
            Add-SmartM365WeeklyHistory -SourceCsvPaths @($summaryWrittenPath, $deviceDetailWrittenPath) -HistoryRootPath $weeklyHistoryRoot -RetentionWeeks $weeklyRetentionWeeks -OverwriteExisting -UploadChangedFilesOnly | Out-Null
            WriteLog -Message "Summary and AppDeviceRelations WeeklyHistory publication completed in one batch: $weeklyHistoryRoot" "INFO"

            if ($DeviceDetailMode -eq 'All' -and $MaxApps -eq 0) {
                $publishedThisRun = $global:csvGeneratedPaths -and
                    $global:csvGeneratedPaths.Contains($summaryLatestPath) -and
                    $global:csvGeneratedPaths.Contains($deviceDetailLatestPath)
                if (-not $publishedThisRun) {
                    throw 'Discovered Apps publication gate failed: Summary and AppDeviceRelations must both be published in the current run before retiring DeviceDetail.'
                }
                Remove-LegacyDiscoveredAppsDeviceDetailExport -CurrentOutputPath $OutputPath -LatestOutputPath $deviceDetailLatestRoot
            }
            else {
                WriteLog -Message ("Legacy DeviceDetail retirement skipped because the run is bounded: DeviceDetailMode={0}; MaxApps={1}." -f $DeviceDetailMode, $MaxApps) 'INFO'
            }
        }

    }

    WriteLog -Message ("DeviceDetail completed. TargetApps={0}; Processed={1}; Skipped={2}; CacheApps={3}; ResumedSkipped={4}; Rows={5}; CacheRows={6}" -f $script:Stat_DetailAppsTargeted, $script:Stat_AppsProcessed, $script:Stat_AppsSkipped, $script:Stat_DetailAppsFromCache, $script:Stat_DetailAppsSkippedByResume, $script:Stat_DeviceDetailRows, $script:Stat_DeviceDetailRowsFromCache) "INFO"


    $smartM365RunGuard.ReachedTerminal=$true
} catch {
    if ($_.Exception -is [Management.Automation.PipelineStoppedException] -or $_.Exception -is [OperationCanceledException]) { throw }
    $smartM365RunGuard.ErrorRecord=$_

    $globalError = $_
    $script:RunError = $globalError
    WriteLog -Message ("Global error in $TaskName : {0}" -f $globalError) "ERROR"
    Write-Host "A global error occurred. Check the log file for details." -ForegroundColor Red

    try {
        $title = "Intune Discovered Apps - ERROR"
        $msg   = @"
An error occurred in script $($MyInvocation.MyCommand.Name) on $(Get-Date -Format "yyyy-MM-dd HH:mm:ss").

Error message:
$($globalError.Exception.Message)

See attached log file for details:
$($global:LogTextFile)
"@
        $bodyHtml    = NewSimpleEmailBody -Title $title -Message $msg
        $attachments = @()
        if ($global:LogTextFile -and (Test-Path $global:LogTextFile)) {
            $attachments = @($global:LogTextFile)
        }
        SendEmailHtmlReport -BodyHtml $bodyHtml -Subject $title -Attachments $attachments -VerboseLog -MailPurpose Error
    } catch {
        WriteLog -Message ("Failed to send error notification email: {0}" -f $_) "ERROR"
    }

} finally {
    $smartM365RunGuard.InCleanup=$true

    Write-Progress -Activity 'Retrieving device details per app' -Completed -ErrorAction SilentlyContinue

    if ($connectedGraphInThisRun) {
        Write-Host "`n--- Disconnect Cloud Services ---"
        try { Disconnect-MgGraph | Out-Null; Set-SmartM365InventoryConnectionOwnership -Connection Graph -Owned $false } catch {
            WriteLog -Message ("Error during Graph disconnect: {0}" -f $_) "WARNING"
        }
    }

    try {
        Remove-SmartM365TimestampedFilesOlderThan -FolderPath $OutputPath -FilePattern '*.csv' -RetentionDays 7 -RequireCurrentRunPublication -LogFile $global:LogTextFile
        RemoveOldFiles -Path $global:LogPath -Filter "*.log" -KeepCount $global:RetentionMaxLogs  -LogFile $global:LogTextFile
    } catch {
        WriteLog -Message ("Error during cleanup: {0}" -f $_) "WARNING"
    }

    $stopwatch.Stop()
    $elapsed    = $stopwatch.Elapsed
    $elapsedStr = '{0:D2}h {1:D2}m {2:D2}s' -f $elapsed.Hours, $elapsed.Minutes, $elapsed.Seconds

    $detailCompletionCount = $script:Stat_AppsProcessed
    if ($script:Stat_DetailAppsTargeted -gt 0 -and $detailCompletionCount -lt $script:Stat_DetailAppsTargeted -and -not $script:RunError) {
        $incompleteMessage = "DeviceDetail run incomplete: successfully processed $detailCompletionCount of $($script:Stat_DetailAppsTargeted) targeted apps; failed attempts remain eligible for resume. Resume state: $($script:DeviceDetailResumePath)"
        WriteLog -Message $incompleteMessage "ERROR"
        $exception = [System.Exception]::new($incompleteMessage)
        $script:RunError = [System.Management.Automation.ErrorRecord]::new($exception, 'DiscoveredAppsIncomplete', [System.Management.Automation.ErrorCategory]::OperationStopped, $null)
    } elseif ($script:Stat_DetailAppsTargeted -gt 0 -and -not $DryRun -and -not $script:DeviceDetailCompleted -and -not $script:RunError) {
        $incompleteMessage = "DeviceDetail CSV was not finalized although all targeted apps were processed. Resume state: $($script:DeviceDetailResumePath)"
        WriteLog -Message $incompleteMessage "ERROR"
        $exception = [System.Exception]::new($incompleteMessage)
        $script:RunError = [System.Management.Automation.ErrorRecord]::new($exception, 'DiscoveredAppsExportIncomplete', [System.Management.Automation.ErrorCategory]::OperationStopped, $null)
    }
    WriteLog -Message "=== Run summary ==="
    WriteLog -Message "  Total apps retrieved (all platforms) : $($script:Stat_AppsTotal)"
    WriteLog -Message "  Windows apps found                   : $($script:Stat_AppsWindows)"
    WriteLog -Message "  Apps processed successfully          : $($script:Stat_AppsProcessed)"
    WriteLog -Message "  Apps skipped (errors)                : $($script:Stat_AppsSkipped)"
    WriteLog -Message "  Apps skipped by resume               : $($script:Stat_DetailAppsSkippedByResume)"
    WriteLog -Message "  Apps served from cache               : $($script:Stat_DetailAppsFromCache)"
    WriteLog -Message "  Device detail rows exported          : $($script:Stat_DeviceDetailRows)"
    WriteLog -Message "  Device detail rows from cache        : $($script:Stat_DeviceDetailRowsFromCache)"
    WriteLog -Message "  Graph API calls                      : $($script:Stat_GraphCalls)"
    WriteLog -Message "  Throttle retries (429)               : $($script:Stat_ThrottleRetries)"
    WriteLog -Message "  Apps sent to sequential fallback     : $($script:Stat_BatchFallbackApps)"
    WriteLog -Message "  Relation source                      : $($script:RelationSourceUsed)"
    WriteLog -Message "  Elapsed time                         : $elapsedStr"
    WriteLog -Message "$TaskName completed."

    try {
        Stop-DiscoveredAppsTranscript
        $summaryStatus = if ($script:RunError) { 'Failed' } else { 'Auto' }
        Set-SmartM365CmdbSourceScope -CompleteScope ($DeviceDetailMode -eq 'All' -and $MaxApps -eq 0 -and $MaxItems -eq 0 -and $script:Stat_DetailAppsFromCache -eq 0 -and $script:Stat_AppsSkipped -eq 0 -and $script:Stat_AppsProcessed -eq $script:Stat_DetailAppsTargeted -and ($script:Stat_DetailAppsSkippedByResume -eq 0 -or $ResumeVerifiedFreshCheckpoint)) -Scope 'CMDB:apps,app_relations'
        Complete-SmartM365ExecutionContext -Status $summaryStatus -ErrorRecord $script:RunError
    } catch {
        WriteLog -Message ("Failed to write execution summary: {0}" -f $_) "WARNING"
    }
}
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
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCI1Z7xSsTvNzqN
# ilpJDg5EbQzxW+0wrmqN4xjZoWjZ+aCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIA60qKQsrdALhTfQio7J+tEtfbqp/4s9Q+urEmMrNMZZMA0GCSqG
# SIb3DQEBAQUABIIBgIri5eNEjY5SMeQCxWp3yAfxC7rsTJ4IlShvskh0t+HXZy7N
# Ob4/zzKL4aMSOQSOOfM/G2jMZpfMHbF3VUSVC1Q2SAz/azY9O3qpPUorjGRacm2+
# FdFm27+zYTr6q12xJqyBvpWGYASuW/FsuDVZVGlzaSdonIeYkUNscvu/unnjZXiZ
# Q7swJ/upjNtNNQjSRMWvKszOb3NweRCeQnOD/DsUjyQwFwWSofU75gnxzTAIVd/o
# Iu67zmapveWnFbbNbqYe6gVDbZehhnlbF4qx3zw+LD9IndFRKq+MzaaLc+XjE103
# G1IOenkQuejI/Wt/5GwJPq0gTOOpmk7LccY2WoMzyGjEL05EabIR//5GHr5HhkzC
# ZFCTF1WeifsP+r764hwCg3npb12SLnqK7JiM06jGSl7FQqe6NANetHm8tB0UAlVd
# 13nDK+PC0iXuskKiB/rdC7aguMk1LG/XCOMgif9PfNfooPcKT/Dlsn5/cxX1hJzc
# r4PrkaI4zZxYMbaHoqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjExMTYyMDMy
# NThaMC8GCSqGSIb3DQEJBDEiBCA3micPMTiT66XWsCzQO3o+nWmD5U7hAdzbO4wF
# exr+yjANBgkqhkiG9w0BAQEFAASCAgBUZJizJfFuBMeZN9jgRbIdyz9GD25FXnkj
# nbdinGNy4Njojgeg+FRjbz6nH0+MWnTF8L3zuPl3tt7HkEbDobv7BGDa7XIS8KCj
# dVdww2guSRoyOtsN1hJxXHaGKq2PDYy1cCUr1Np7Ew8tSCyBfuBQbYhmm7SkAKdK
# YxW6E8gYJSMOEBUopjj7r1mAxN0rJlh+Rpfvp6pRhfch1gjNxYzVwNlQ84Fspukz
# BDIbh8nQkcHMxtRvBNtnrwmfxOaVXidOZuPsmOgYSYaMc9Orsv483C3QzJz5Y4dg
# R4VjlZ3SObhR7fLhxConBWpBAcogDD6KIDfc0K3ZYQL7DTHISnyj7h7qXm1CZ6P1
# v1TL0uC5QJwk6OqfubncX70sY83/JJHWjaZ0KV8qGlyCypiVuOH4/vF9ShhRgqom
# 2cKL1+X79hilALEw+hteB8AyTJ1/2Y1vSu7iSdfGEfLJ5UNfDK/Xz80WAqco2f++
# 9HleZi/HVjUQ4bWJC273CycU0gai2ytMS2M/pv7+Q0i64GUWCjBtnjQZMltCadwz
# 84kEBDuZrMNN632Jo540JE3idQCCbCd6HqoTQEjIOFrDNo5LRctA/qaHc5vC8GbK
# O1v+yb8Wu7eaeDTY/sPh6EULnfZl/mo29SriJV5IZqfuV23io1QDWbNTzEb790/s
# QDB7cfHO0Q==
# SIG # End signature block
