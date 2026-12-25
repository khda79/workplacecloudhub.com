<#
.SYNOPSIS
    Inventories Exchange Online mailbox calendar permissions.

.DESCRIPTION
    Retrieves calendar folder permissions for Exchange Online user, shared, room, and equipment mailboxes.
    Primary-calendar mode uses persistent parallel Exchange Online worker sessions; full-folder mode remains sequential.
    Parallel mode logs a progress line every 1,000 mailboxes or 5 minutes with rate, ETA and per-worker counts.
    Since 2.12, the mailbox list is checked before collection: a mailbox listed twice (same ExchangeGuid) is
    processed once; distinct mailboxes that share one address are left out, logged as a warning and reported
    as one collection error row. More than 1 % of such mailboxes stops the run before collection.
    Since 2.14, a parallel primary-calendar lookup that finds nothing is retried, and NoCalendarFolder is
    reported only when Exchange returned the folder list without a calendar. Any other failure is reported
    as a collection error with its cause instead of a missing calendar.
    The script tries the canonical Calendar name, folder statistics, then common localized names.
    It exports mailbox coverage, collection status, stable permission-principal identifiers when Exchange exposes them,
    and an explicit diagnostic when a display-name-only principal collision cannot be resolved safely.

.PARAMETER Connect
    Disconnects any existing Exchange Online session before establishing the app-only connection.

.PARAMETER PrimaryOnly
    Scans only the main Calendar folder by default. Disable it to scan every Calendar folder.

.PARAMETER EmitNoPermRow
    Uses legacy "(none)" values on the mandatory coverage row when a calendar has no explicit permissions.
    When disabled, the coverage row is still exported with blank User and AccessRights values.

.PARAMETER TopMailboxes
    Limits mailbox processing to the first N mailboxes for smoke tests. Default 0 processes all mailboxes.

.VERSION
2.14
.REQUIREMENTS
    PowerShell 7+.
    Modules: SmartM365.Core; ExchangeOnlineManagement.
    Minimum permissions: Exchange.ManageAsApp plus Exchange Online app-only RBAC allowing mailbox and calendar-folder permission reads; Global Reader is the default read-only service-principal role.
    Conditional: Sites.Selected write is required only when SharePoint upload is enabled; Mail.Send is required only when Graph mail is enabled.

.NOTES
    Version : 2.14
    Author: https://github.com/khda79/workplacecloudhub.com
    Environment : Exchange Online
#>

[CmdletBinding()]
param(
    [string]$Tenant = 'test',
    [switch]$Connect,
    [switch]$PrimaryOnly = $true,
    [switch]$EmitNoPermRow = $true,
    [int]$TopMailboxes = 0,
    [ValidateRange(1,20)][int]$ParallelThrottle = 4,
    [ValidateRange(1,10)][int]$PermissionWorkerConnectRetries = 3,
    [string]$OutputPath,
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
Initialize-SmartM365TenantContext -Tenant $Tenant -StartPath $PSScriptRoot | Out-Null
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
$Thumb = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'Thumb' -DefaultValue '0000000000000000000000000000000000000000'
$OrgDomain = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'OrgDomain' -DefaultValue 'contoso.onmicrosoft.com'
function Join-ModulePath {
    param([Parameter(Mandatory)][string]$FileName)
    $searchRoot = $PSScriptRoot
    while ($searchRoot) {
        $candidate = Join-Path -Path (Join-Path -Path (Join-Path -Path $searchRoot -ChildPath 'Modules') -ChildPath 'SmartM365.Core') -ChildPath $FileName
        if (Test-Path -LiteralPath $candidate) { return $candidate }
        $parent = Split-Path -Path $searchRoot -Parent
        if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $searchRoot) { break }
        $searchRoot = $parent
    }
    throw "SmartM365.Core module file not found: $FileName"
}

$ScriptVersion = '2.14'
$OutputPath = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'ExoCalendarPermissionsCsvLogFolderPath' -DefaultValue $OutputPath
$TaskName = "$([System.IO.Path]::GetFileNameWithoutExtension($PSCommandPath)) v$ScriptVersion ..."

try {
    Write-Host 'Loading module SmartM365.Core.psd1...' -ForegroundColor Cyan
    Import-Module -Name (Join-ModulePath 'SmartM365.Core.psd1') -MinimumVersion '1.0.121' -ErrorAction Stop
    $InitializeOutputPath = InitializeScriptEnvironment -OutputPath $OutputPath -LogFileName $(($MyInvocation.MyCommand.Name) -replace '\.ps1$','')
    . (Join-ModulePath 'SmartM365-SharePointUploadPolicy.ps1')
    Initialize-SmartM365CollectorUploadContext -LocalConfig $ScriptLocalConfig -GlobalConfig $global:SmartM365GlobalConfig -DataAllRoot $InitializeOutputPath -DataLastRoot (Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LatestCsvFolderPath' -DefaultValue '') -LogAllRoot $global:LogPath -ExternalActionsAllowed $true
    Start-SmartM365SourceReceipt -ScriptPath $PSCommandPath -SourceRootPath (Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LatestCsvFolderPath' -DefaultValue '') -ScopeParameters @{PrimaryOnly=$PrimaryOnly;EmitNoPermRow=$EmitNoPermRow;TopMailboxes=$TopMailboxes}
    Start-SmartM365RunTranscript -Path $global:logTranscriptFile -Append
    $logTextFile = Join-Path $logPath "$(($MyInvocation.MyCommand.Name) -replace '\.ps1$','')-EXO-$(Get-Date -Format 'yyyy-MM-dd_HH-mm-ss').log"
    WriteLog -Message "Script Environment initialized at $InitializeOutputPath"
    $OutputPath = $InitializeOutputPath
    WriteLog -Message "Starting $TaskName..."
}
catch {
    Write-Host "Initialization failed: $_" -ForegroundColor Red
    $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(1); exit $smartM365RunGuard.ExitCode
}
Write-Host "Detecting Exchange environment..." -ForegroundColor Cyan

# Helper: detect if a command is available
function Test-HasCommand {
    param([Parameter(Mandatory)][string]$Name)
    return [bool](Get-Command -Name $Name -ErrorAction SilentlyContinue)
}

# Helper: silently run a scriptblock (suppresses Information/Verbose/Progress noise from EXO cmdlets)
function Invoke-Quiet {
    param([Parameter(Mandatory)][scriptblock]$Script)
    $oldInfo     = $InformationPreference
    $oldVerbose  = $VerbosePreference
    $oldProgress = $ProgressPreference
    try {
        $InformationPreference = 'SilentlyContinue'
        $VerbosePreference     = 'SilentlyContinue'
        $ProgressPreference    = 'SilentlyContinue'
        & $Script
    }
    finally {
        $InformationPreference = $oldInfo
        $VerbosePreference     = $oldVerbose
        $ProgressPreference    = $oldProgress
    }
}

function Ensure-ExchangeOnlineModule {
    $m = Get-Module -ListAvailable -Name "ExchangeOnlineManagement" | Sort-Object Version -Descending | Select-Object -First 1
    if (-not $m) {
        throw "Required module 'ExchangeOnlineManagement' is not installed. Install it with: Install-Module ExchangeOnlineManagement"
    }
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
}
try {
    Ensure-ExchangeOnlineModule
    if ($Connect) {
        Write-Host 'Connect switch specified: existing Exchange Online session will be disconnected and reconnected...' -ForegroundColor Cyan
    }
    Disconnect-SmartM365CloudSession -ExchangeOnline $true -Graph $false -VerboseDisconnect:$true
    WriteLog -Message 'Connecting to Exchange Online with app-only certificate authentication.' 'INFO'
    Connect-ExchangeOnline -AppId $AppId -CertificateThumbprint $Thumb -Organization $OrgDomain -ShowBanner:$false -ErrorAction Stop | Out-Null; Set-SmartM365InventoryConnectionOwnership -Connection Exchange -Owned $true
    WriteLog -Message 'Connected to Exchange Online.'
}
catch {
    WriteLog -Message ("Failed to connect to Exchange Online: {0}" -f $_.Exception.Message) 'ERROR'
    Stop-SmartM365RunTranscript | Out-Null
    try { if ($global:logTranscriptFile) { Update-SmartM365TimestampedTranscript -Path $global:logTranscriptFile } } catch {}
    Complete-SmartM365ExecutionContext -Status Auto
    $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(1); exit $smartM365RunGuard.ExitCode
}

Invoke-SmartM365Preflight -ScriptName $TaskName -OutputPaths @($OutputPath) -ExchangeOnlineProbeCommands @('Get-Mailbox') | Out-Null
$results = [System.Collections.Generic.List[object]]::new()
$errorDetails = [System.Collections.Generic.List[object]]::new()
$processed = 0

try {
    $recipientTypes = @('UserMailbox','SharedMailbox','RoomMailbox','EquipmentMailbox')
    if (Test-HasCommand -Name 'Get-EXOMailbox') {
        $mailboxes = Invoke-Quiet {
            Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails $recipientTypes -ErrorAction Stop
        } | Select-Object DisplayName, PrimarySmtpAddress, UserPrincipalName, Identity, ExchangeGuid
    }
    else {
        $mailboxes = Invoke-Quiet {
            Get-Mailbox -ResultSize Unlimited -RecipientTypeDetails $recipientTypes -ErrorAction Stop
        } | Select-Object DisplayName, PrimarySmtpAddress, UserPrincipalName, Identity, ExchangeGuid
    }
}
catch {
    WriteLog -Message "Mailbox enumeration failed : $($_.Exception.Message)" 'ERROR'
    Stop-SmartM365RunTranscript | Out-Null
    try { if ($global:logTranscriptFile) { Update-SmartM365TimestampedTranscript -Path $global:logTranscriptFile } } catch {}
    Complete-SmartM365ExecutionContext -Status Auto
    $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(1); exit $smartM365RunGuard.ExitCode
}

$total = $mailboxes.Count
WriteLog -Message "Total mailboxes found: $total"
if ($TopMailboxes -gt 0 -and $total -gt $TopMailboxes) {
    WriteLog -Message ("TopMailboxes enabled: processing first {0} of {1} mailboxes." -f $TopMailboxes, $total) 'WARNING'
    $mailboxes = @($mailboxes | Select-Object -First $TopMailboxes)
    $total = $mailboxes.Count
}
if ($total -eq 0) {
    WriteLog -Message 'No mailboxes found. Stopping.'
    Stop-SmartM365RunTranscript | Out-Null
    try { if ($global:logTranscriptFile) { Update-SmartM365TimestampedTranscript -Path $global:logTranscriptFile } } catch {}
    Complete-SmartM365ExecutionContext -Status Auto
    $smartM365RunGuard.ReachedTerminal=$true; $smartM365RunGuard.ExplicitExit=$true; $smartM365RunGuard.ExitCode=(0); exit $smartM365RunGuard.ExitCode
}

function Get-CalendarFoldersSafe {
    param(
        [Parameter(Mandatory = $true)]$Mbx,
        [Parameter(Mandatory = $true)][bool]$PrimaryOnly
    )
    $id = $Mbx.ExchangeGuid
    if (-not $id -or $id -eq [guid]::Empty) { $id = $Mbx.UserPrincipalName }
    if (-not $id) { $id = $Mbx.PrimarySmtpAddress }
    $folders = Invoke-Quiet {
        if (Test-HasCommand -Name 'Get-EXOMailboxFolderStatistics') {
            Get-EXOMailboxFolderStatistics -Identity $id -FolderScope Calendar -ErrorAction Stop
        }
        else {
            Get-MailboxFolderStatistics -Identity $id -FolderScope Calendar -ErrorAction Stop
        }
    }
    if (-not $folders) { return @() }
    if (-not $PrimaryOnly) { return $folders | Where-Object { $_.FolderType -eq 'Calendar' } }
    $rootCalendars = $folders | Where-Object { $_.FolderType -eq 'Calendar' -and $_.FolderPath -match '^/[^/]+$' }
    if ($rootCalendars) { return ,($rootCalendars | Sort-Object ItemsInFolder -Descending | Select-Object -First 1) }
    $anyCalendar = $folders | Where-Object { $_.FolderType -eq 'Calendar' } | Select-Object -First 1
    if ($anyCalendar) { return ,$anyCalendar }
    return @()
}
function Get-CalendarPermissionPropertyValue {
    [CmdletBinding()]
    param(
        [AllowNull()][object]$InputObject,
        [Parameter(Mandatory)][string[]]$PropertyPaths
    )

    foreach ($propertyPath in $PropertyPaths) {
        $current = $InputObject
        foreach ($segment in ($propertyPath -split '\.')) {
            if ($null -eq $current) { break }
            $property = $current.PSObject.Properties[$segment]
            if ($null -eq $property) {
                $current = $null
                break
            }
            $current = $property.Value
        }
        if ($null -ne $current -and -not [string]::IsNullOrWhiteSpace([string]$current)) {
            return ([string]$current).Trim()
        }
    }
    return ''
}

function ConvertTo-CalendarPermissionKeyComponent {
    [CmdletBinding()]
    param([AllowNull()][object]$Value)

    $normalized = ([string]$Value).Trim().ToLowerInvariant()
    return [uri]::EscapeDataString($normalized)
}

function New-CalendarPermissionRow {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Mailbox,
        [Parameter(Mandatory)][string]$UPN,
        [Parameter(Mandatory)][string]$CalendarFolder,
        [Parameter(Mandatory)][object]$Permission
    )

    $principal = $Permission.User
    $principalDisplay = ([string]$principal).Trim()
    $principalId = Get-CalendarPermissionPropertyValue -InputObject $principal -PropertyPaths @(
        'ADRecipient.ExternalDirectoryObjectId','ExternalDirectoryObjectId','ADRecipient.Guid','Guid',
        'ADRecipient.Sid','Sid','SID'
    )
    $principalSmtp = Get-CalendarPermissionPropertyValue -InputObject $principal -PropertyPaths @(
        'ADRecipient.PrimarySmtpAddress','PrimarySmtpAddress','ADRecipient.WindowsEmailAddress',
        'WindowsEmailAddress'
    )
    $principalType = Get-CalendarPermissionPropertyValue -InputObject $principal -PropertyPaths @(
        'ADRecipient.RecipientTypeDetails','RecipientTypeDetails','ADRecipient.RecipientType',
        'RecipientType','UserType','Type'
    )
    $principalKeySource = 'DisplayNameFallback'
    $principalKeyValue = $principalDisplay
    if (-not [string]::IsNullOrWhiteSpace($principalId)) {
        $principalKeySource = 'StableId'
        $principalKeyValue = $principalId
    }
    elseif (-not [string]::IsNullOrWhiteSpace($principalSmtp)) {
        $principalKeySource = 'SmtpAddress'
        $principalKeyValue = $principalSmtp
    }

    $accessRights = @(
        $Permission.AccessRights |
            ForEach-Object { ([string]$_).Trim() } |
            Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
            Sort-Object -Unique
    ) -join ','
    $permissionKey = @(
        (ConvertTo-CalendarPermissionKeyComponent $Mailbox),
        (ConvertTo-CalendarPermissionKeyComponent $CalendarFolder),
        (ConvertTo-CalendarPermissionKeyComponent ("{0}:{1}" -f $principalKeySource, $principalKeyValue)),
        (ConvertTo-CalendarPermissionKeyComponent $accessRights)
    ) -join '|'

    return [pscustomobject]@{
        Mailbox                       = $Mailbox
        UPN                           = $UPN
        CalendarFolder                = $CalendarFolder
        User                          = $principalDisplay
        AccessRights                  = $accessRights
        PermissionPrincipalId         = $principalId
        PermissionPrincipalType       = $principalType
        PermissionPrincipalSmtpAddress = $principalSmtp
        PermissionKeySource           = $principalKeySource
        PermissionKey                 = $permissionKey
        CollectionStatus              = 'Collected'
        CollectionMessage             = ''
    }
}

function New-CalendarStatusRow {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Mailbox,
        [Parameter(Mandatory)][string]$UPN,
        [AllowEmptyString()][string]$CalendarFolder = '',
        [Parameter(Mandatory)][ValidateSet('NoExplicitPermissions','NoCalendarFolder')][string]$Status,
        [AllowEmptyString()][string]$Message = '',
        [bool]$UseLegacyNoPermissionPlaceholder = $true
    )

    $userValue = ''
    $accessRightsValue = ''
    if ($Status -eq 'NoExplicitPermissions' -and $UseLegacyNoPermissionPlaceholder) {
        $userValue = '(none)'
        $accessRightsValue = '(none)'
    }
    $permissionKey = @(
        (ConvertTo-CalendarPermissionKeyComponent $Mailbox),
        (ConvertTo-CalendarPermissionKeyComponent $CalendarFolder),
        (ConvertTo-CalendarPermissionKeyComponent $Status)
    ) -join '|'

    return [pscustomobject]@{
        Mailbox                        = $Mailbox
        UPN                            = $UPN
        CalendarFolder                 = $CalendarFolder
        User                           = $userValue
        AccessRights                   = $accessRightsValue
        PermissionPrincipalId          = ''
        PermissionPrincipalType        = ''
        PermissionPrincipalSmtpAddress = ''
        PermissionKeySource            = 'SystemStatus'
        PermissionKey                  = $permissionKey
        CollectionStatus               = $Status
        CollectionMessage              = $Message
    }
}

function Add-CalendarErrorDetail {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Mailbox,
        [AllowEmptyString()][string]$UPN = '',
        [AllowEmptyString()][string]$CalendarFolder = '',
        [Parameter(Mandatory)][string]$Message
    )

    [void]$errorDetails.Add([pscustomobject]@{
        Mailbox         = $Mailbox
        UPN             = $UPN
        CalendarFolder  = $CalendarFolder
        CollectionStatus = 'CollectionError'
        Message         = $Message
    })
}

function Get-MailboxCoverageKey {
    [CmdletBinding()]
    param(
        [AllowEmptyString()][string]$Mailbox = '',
        [AllowEmptyString()][string]$UPN = ''
    )

    $value = if (-not [string]::IsNullOrWhiteSpace($Mailbox)) { $Mailbox } else { $UPN }
    return $value.Trim().ToLowerInvariant()
}

function Resolve-CalendarMailboxAddressConflicts {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Mailboxes,
        [ValidateRange(0,100)][double]$MaxConflictPercent = 1
    )

    # Checked before the hours-long collection, not only at publication. The same mailbox listed twice
    # (same ExchangeGuid) is kept once. Distinct mailboxes sharing one address cannot be queried by that
    # address: they are left out and reported once as a collection error under that address.
    $kept = [System.Collections.Generic.List[object]]::new()
    $conflicts = [System.Collections.Generic.List[object]]::new()
    $repeatCount = 0
    $groups = [ordered]@{}
    foreach ($mailbox in $Mailboxes) {
        $key = Get-MailboxCoverageKey -Mailbox ([string]$mailbox.PrimarySmtpAddress) -UPN ([string]$mailbox.UserPrincipalName)
        if ([string]::IsNullOrWhiteSpace($key)) { $kept.Add($mailbox); continue }
        if (-not $groups.Contains($key)) { $groups[$key] = [System.Collections.Generic.List[object]]::new() }
        $groups[$key].Add($mailbox)
    }
    foreach ($key in $groups.Keys) {
        $group = $groups[$key]
        if ($group.Count -eq 1) { $kept.Add($group[0]); continue }
        $guids = @($group | ForEach-Object { ([string]$_.ExchangeGuid).Trim().ToLowerInvariant() })
        $distinctGuids = @($guids | Sort-Object -Unique)
        if ($distinctGuids.Count -eq 1 -and $distinctGuids[0] -and $distinctGuids[0] -ne [guid]::Empty.ToString()) {
            $kept.Add($group[0])
            $repeatCount += $group.Count - 1
            continue
        }
        $conflicts.Add([pscustomobject]@{
            CoverageKey       = $key
            UserPrincipalName = [string]$group[0].UserPrincipalName
            MailboxCount      = $group.Count
            ExchangeGuids     = ($guids -join ', ')
        })
    }
    $excluded = @($conflicts | ForEach-Object { $_.MailboxCount } | Measure-Object -Sum).Sum
    if ($excluded * 100 -gt $Mailboxes.Count * $MaxConflictPercent) {
        throw ("Mailbox enumeration has {0} address(es) shared by distinct mailboxes ({1} of {2} mailboxes), above the {3} % limit. Collection not started." -f $conflicts.Count, $excluded, $Mailboxes.Count, $MaxConflictPercent)
    }
    return [pscustomobject]@{
        Mailboxes       = $kept.ToArray()
        Conflicts       = $conflicts.ToArray()
        RepeatedEntries = $repeatCount
    }
}

function Try-GetFolderPermission {
    param(
        [Parameter(Mandatory)][string[]]$MailboxIds,   # e.g. @($upn, $primarySMTP, $mbx.Identity)
        [Parameter(Mandatory)][string[]]$FolderNames,  # e.g. @('Calendar','Calendrier', $fromStats)
        [Parameter(Mandatory)][string]$PrimarySmtpForLog,
        [Parameter(Mandatory)][string]$UpnForLog
    )
    foreach ($mbId in $MailboxIds) {
        foreach ($fname in $FolderNames) {
            $identity = ("{0}:\{1}" -f $mbId, $fname)
            try {
                $perms = Invoke-Quiet {
                    Get-MailboxFolderPermission -Identity $identity -ErrorAction Stop
                } |
                    Where-Object { [string]$_.User -notin @('Default','Anonymous') } |
                    ForEach-Object {
                        New-CalendarPermissionRow -Mailbox $PrimarySmtpForLog -UPN $UpnForLog -CalendarFolder $fname -Permission $_
                    }
                return [pscustomobject]@{
                    Ok          = $true
                    Permissions = @($perms)
                    Identity    = $identity
                }
            } catch {
                # Try next combination
            }
        }
    }
    return [pscustomobject]@{
        Ok          = $false
        Permissions = @()
        Identity    = $null
    }
}

# Helper: always represent a calendar with no explicit permissions. EmitNoPermRow only controls legacy placeholders.
function Add-NoPermissionRow {
    param(
        [Parameter(Mandatory)][string]$Mailbox,
        [Parameter(Mandatory)][string]$UPN,
        [Parameter(Mandatory)][string]$CalendarFolder
    )
    return New-CalendarStatusRow -Mailbox $Mailbox -UPN $UPN -CalendarFolder $CalendarFolder `
        -Status 'NoExplicitPermissions' -Message 'Calendar folder exists but has no explicit permissions.' `
        -UseLegacyNoPermissionPlaceholder ([bool]$EmitNoPermRow)
}

function Add-CalendarResultRows {
    [CmdletBinding()]
    param([AllowNull()][object[]]$Rows)

    foreach ($row in @($Rows)) {
        if ($null -ne $row) { [void]$results.Add($row) }
    }
}

function Resolve-CalendarPermissionExportRows {
    [CmdletBinding()]
    param([AllowNull()][object[]]$Rows)

    $fallbackCollisionCounts = @{}
    foreach ($row in @($Rows | Where-Object { $_.CollectionStatus -eq 'Collected' -and $_.PermissionKeySource -eq 'DisplayNameFallback' })) {
        $collisionKey = @(
            (ConvertTo-CalendarPermissionKeyComponent $row.Mailbox),
            (ConvertTo-CalendarPermissionKeyComponent $row.CalendarFolder),
            (ConvertTo-CalendarPermissionKeyComponent $row.User)
        ) -join '|'
        if (-not $fallbackCollisionCounts.ContainsKey($collisionKey)) { $fallbackCollisionCounts[$collisionKey] = 0 }
        $fallbackCollisionCounts[$collisionKey] = [int]$fallbackCollisionCounts[$collisionKey] + 1
    }

    $stableKeysSeen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    $resolvedRows = [System.Collections.Generic.List[object]]::new()
    $diagnosticRows = [System.Collections.Generic.List[object]]::new()
    $deduplicatedStableRowCount = 0

    foreach ($row in @($Rows)) {
        $resolved = [pscustomobject]@{
            Mailbox                        = [string]$row.Mailbox
            UPN                            = [string]$row.UPN
            CalendarFolder                 = [string]$row.CalendarFolder
            User                           = [string]$row.User
            AccessRights                   = [string]$row.AccessRights
            PermissionPrincipalId          = [string]$row.PermissionPrincipalId
            PermissionPrincipalType        = [string]$row.PermissionPrincipalType
            PermissionPrincipalSmtpAddress = [string]$row.PermissionPrincipalSmtpAddress
            PermissionKeySource            = [string]$row.PermissionKeySource
            PermissionKey                  = [string]$row.PermissionKey
            CollectionStatus               = [string]$row.CollectionStatus
            CollectionMessage              = [string]$row.CollectionMessage
        }

        if ($resolved.CollectionStatus -eq 'Collected' -and $resolved.PermissionKeySource -in @('StableId','SmtpAddress')) {
            if (-not $stableKeysSeen.Add($resolved.PermissionKey)) {
                $deduplicatedStableRowCount++
                continue
            }
        }

        $fallbackCollisionKey = @(
            (ConvertTo-CalendarPermissionKeyComponent $resolved.Mailbox),
            (ConvertTo-CalendarPermissionKeyComponent $resolved.CalendarFolder),
            (ConvertTo-CalendarPermissionKeyComponent $resolved.User)
        ) -join '|'
        if ($resolved.CollectionStatus -eq 'Collected' -and
            $resolved.PermissionKeySource -eq 'DisplayNameFallback' -and
            $fallbackCollisionCounts.ContainsKey($fallbackCollisionKey) -and
            [int]$fallbackCollisionCounts[$fallbackCollisionKey] -gt 1) {
            $duplicateCount = [int]$fallbackCollisionCounts[$fallbackCollisionKey]
            $resolved.CollectionStatus = 'AmbiguousPrincipalCollision'
            $resolved.CollectionMessage = 'Multiple permission rows share only a display-name fallback key; rows were preserved because distinct principals cannot be excluded.'
            [void]$diagnosticRows.Add([pscustomobject]@{
                Mailbox                        = $resolved.Mailbox
                UPN                            = $resolved.UPN
                CalendarFolder                 = $resolved.CalendarFolder
                User                           = $resolved.User
                AccessRights                   = $resolved.AccessRights
                PermissionPrincipalId          = $resolved.PermissionPrincipalId
                PermissionPrincipalType        = $resolved.PermissionPrincipalType
                PermissionPrincipalSmtpAddress = $resolved.PermissionPrincipalSmtpAddress
                PermissionKeySource            = $resolved.PermissionKeySource
                PermissionKey                  = $resolved.PermissionKey
                DuplicateCount                 = $duplicateCount
                Reason                         = $resolved.CollectionMessage
            })
        }
        [void]$resolvedRows.Add($resolved)
    }

    return [pscustomobject]@{
        Rows                         = $resolvedRows.ToArray()
        Diagnostics                  = $diagnosticRows.ToArray()
        DeduplicatedStableRowCount   = $deduplicatedStableRowCount
        AmbiguousPermissionRowCount  = $diagnosticRows.Count
        AmbiguousPermissionKeyCount  = @($fallbackCollisionCounts.GetEnumerator() | Where-Object { $_.Value -gt 1 }).Count
    }
}

function Assert-CalendarPermissionCoverage {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object[]]$Mailboxes,
        [AllowNull()][object[]]$ExportRows,
        [AllowNull()][object[]]$ErrorRows,
        [Parameter(Mandatory)][int]$ProcessedCount,
        # Addresses shared by distinct mailboxes: not processed, but each must be represented by an error row.
        [AllowNull()][string[]]$ConflictMailboxKeys
    )

    if ($ProcessedCount -ne $Mailboxes.Count) {
        throw ("Calendar permissions coverage check failed before publication: processed={0}, enumerated={1}." -f $ProcessedCount, $Mailboxes.Count)
    }
    $expectedMailboxKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($conflictKey in @($ConflictMailboxKeys | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
        if (-not $expectedMailboxKeys.Add($conflictKey.Trim().ToLowerInvariant())) {
            throw ("Calendar permissions conflict list contains a duplicate address: {0}" -f $conflictKey)
        }
    }
    foreach ($mailbox in $Mailboxes) {
        $coverageKey = Get-MailboxCoverageKey -Mailbox ([string]$mailbox.PrimarySmtpAddress) -UPN ([string]$mailbox.UserPrincipalName)
        if ([string]::IsNullOrWhiteSpace($coverageKey)) {
            throw 'Calendar permissions mailbox enumeration contains a mailbox without PrimarySmtpAddress or UPN.'
        }
        if (-not $expectedMailboxKeys.Add($coverageKey)) {
            throw ("Calendar permissions mailbox enumeration contains a duplicate coverage key: {0}" -f $coverageKey)
        }
    }
    $representedMailboxKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($row in @($ExportRows)) {
        $coverageKey = Get-MailboxCoverageKey -Mailbox ([string]$row.Mailbox) -UPN ([string]$row.UPN)
        if (-not [string]::IsNullOrWhiteSpace($coverageKey)) { [void]$representedMailboxKeys.Add($coverageKey) }
    }
    foreach ($errorRow in @($ErrorRows)) {
        $coverageKey = Get-MailboxCoverageKey -Mailbox ([string]$errorRow.Mailbox) -UPN ([string]$errorRow.UPN)
        if (-not [string]::IsNullOrWhiteSpace($coverageKey)) { [void]$representedMailboxKeys.Add($coverageKey) }
    }
    $missingMailboxKeys = @($expectedMailboxKeys | Where-Object { -not $representedMailboxKeys.Contains($_) })
    $unexpectedMailboxKeys = @($representedMailboxKeys | Where-Object { -not $expectedMailboxKeys.Contains($_) })
    if ($missingMailboxKeys.Count -gt 0 -or $unexpectedMailboxKeys.Count -gt 0) {
        throw ("Calendar permissions coverage check refused publication: missing={0} [{1}]; unexpected={2} [{3}]." -f `
            $missingMailboxKeys.Count, ($missingMailboxKeys -join ', '), $unexpectedMailboxKeys.Count, ($unexpectedMailboxKeys -join ', '))
    }
    return [pscustomobject]@{
        ExpectedCount    = $expectedMailboxKeys.Count
        RepresentedCount = $representedMailboxKeys.Count
    }
}

function Export-CalendarPermissionRows {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object[]]$Rows,
        [Parameter(Mandatory)][string]$OutputPath,
        [Parameter(Mandatory)][string]$GlobalPath
    )

    $requiredColumns = @(
        'Mailbox','UPN','CalendarFolder','User','AccessRights',
        'PermissionPrincipalId','PermissionPrincipalType','PermissionPrincipalSmtpAddress',
        'PermissionKeySource','PermissionKey','CollectionStatus','CollectionMessage'
    )
    foreach ($row in $Rows) {
        $missingColumns = @($requiredColumns | Where-Object { -not $row.PSObject.Properties[$_] })
        if ($missingColumns.Count -gt 0) {
            throw ("Calendar permissions export schema is incomplete. Missing column(s): {0}" -f ($missingColumns -join ', '))
        }
        if ([string]::IsNullOrWhiteSpace([string]$row.Mailbox)) {
            throw 'Calendar permissions export contains a row without a mailbox identity.'
        }
        if ([string]::IsNullOrWhiteSpace([string]$row.PermissionKey) -or [string]::IsNullOrWhiteSpace([string]$row.CollectionStatus)) {
            throw ("Calendar permissions export contains a row without PermissionKey or CollectionStatus for mailbox '{0}'." -f $row.Mailbox)
        }
        if ($row.CollectionStatus -notin @('Collected','AmbiguousPrincipalCollision','NoExplicitPermissions','NoCalendarFolder')) {
            throw ("Calendar permissions export contains unsupported CollectionStatus '{0}' for mailbox '{1}'." -f $row.CollectionStatus, $row.Mailbox)
        }
        if ($row.CollectionStatus -in @('Collected','AmbiguousPrincipalCollision') -and
            ([string]::IsNullOrWhiteSpace([string]$row.CalendarFolder) -or
             [string]::IsNullOrWhiteSpace([string]$row.User) -or
             [string]::IsNullOrWhiteSpace([string]$row.AccessRights))) {
            throw ("Collected calendar permission row is incomplete for mailbox '{0}', folder '{1}'." -f $row.Mailbox, $row.CalendarFolder)
        }
        if ($row.PermissionKeySource -eq 'StableId' -and [string]::IsNullOrWhiteSpace([string]$row.PermissionPrincipalId)) {
            throw ("Calendar permission row claims a stable principal ID but none is present for mailbox '{0}'." -f $row.Mailbox)
        }
        if ($row.PermissionKeySource -eq 'SmtpAddress' -and [string]::IsNullOrWhiteSpace([string]$row.PermissionPrincipalSmtpAddress)) {
            throw ("Calendar permission row claims a principal SMTP address but none is present for mailbox '{0}'." -f $row.Mailbox)
        }
        if ($row.CollectionStatus -eq 'NoExplicitPermissions' -and [string]::IsNullOrWhiteSpace([string]$row.CalendarFolder)) {
            throw ("NoExplicitPermissions row has no calendar folder for mailbox '{0}'." -f $row.Mailbox)
        }
        if ($row.CollectionStatus -eq 'NoCalendarFolder' -and [string]::IsNullOrWhiteSpace([string]$row.CollectionMessage)) {
            throw ("NoCalendarFolder row has no diagnostic message for mailbox '{0}'." -f $row.Mailbox)
        }
    }

    $baseFileName = 'Exchange_EXO_MailboxCalendarPermissions_AllDomains'
    $savedRule = $global:SmartM365CsvValidationRules[$baseFileName]
    $exportRule = $savedRule.Clone()
    # User and AccessRights are required columns, but their values depend on CollectionStatus.
    $exportRule.RequiredColumns = @($savedRule.RequiredColumns) + @('User','AccessRights')
    $exportRule.CriticalFields = @($savedRule.CriticalFields | Where-Object { $_ -notin @('User','AccessRights') })
    try {
        $global:SmartM365CsvValidationRules[$baseFileName] = $exportRule
        ExportAndCopyCsv -BaseFileName $baseFileName -OutputPath $OutputPath -GlobalPath $GlobalPath `
            -Data $Rows -Encoding UTF8 -NoTypeInformation -NoMaxItemsRowLimit
    }
    finally {
        $global:SmartM365CsvValidationRules[$baseFileName] = $savedRule
    }
}

function Remove-CalendarLatestCsvIfPresent {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$BaseFileName,
        [Parameter(Mandatory)][string]$LocalOutputPath,
        [AllowEmptyString()][string]$LatestOutputPath = ''
    )

    $runBaseFileName = Add-SmartM365MaxItemsSuffixToBaseName -BaseFileName $BaseFileName
    $latestPaths = @(
        Join-Path -Path $LocalOutputPath -ChildPath "$runBaseFileName.csv"
        if (-not [string]::IsNullOrWhiteSpace($LatestOutputPath)) {
            Join-Path -Path $LatestOutputPath -ChildPath "$runBaseFileName.csv"
        }
    ) | Select-Object -Unique
    foreach ($latestPath in $latestPaths) {
        if (Test-Path -LiteralPath $latestPath -PathType Leaf) {
            try {
                Remove-Item -LiteralPath $latestPath -Force -ErrorAction Stop
                WriteLog -Message "Removed stale CSV because the current run produced no matching rows: $latestPath" 'INFO'
            }
            catch {
                WriteLog -Message "Unable to remove stale CSV '$latestPath': $($_.Exception.Message)" 'WARNING'
            }
        }
    }
    $sharePointPath = if (-not [string]::IsNullOrWhiteSpace($LatestOutputPath)) {
        Join-Path -Path $LatestOutputPath -ChildPath "$runBaseFileName.csv"
    }
    else {
        Join-Path -Path $LocalOutputPath -ChildPath "$runBaseFileName.csv"
    }
    Remove-SmartM365SharePointFile -LocalFilePath $sharePointPath | Out-Null
}

function New-CalendarProgressTracker {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][int]$Total,
        [int]$EveryMailboxes = 1000,
        [int]$EveryMinutes = 5,
        [int[]]$WorkerTotals = @(),
        [switch]$TrackWarnings
    )

    return @{
        Total               = $Total
        EveryMailboxes      = [math]::Max(1, $EveryMailboxes)
        EveryMinutes        = [math]::Max(1, $EveryMinutes)
        Processed           = 0
        Errors              = 0
        Warnings            = $(if ($TrackWarnings) { 0 } else { $null })
        Rows                = 0
        WorkerTotals        = [int[]]@($WorkerTotals)
        WorkerProcessed     = (New-Object 'int[]' @($WorkerTotals).Count)
        Stopwatch           = [System.Diagnostics.Stopwatch]::StartNew()
        LastLoggedProcessed = 0
        LastLoggedSeconds   = 0.0
    }
}

function Get-CalendarProgressLine {
    # Returns a log line when a mailbox-count step is crossed, when EveryMinutes elapsed since the
    # previous line with new work, or on the last mailbox; otherwise $null. No progress, no line:
    # a collection that stops advancing must still trip the orchestrator stalled-job alert.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Tracker,
        [double]$ElapsedSeconds = -1,
        [datetime]$Now = [datetime]::MinValue
    )

    $elapsed = if ($ElapsedSeconds -ge 0) { $ElapsedSeconds } else { $Tracker.Stopwatch.Elapsed.TotalSeconds }
    $processedCount = [int]$Tracker.Processed
    $lastProcessed = [int]$Tracker.LastLoggedProcessed
    if ($processedCount -le $lastProcessed) { return $null }
    $total = [int]$Tracker.Total
    $step = [int]$Tracker.EveryMailboxes
    $countDue = [math]::Floor($processedCount / $step) -gt [math]::Floor($lastProcessed / $step)
    $timeDue = ($elapsed - [double]$Tracker.LastLoggedSeconds) -ge (60.0 * [int]$Tracker.EveryMinutes)
    if (-not $countDue -and -not $timeDue -and $processedCount -lt $total) { return $null }

    $Tracker.LastLoggedProcessed = $processedCount
    $Tracker.LastLoggedSeconds = $elapsed
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    $percent = if ($total -gt 0) { 100.0 * $processedCount / $total } else { 100.0 }
    $rate = if ($elapsed -gt 0) { $processedCount / $elapsed } else { 0.0 }
    $remaining = [math]::Max(0, $total - $processedCount)
    $etaText = 'n/a'
    if ($remaining -eq 0) { $etaText = 'done' }
    elseif ($rate -gt 0) {
        $remainingSeconds = $remaining / $rate
        $clock = if ($Now -ne [datetime]::MinValue) { $Now } else { Get-Date }
        $etaText = [string]::Format($culture, '~{0:F0} min ({1:HH:mm})', ($remainingSeconds / 60.0), $clock.AddSeconds($remainingSeconds))
    }
    $warningText = if ($null -ne $Tracker.Warnings) { [string]::Format($culture, ' warnings={0};', [int]$Tracker.Warnings) } else { '' }
    $line = [string]::Format($culture, 'Calendar permissions progress: {0}/{1} mailboxes ({2:F1}%); errors={3};{4} rows={5}; rate={6:F2} mailbox/s; elapsed={7:F1} min; ETA {8}',
        $processedCount, $total, $percent, [int]$Tracker.Errors, $warningText, [int]$Tracker.Rows, $rate, ($elapsed / 60.0), $etaText)
    $workerTotals = @($Tracker.WorkerTotals)
    if ($workerTotals.Count -gt 0) {
        $workerParts = for ($workerIndex = 0; $workerIndex -lt $workerTotals.Count; $workerIndex++) {
            '{0}/{1}' -f $Tracker.WorkerProcessed[$workerIndex], $workerTotals[$workerIndex]
        }
        $line += '; workers ' + ($workerParts -join ' ')
    }
    return $line + '.'
}

$mailboxResolution = Resolve-CalendarMailboxAddressConflicts -Mailboxes @($mailboxes)
$mailboxes = @($mailboxResolution.Mailboxes)
$mailboxAddressConflicts = @($mailboxResolution.Conflicts)
$total = $mailboxes.Count
if ($mailboxResolution.RepeatedEntries -gt 0) {
    WriteLog -Message ("Mailbox enumeration returned {0} repeated entr(ies) of the same mailbox (same ExchangeGuid); each mailbox is processed once." -f $mailboxResolution.RepeatedEntries) 'WARNING'
}
foreach ($conflict in $mailboxAddressConflicts) {
    WriteLog -Message ("{0} distinct mailboxes share the address {1} (ExchangeGuid: {2}). Their calendar permissions cannot be attributed by address; they are left out and reported as a collection error. Fix the duplicate mailbox in Exchange Online." -f $conflict.MailboxCount, $conflict.CoverageKey, $conflict.ExchangeGuids) 'WARNING'
}

# ------------------------- Processing Loop -------------------------
$overallActivity = "Calendar permissions inventory"
$index = 0

if ($PrimaryOnly -and $ParallelThrottle -gt 1) {
    WriteLog -Message ("Starting parallel primary-calendar permission collection with {0} persistent worker(s)." -f $ParallelThrottle) "INFO"

    $workerCount = [math]::Min($ParallelThrottle, [math]::Max(1, $mailboxes.Count))
    $calendarWorkItems = @()
    if ($mailboxes.Count -gt 0) {
        $chunkSize = [int][math]::Ceiling($mailboxes.Count / [double]$workerCount)
        for ($workerIndex = 0; $workerIndex -lt $workerCount; $workerIndex++) {
            $startIndex = $workerIndex * $chunkSize
            if ($startIndex -ge $mailboxes.Count) { break }
            $endIndex = [math]::Min($startIndex + $chunkSize - 1, $mailboxes.Count - 1)
            $calendarWorkItems += [pscustomobject]@{
                WorkerId  = $workerIndex + 1
                Mailboxes = @($mailboxes[$startIndex..$endIndex])
            }
        }
    }

    $p_AppId = $AppId
    $p_Thumb = $Thumb
    $p_OrgDomain = $OrgDomain
    $p_ConnectRetries = $PermissionWorkerConnectRetries
    $p_EmitNoPermRow = [bool]$EmitNoPermRow

    # Worker results stream to this runspace as they complete, so progress is counted here without shared state.
    $progressTracker = New-CalendarProgressTracker -Total $mailboxes.Count -TrackWarnings `
        -WorkerTotals ([int[]]@($calendarWorkItems | ForEach-Object { @($_.Mailboxes).Count }))
    $parallelCalendarOutput = [System.Collections.Generic.List[object]]::new()
    $calendarWorkItems | ForEach-Object -ThrottleLimit $workerCount -Parallel {
        $workItem = $_
        $workerId = [int]$workItem.WorkerId
        $workerMailboxes = @($workItem.Mailboxes)
        $connected = $false
        $connectionError = ''

        Import-Module ExchangeOnlineManagement -ErrorAction Stop
        for ($connectAttempt = 1; $connectAttempt -le $using:p_ConnectRetries -and -not $connected; $connectAttempt++) {
            try {
                $workerConnectParams = @{
                    AppId                 = $using:p_AppId
                    CertificateThumbprint = $using:p_Thumb
                    Organization          = $using:p_OrgDomain
                    ShowBanner            = $false
                    ShowProgress          = $false
                    ErrorAction           = 'Stop'
                }
                Connect-ExchangeOnline @workerConnectParams | Out-Null
                $connected = $true
            }
            catch {
                $connectionError = $_.Exception.Message
                if ($connectAttempt -lt $using:p_ConnectRetries) {
                    Start-Sleep -Seconds ([math]::Min(30, 5 * $connectAttempt))
                }
            }
        }

        function Get-WorkerPermissionPropertyValue {
            param([AllowNull()][object]$InputObject, [string[]]$PropertyPaths)
            foreach ($propertyPath in $PropertyPaths) {
                $current = $InputObject
                foreach ($segment in ($propertyPath -split '\.')) {
                    if ($null -eq $current) { break }
                    $property = $current.PSObject.Properties[$segment]
                    if ($null -eq $property) { $current = $null; break }
                    $current = $property.Value
                }
                if ($null -ne $current -and -not [string]::IsNullOrWhiteSpace([string]$current)) {
                    return ([string]$current).Trim()
                }
            }
            return ''
        }

        function ConvertTo-WorkerPermissionKeyComponent {
            param([AllowNull()][object]$Value)
            return [uri]::EscapeDataString((([string]$Value).Trim().ToLowerInvariant()))
        }

        function New-WorkerCalendarPermissionRow {
            param([string]$Mailbox, [string]$UPN, [string]$CalendarFolder, [object]$Permission)
            $principal = $Permission.User
            $principalDisplay = ([string]$principal).Trim()
            $principalId = Get-WorkerPermissionPropertyValue $principal @(
                'ADRecipient.ExternalDirectoryObjectId','ExternalDirectoryObjectId','ADRecipient.Guid','Guid',
                'ADRecipient.Sid','Sid','SID'
            )
            $principalSmtp = Get-WorkerPermissionPropertyValue $principal @(
                'ADRecipient.PrimarySmtpAddress','PrimarySmtpAddress','ADRecipient.WindowsEmailAddress',
                'WindowsEmailAddress'
            )
            $principalType = Get-WorkerPermissionPropertyValue $principal @(
                'ADRecipient.RecipientTypeDetails','RecipientTypeDetails','ADRecipient.RecipientType',
                'RecipientType','UserType','Type'
            )
            $principalKeySource = 'DisplayNameFallback'
            $principalKeyValue = $principalDisplay
            if (-not [string]::IsNullOrWhiteSpace($principalId)) {
                $principalKeySource = 'StableId'; $principalKeyValue = $principalId
            }
            elseif (-not [string]::IsNullOrWhiteSpace($principalSmtp)) {
                $principalKeySource = 'SmtpAddress'; $principalKeyValue = $principalSmtp
            }
            $accessRights = @(
                $Permission.AccessRights | ForEach-Object { ([string]$_).Trim() } |
                    Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique
            ) -join ','
            $permissionKey = @(
                (ConvertTo-WorkerPermissionKeyComponent $Mailbox),
                (ConvertTo-WorkerPermissionKeyComponent $CalendarFolder),
                (ConvertTo-WorkerPermissionKeyComponent ("{0}:{1}" -f $principalKeySource, $principalKeyValue)),
                (ConvertTo-WorkerPermissionKeyComponent $accessRights)
            ) -join '|'
            [pscustomobject]@{
                Mailbox=$Mailbox; UPN=$UPN; CalendarFolder=$CalendarFolder; User=$principalDisplay; AccessRights=$accessRights
                PermissionPrincipalId=$principalId; PermissionPrincipalType=$principalType
                PermissionPrincipalSmtpAddress=$principalSmtp; PermissionKeySource=$principalKeySource; PermissionKey=$permissionKey
                CollectionStatus='Collected'; CollectionMessage=''
            }
        }

        function ConvertTo-WorkerErrorText {
            param([AllowNull()][AllowEmptyString()][string]$Message)
            $text = (([string]$Message) -replace '\s+', ' ').Trim()
            if ($text.Length -gt 300) { $text = $text.Substring(0, 300) + '...' }
            return $text
        }

        function New-WorkerCalendarStatusRow {
            param([string]$Mailbox, [string]$UPN, [string]$CalendarFolder, [string]$Status, [string]$Message, [bool]$UseLegacyPlaceholder)
            $userValue = ''; $accessRightsValue = ''
            if ($Status -eq 'NoExplicitPermissions' -and $UseLegacyPlaceholder) {
                $userValue = '(none)'; $accessRightsValue = '(none)'
            }
            $permissionKey = @(
                (ConvertTo-WorkerPermissionKeyComponent $Mailbox),
                (ConvertTo-WorkerPermissionKeyComponent $CalendarFolder),
                (ConvertTo-WorkerPermissionKeyComponent $Status)
            ) -join '|'
            [pscustomobject]@{
                Mailbox=$Mailbox; UPN=$UPN; CalendarFolder=$CalendarFolder; User=$userValue; AccessRights=$accessRightsValue
                PermissionPrincipalId=''; PermissionPrincipalType=''; PermissionPrincipalSmtpAddress=''
                PermissionKeySource='SystemStatus'; PermissionKey=$permissionKey
                CollectionStatus=$Status; CollectionMessage=$Message
            }
        }

        function Invoke-WorkerFolderPermissionQuery {
            param(
                [string[]]$MailboxIds,
                [string[]]$FolderNames,
                [string]$PrimarySmtp,
                [string]$UserPrincipalName
            )

            $lastError = ''
            foreach ($mailboxId in @($MailboxIds | Where-Object { $_ } | Select-Object -Unique)) {
                foreach ($folderName in @($FolderNames | Where-Object { $_ } | Select-Object -Unique)) {
                    $identity = '{0}:\{1}' -f $mailboxId, $folderName
                    try {
                        $permissionRows = @(Get-MailboxFolderPermission -Identity $identity -ErrorAction Stop -WarningAction SilentlyContinue 6>$null |
                            Where-Object { [string]$_.User -notin @('Default','Anonymous') } |
                            ForEach-Object {
                                New-WorkerCalendarPermissionRow -Mailbox $PrimarySmtp -UPN $UserPrincipalName -CalendarFolder $folderName -Permission $_
                            })
                        return [pscustomobject]@{ Found = $true; FolderName = $folderName; Rows = $permissionRows; LastError = '' }
                    }
                    catch { $lastError = ConvertTo-WorkerErrorText $_.Exception.Message }
                }
            }
            return [pscustomobject]@{ Found = $false; FolderName = ''; Rows = @(); LastError = $lastError }
        }

        function Invoke-WorkerCalendarLookup {
            # A lookup that finds nothing is retried: Exchange calls also fail for transient reasons.
            # ConfirmedMissing is true only when Exchange returned the folder list without a calendar.
            param(
                [Parameter(Mandatory)][object]$Mailbox,
                [Parameter(Mandatory)][hashtable]$RetryState,
                [int]$MaxAttempts = 3
            )

            $primarySmtp = [string]$Mailbox.PrimarySmtpAddress
            $upn = [string]$Mailbox.UserPrincipalName
            $mailboxIds = @($upn, $primarySmtp)
            $firstReason = ''
            for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
                $confirmedMissing = $false
                $reason = ''
                $query = Invoke-WorkerFolderPermissionQuery -MailboxIds $mailboxIds -FolderNames @('Calendar') -PrimarySmtp $primarySmtp -UserPrincipalName $upn

                if (-not $query.Found) {
                    try {
                        $statsIdentity = [string]$Mailbox.ExchangeGuid
                        if ([string]::IsNullOrWhiteSpace($statsIdentity) -or $statsIdentity -eq [guid]::Empty.ToString()) { $statsIdentity = $upn }
                        if ([string]::IsNullOrWhiteSpace($statsIdentity)) { $statsIdentity = $primarySmtp }
                        $calendarFolders = @(Get-EXOMailboxFolderStatistics -Identity $statsIdentity -FolderScope Calendar -ErrorAction Stop -WarningAction SilentlyContinue 6>$null |
                            Where-Object { $_.FolderType -eq 'Calendar' })
                        $calendarFolder = $calendarFolders | Where-Object { $_.FolderPath -match '^/[^/]+$' } |
                            Sort-Object ItemsInFolder -Descending | Select-Object -First 1
                        if (-not $calendarFolder) { $calendarFolder = $calendarFolders | Select-Object -First 1 }
                        if ($calendarFolder) {
                            $folderPath = ([string]$calendarFolder.FolderPath).TrimStart('/')
                            $query = Invoke-WorkerFolderPermissionQuery -MailboxIds $mailboxIds -FolderNames @($folderPath) -PrimarySmtp $primarySmtp -UserPrincipalName $upn
                            if (-not $query.Found) { $reason = "permissions of folder '{0}' could not be read: {1}" -f $folderPath, $query.LastError }
                        }
                        else {
                            $confirmedMissing = $true
                            $reason = 'Exchange returned no calendar folder'
                        }
                    }
                    catch { $reason = 'folder list could not be read: {0}' -f (ConvertTo-WorkerErrorText $_.Exception.Message) }
                }

                if (-not $query.Found) {
                    $query = Invoke-WorkerFolderPermissionQuery -MailboxIds $mailboxIds -FolderNames @('Calendrier','Kalender','Calendario') -PrimarySmtp $primarySmtp -UserPrincipalName $upn
                }
                if ($query.Found) { break }
                if (-not $firstReason) { $firstReason = $reason }
                # One retry is enough when Exchange answers twice that the mailbox has no calendar.
                if ($attempt -ge $MaxAttempts -or ($confirmedMissing -and $attempt -ge 2)) { break }
                # Bounded per worker: a long Exchange outage must not add hours to the collection.
                $delaySeconds = @(10, 30)[[math]::Min($attempt, 2) - 1]
                if ($RetryState.RemainingSeconds -lt $delaySeconds) { break }
                $RetryState.RemainingSeconds -= $delaySeconds
                Start-Sleep -Seconds $delaySeconds
            }
            return [pscustomobject]@{
                Query            = $query
                ConfirmedMissing = (-not $query.Found -and $confirmedMissing)
                Attempts         = [math]::Min($attempt, $MaxAttempts)
                Reason           = $reason
                RecoveredFrom    = $(if ($query.Found) { $firstReason } else { '' })
            }
        }

        $retryState = @{ RemainingSeconds = 1800 }

        foreach ($mbx in $workerMailboxes) {
            $primarySmtp = [string]$mbx.PrimarySmtpAddress
            $upn = [string]$mbx.UserPrincipalName

            if (-not $connected) {
                [pscustomobject]@{
                    WorkerId = $workerId
                    Mailbox = $primarySmtp
                    UPN = $upn
                    Rows = @()
                    Warning = ''
                    Error = ("Worker {0} EXO connection failed after {1} attempt(s): {2}" -f $workerId, $using:p_ConnectRetries, $connectionError)
                    ConnectionFailure = $true
                }
                continue
            }

            try {
                $lookup = Invoke-WorkerCalendarLookup -Mailbox $mbx -RetryState $retryState
                $query = $lookup.Query

                $rows = @($query.Rows)
                $warning = ''
                $lookupError = ''
                if ($query.Found -and $rows.Count -eq 0) {
                    $rows = @(New-WorkerCalendarStatusRow -Mailbox $primarySmtp -UPN $upn -CalendarFolder ([string]$query.FolderName) `
                        -Status 'NoExplicitPermissions' -Message 'Calendar folder exists but has no explicit permissions.' `
                        -UseLegacyPlaceholder ([bool]$using:p_EmitNoPermRow))
                }
                elseif (-not $query.Found -and -not $lookup.ConfirmedMissing) {
                    $lookupError = "Calendar lookup failed for {0} after {1} attempt(s): {2}" -f $primarySmtp, $lookup.Attempts, $lookup.Reason
                }
                elseif (-not $query.Found) {
                    $warning = "No calendar folder found for $primarySmtp"
                    $rows = @(New-WorkerCalendarStatusRow -Mailbox $primarySmtp -UPN $upn -CalendarFolder '' `
                        -Status 'NoCalendarFolder' -Message $warning -UseLegacyPlaceholder $false)
                }

                [pscustomobject]@{
                    WorkerId = $workerId
                    Mailbox = $primarySmtp
                    UPN = $upn
                    Rows = $rows
                    Warning = $warning
                    Error = $lookupError
                    ConnectionFailure = $false
                    RecoveredFrom = $lookup.RecoveredFrom
                }
            }
            catch {
                [pscustomobject]@{
                    WorkerId = $workerId
                    Mailbox = $primarySmtp
                    UPN = $upn
                    Rows = @()
                    Warning = ''
                    Error = ("Error for {0}: {1}" -f $primarySmtp, $_.Exception.Message)
                    ConnectionFailure = $false
                }
            }
        }
        # Worker disconnects are intentionally omitted; one parent cleanup closes every EXO session.
    } | ForEach-Object {
        $calendarOutput = $_
        [void]$parallelCalendarOutput.Add($calendarOutput)
        $progressTracker.Processed++
        $progressTracker.Rows += @($calendarOutput.Rows).Count
        if (-not [string]::IsNullOrWhiteSpace([string]$calendarOutput.Error)) { $progressTracker.Errors++ }
        if (-not [string]::IsNullOrWhiteSpace([string]$calendarOutput.Warning)) { $progressTracker.Warnings++ }
        $workerSlot = [int]$calendarOutput.WorkerId - 1
        if ($workerSlot -ge 0 -and $workerSlot -lt $progressTracker.WorkerProcessed.Count) { $progressTracker.WorkerProcessed[$workerSlot]++ }
        $progressLine = Get-CalendarProgressLine -Tracker $progressTracker
        if ($progressLine) { WriteLog -Message $progressLine 'INFO' }
    }

    $connectionFailures = @($parallelCalendarOutput | Where-Object { $_.ConnectionFailure })
    if ($connectionFailures.Count -gt 0) {
        Disconnect-SmartM365CloudSession -ExchangeOnline $true -Graph $false -VerboseDisconnect:$false
        throw ("Parallel calendar permission collection lost {0} mailbox row(s) to worker connection failures; publication refused." -f $connectionFailures.Count)
    }
    if ($parallelCalendarOutput.Count -ne $mailboxes.Count) {
        Disconnect-SmartM365CloudSession -ExchangeOnline $true -Graph $false -VerboseDisconnect:$false
        throw ("Parallel calendar permission mailbox-count mismatch: dispatched={0}, collected={1}." -f $mailboxes.Count, $parallelCalendarOutput.Count)
    }

    foreach ($calendarOutput in $parallelCalendarOutput) {
        Add-CalendarResultRows -Rows @($calendarOutput.Rows)
        if (-not [string]::IsNullOrWhiteSpace([string]$calendarOutput.Warning)) {
            WriteLog -Message ([string]$calendarOutput.Warning) "WARNING"
        }
        if (-not [string]::IsNullOrWhiteSpace([string]$calendarOutput.Error)) {
            WriteLog -Message ([string]$calendarOutput.Error) "WARNING"
            Add-CalendarErrorDetail -Mailbox ([string]$calendarOutput.Mailbox) -UPN ([string]$calendarOutput.UPN) `
                -Message ([string]$calendarOutput.Error)
        }
    }
    $recoveredLookups = @($parallelCalendarOutput | Where-Object { $_.PSObject.Properties['RecoveredFrom'] -and $_.RecoveredFrom })
    if ($recoveredLookups.Count -gt 0) {
        WriteLog -Message ("Calendar lookup recovered after retry for {0} mailbox(es). First causes: {1}" -f $recoveredLookups.Count,
            (@($recoveredLookups | Select-Object -First 5 | ForEach-Object { '{0} ({1})' -f $_.Mailbox, $_.RecoveredFrom }) -join ' | ')) 'INFO'
    }
    $processed = $parallelCalendarOutput.Count
    WriteLog -Message ("Parallel calendar permission collection completed with exact mailbox parity: {0}/{1}; permission rows={2}." -f $processed, $mailboxes.Count, $results.Count) "INFO"
}
else {
foreach ($mbx in $mailboxes) {
    $index++; $processed++
    $primarySMTP = $mbx.PrimarySmtpAddress.ToString()
    $upn         = $mbx.UserPrincipalName
    $percent     = [int](($index / $total) * 100)

    Write-Progress -Id 0 -Activity $overallActivity -Status ("[{0}/{1}] {2}" -f $index, $total, $primarySMTP) -PercentComplete $percent

    try {
        if ($PrimaryOnly) {
            $mailboxIds = @($upn, $primarySMTP)

            # 1) Canonical "Calendar"
            $permissionResult = Try-GetFolderPermission -MailboxIds $mailboxIds -FolderNames @('Calendar') -PrimarySmtpForLog $primarySMTP -UpnForLog $upn
            $ok = [bool]$permissionResult.Ok
            $permissions = @($permissionResult.Permissions)
            $usedIdentity = $permissionResult.Identity
            if ($ok) {
                WriteLog -Message "Calendar folder found for $primarySMTP (via canonical : $usedIdentity)" "INFO"
                if ($permissions -and $permissions.Count -gt 0) {
                    Add-CalendarResultRows -Rows $permissions
                } else {
                    Add-CalendarResultRows -Rows (Add-NoPermissionRow -Mailbox $primarySMTP -UPN $upn -CalendarFolder 'Calendar')
                }
            } else {
                # 2) Stats fallback
                $calendarFolders = Get-CalendarFoldersSafe -Mbx $mbx -PrimaryOnly:$true
                if ($calendarFolders -and $calendarFolders.Count -gt 0) {
                    $folderPath = $calendarFolders[0].FolderPath.TrimStart("/")
                    $permissionResult2 = Try-GetFolderPermission -MailboxIds $mailboxIds -FolderNames @($folderPath) -PrimarySmtpForLog $primarySMTP -UpnForLog $upn
                    $ok2 = [bool]$permissionResult2.Ok
                    $permissions2 = @($permissionResult2.Permissions)
                    $usedIdentity2 = $permissionResult2.Identity
                    if ($ok2) {
                        WriteLog -Message "Calendar folder found for $primarySMTP (via stats : $usedIdentity2)" "INFO"
                        if ($permissions2 -and $permissions2.Count -gt 0) {
                            Add-CalendarResultRows -Rows $permissions2
                        } else {
                            Add-CalendarResultRows -Rows (Add-NoPermissionRow -Mailbox $primarySMTP -UPN $upn -CalendarFolder $folderPath)
                        }
                    } else {
                        # 3) Common localized names
                        $permissionResult3 = Try-GetFolderPermission -MailboxIds $mailboxIds -FolderNames @('Calendrier','Kalender','Calendario') -PrimarySmtpForLog $primarySMTP -UpnForLog $upn
                        $ok3 = [bool]$permissionResult3.Ok
                        $permissions3 = @($permissionResult3.Permissions)
                        $usedIdentity3 = $permissionResult3.Identity
                        if ($ok3) {
                            WriteLog -Message "Calendar folder found for $primarySMTP (via common localized name : $usedIdentity3)" "INFO"
                            if ($permissions3 -and $permissions3.Count -gt 0) {
                                Add-CalendarResultRows -Rows $permissions3
                            } else {
                                # extract folder name from identity "mbId:\Name"
                                $folderName = ($usedIdentity3 -split ':\s*',2)[1]
                                Add-CalendarResultRows -Rows (Add-NoPermissionRow -Mailbox $primarySMTP -UPN $upn -CalendarFolder $folderName)
                            }
                        } else {
                            # The folder exists: the mailbox is a collection error, not a missing calendar.
                            throw "calendar folder '$folderPath' exists but its permissions could not be read."
                        }
                    }
                } else {
                    # Last try with localized names if stats empty
                    $permissionResult4 = Try-GetFolderPermission -MailboxIds $mailboxIds -FolderNames @('Calendrier','Kalender','Calendario') -PrimarySmtpForLog $primarySMTP -UpnForLog $upn
                    $ok4 = [bool]$permissionResult4.Ok
                    $permissions4 = @($permissionResult4.Permissions)
                    $usedIdentity4 = $permissionResult4.Identity
                    if ($ok4) {
                        WriteLog -Message "Calendar folder found for $primarySMTP (via common localized name : $usedIdentity4)" "INFO"
                        if ($permissions4 -and $permissions4.Count -gt 0) {
                            Add-CalendarResultRows -Rows $permissions4
                        }
                        else {
                            $folderName = ($usedIdentity4 -split ':\s*',2)[1]
                            Add-CalendarResultRows -Rows (Add-NoPermissionRow -Mailbox $primarySMTP -UPN $upn -CalendarFolder $folderName)
                        }
                    } else {
                        $missingCalendarMessage = "No calendar folder found for $primarySMTP"
                        WriteLog -Message $missingCalendarMessage "WARNING"
                        Add-CalendarResultRows -Rows (New-CalendarStatusRow -Mailbox $primarySMTP -UPN $upn `
                            -Status 'NoCalendarFolder' -Message $missingCalendarMessage)
                    }
                }
            }
        } else {
            # Full mode
            $calendarFolders = Get-CalendarFoldersSafe -Mbx $mbx -PrimaryOnly:$false
            $fTotal = $calendarFolders.Count
            $fIndex = 0

            if ($fTotal -eq 0) {
                $missingCalendarMessage = "No calendar folder found for $primarySMTP"
                WriteLog -Message $missingCalendarMessage "WARNING"
                Add-CalendarResultRows -Rows (New-CalendarStatusRow -Mailbox $primarySMTP -UPN $upn `
                    -Status 'NoCalendarFolder' -Message $missingCalendarMessage)
            }

            foreach ($folder in $calendarFolders) {
                $fIndex++
                $folderPath = $folder.FolderPath.TrimStart("/")
                WriteLog -Message "Calendar folder found for $primarySMTP ($folderPath)" "INFO"
                try {
                    $permMailboxId = $upn
                    $permIdentity  = ("{0}:\{1}" -f $permMailboxId, $folderPath)
                    $permissions = Invoke-Quiet {
                        Get-MailboxFolderPermission -Identity $permIdentity -ErrorAction Stop
                    } |
                        Where-Object { [string]$_.User -notin @('Default','Anonymous') } |
                        ForEach-Object {
                            New-CalendarPermissionRow -Mailbox $primarySMTP -UPN $upn -CalendarFolder $folderPath -Permission $_
                        }
                    if ($permissions -and $permissions.Count -gt 0) {
                        Add-CalendarResultRows -Rows $permissions
                    } else {
                        Add-CalendarResultRows -Rows (Add-NoPermissionRow -Mailbox $primarySMTP -UPN $upn -CalendarFolder $folderPath)
                    }
                } catch {
                    $errMsg = "Permission error for $primarySMTP ($folderPath) : $($_.Exception.Message)"
                    WriteLog -Message $errMsg "WARNING"
                    Add-CalendarErrorDetail -Mailbox $primarySMTP -UPN $upn -CalendarFolder $folderPath -Message $errMsg
                }
            }
        }
    } catch {
        $errMsg = "Error for $primarySMTP : $($_.Exception.Message)"
        WriteLog -Message $errMsg "WARNING"
        Add-CalendarErrorDetail -Mailbox $primarySMTP -UPN $upn -Message $errMsg
    }
}
}
Write-Progress -Id 0 -Activity $overallActivity -Completed

# ------------------------- Export & Cleanup -------------------------
$latestCsvFolderPath = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LatestCsvFolderPath' -DefaultValue ''
$duplicateResolution = [pscustomobject]@{
    Rows=@(); Diagnostics=@(); DeduplicatedStableRowCount=0; AmbiguousPermissionRowCount=0; AmbiguousPermissionKeyCount=0
}
if ($results.Count -gt 0) {
    $duplicateResolution = Resolve-CalendarPermissionExportRows -Rows $results.ToArray()
}
$exportRows = @($duplicateResolution.Rows)
$duplicateDiagnosticRows = @($duplicateResolution.Diagnostics)

$remainingStableDuplicates = @(
    $exportRows |
        Where-Object { $_.CollectionStatus -eq 'Collected' -and $_.PermissionKeySource -in @('StableId','SmtpAddress') } |
        Group-Object -Property PermissionKey |
        Where-Object { $_.Count -gt 1 }
)
if ($remainingStableDuplicates.Count -gt 0) {
    throw ("Calendar permissions stable-key deduplication failed for {0} permission key(s)." -f $remainingStableDuplicates.Count)
}

foreach ($conflict in $mailboxAddressConflicts) {
    Add-CalendarErrorDetail -Mailbox $conflict.CoverageKey -UPN $conflict.UserPrincipalName `
        -Message ("Ambiguous mailbox address: {0} distinct mailboxes share {1} (ExchangeGuid: {2}); calendar permissions not collected." -f $conflict.MailboxCount, $conflict.CoverageKey, $conflict.ExchangeGuids)
}
$coverage = Assert-CalendarPermissionCoverage -Mailboxes @($mailboxes) -ExportRows $exportRows `
    -ErrorRows $errorDetails.ToArray() -ProcessedCount $processed `
    -ConflictMailboxKeys @($mailboxAddressConflicts | ForEach-Object { $_.CoverageKey })
WriteLog -Message ("Calendar permissions publication coverage validated: {0}/{1} mailbox(es) represented in main or error data." -f `
    $coverage.RepresentedCount, $coverage.ExpectedCount) 'INFO'
if ($duplicateResolution.DeduplicatedStableRowCount -gt 0) {
    WriteLog -Message ("Removed {0} exact duplicate permission row(s) using stable principal keys." -f $duplicateResolution.DeduplicatedStableRowCount) 'INFO'
}

Write-Host "`n--- Export CSV ---"
if ($exportRows.Count -eq 0) {
    throw 'Calendar permissions publication refused: no main export row was produced. Structured error evidence is retained in memory and the previous current CSV will not be presented as proof of this run.'
}
Export-CalendarPermissionRows -Rows $exportRows -OutputPath $OutputPath -GlobalPath $latestCsvFolderPath

$duplicateDiagnosticBaseFileName = 'Exchange_EXO_MailboxCalendarPermissions_DuplicateCandidates'
if ($duplicateDiagnosticRows.Count -gt 0) {
    ExportAndCopyCsv -BaseFileName $duplicateDiagnosticBaseFileName `
        -OutputPath $OutputPath `
        -GlobalPath $latestCsvFolderPath `
        -Data $duplicateDiagnosticRows `
        -Encoding 'UTF8' `
        -NoTypeInformation `
        -NoMaxItemsRowLimit
    WriteLog -Message ("Preserved {0} permission row(s) across {1} ambiguous display-name-only key(s); see duplicate-candidate CSV." -f `
        $duplicateResolution.AmbiguousPermissionRowCount, $duplicateResolution.AmbiguousPermissionKeyCount) 'WARNING'
}
else {
    Remove-CalendarLatestCsvIfPresent -BaseFileName $duplicateDiagnosticBaseFileName -LocalOutputPath $OutputPath -LatestOutputPath $latestCsvFolderPath
}

$errorBaseFileName = "Exchange_EXO_MailboxCalendarPermissions_Errors"
if ($errorDetails.Count -gt 0) {
    Add-Content -Path $logTextFile -Value "`n=== MAILBOX-LEVEL ERRORS ==="
    $errorDetails | ForEach-Object { Add-Content -Path $logTextFile -Value $_.Message }

    $errorRows = for ($i = 0; $i -lt $errorDetails.Count; $i++) {
        [pscustomobject]@{
            Index            = $i + 1
            Mailbox          = [string]$errorDetails[$i].Mailbox
            UPN              = [string]$errorDetails[$i].UPN
            CalendarFolder   = [string]$errorDetails[$i].CalendarFolder
            CollectionStatus = [string]$errorDetails[$i].CollectionStatus
            Message          = [string]$errorDetails[$i].Message
        }
    }

    ExportAndCopyCsv -BaseFileName $errorBaseFileName `
        -OutputPath $OutputPath `
        -GlobalPath $latestCsvFolderPath `
        -Data $errorRows `
        -Encoding "UTF8" `
        -NoTypeInformation

    WriteLog -Message ("Calendar permissions completed with {0} mailbox-level error(s). CSV export was produced, but final status must be CompletedWithWarnings." -f $errorDetails.Count) "WARNING"
}
else {
    Remove-CalendarLatestCsvIfPresent -BaseFileName $errorBaseFileName -LocalOutputPath $OutputPath -LatestOutputPath $latestCsvFolderPath
}

Write-Host "`n=== SUMMARY ===" -ForegroundColor Cyan
Write-Host "PrimaryOnly mode      : $PrimaryOnly"
Write-Host "EmitNoPermRow         : $EmitNoPermRow"
Write-Host "Mailboxes processed   : $processed"
Write-Host "Export rows           : $($exportRows.Count)"
Write-Host "Stable duplicates cut : $($duplicateResolution.DeduplicatedStableRowCount)"
Write-Host "Ambiguous rows        : $($duplicateResolution.AmbiguousPermissionRowCount)"
Write-Host "Errors                : $($errorDetails.Count)"
Write-Host "Export completed (if any)."
Write-Host "- Log              : $global:logTextFile"

# Clean up old CSV files + old log files
# Automatically excludes all generated CSVs via global:csvGeneratedPaths + current transcript and log files via global variables
Remove-SmartM365TimestampedFilesOlderThan -FolderPath $OutputPath -FilePattern '*.csv' -RetentionDays 7 -LogFile $global:logTextFile
RemoveOldFiles -Path $logPath -Filter "*.log" -KeepCount $global:RetentionMaxLogs -LogFile $global:logTextFile
WriteLog -Message "$TaskName completed."
Disconnect-SmartM365CloudSession -ExchangeOnline $true -Graph $false -VerboseDisconnect:$false
Stop-SmartM365RunTranscript | Out-Null
try { if ($global:logTranscriptFile) { Update-SmartM365TimestampedTranscript -Path $global:logTranscriptFile } } catch {}
$finalStatus = if ($errorDetails.Count -gt 0 -or $duplicateResolution.AmbiguousPermissionRowCount -gt 0) { 'CompletedWithWarnings' } else { 'Auto' }
Complete-SmartM365ExecutionContext -Status $finalStatus
    $smartM365RunGuard.ReachedTerminal=$true
    $smartM365RunGuard.ReturnedNormally=$true
} catch {
    if ($_.Exception -isnot [Management.Automation.PipelineStoppedException] -and $_.Exception -isnot [OperationCanceledException]) { $smartM365RunGuard.ErrorRecord=$_ }
    throw
} finally {
    Complete-SmartM365InventoryRun -State $smartM365RunGuard -Cleanup {
        if((-not $smartM365RunGuard.ReachedTerminal -or $smartM365RunGuard.ExitCode -ne 0) -and (Get-Command Disconnect-SmartM365CloudSession -ErrorAction SilentlyContinue)){
            Invoke-SmartM365RunCleanup $smartM365RunGuard 'calendar parent and worker sessions' { Disconnect-SmartM365CloudSession -ExchangeOnline $true -Graph $false -VerboseDisconnect:$false }
        }
    }
    if($smartM365RunGuard.ExitCode -eq 130){exit 130}
}
if($smartM365RunGuard.ExitCode -ne 0){exit $smartM365RunGuard.ExitCode}


# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDslLJ/xbRML72A
# /y0S23hB8U1VIT0GsKxcjW6xYV1ZU6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINmP44juM4oDqXXKTPDcgJjZt6y8cb3KO4nLaDVJNTckMA0GCSqG
# SIb3DQEBAQUABIIBgDIJhMHmQ9vffbQ4NhNY1wGBahpfzr6Ajwqq3LRt2yCLEJHF
# ZSNS4pE7mzAdP835SglofLtT3UvMFX2TDGfJZ1lWTDZ1sz3BtRHXtUI1lBQ/DpYp
# 40hRxkI5qmq3231EgRI+89AExhM3tcv7WuQarZZ83QsKG36CXv0bsiBPuP7uE4ZS
# LRMib9q3xxedmAii+D8HTbmMj2CC5cBbs1WEm7hM9Jdnm7ZpQ1Ngi4BmdaEhnLHr
# PfxEo09hHhiI7L1PTIHzbmZcK4XJDjz+mRu8kIn41PXzO7kEkxKAD3WG9v8rreUb
# nTtvm6eAUiOjlpXJkdBLnJd8w5FXZDJIFvGoipQ8B04gRnPwasXSUHJnsSgwUvO2
# gr7NWAbHsvBZwo14+pmMKuKcTYLjwsFP6m0Eye0kTlo9lRsDd2rFq+KZ/BwwY86R
# lSYt5QaouDJ8ksMrmzXFXXbjmMZve/lGLsWwdDvabwPDZykyebxIQ8QPJoGETDrt
# lFnEa62HxQe3ToJy+KGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjUxMzEz
# MTVaMC8GCSqGSIb3DQEJBDEiBCCE0KrINGtCwxY56UjBFfMTAiXY/ItTlIrXQfMa
# 4XgpuTANBgkqhkiG9w0BAQEFAASCAgBj6fAUr8iqdd0iMMPJiFR09HspeZ15R30U
# 8mFowfGabzqAsASZLpoCKe6X1XaODdsMuoYH24nzlcyZt0TBgPvHPVJeb3D2dolh
# Mif0fX4sLs4cdqkxPIumwR/dhd1cIenhA/WrUTzA2eV4Z0svQ+9x/4c8Efi9N83m
# XLYRcvJeIvfIZn9gvwUKgjl0raqDjvjjdBPRTnZf/XP5MrxNBA/ffDs7jSMXdE1R
# I7c2hwuAfevV3i8qfNj+gdecUqPHWCyhwVHCSL4xHEHlTOp9PfXN6vKul4IbZd8a
# M4wedgfgiOLLRgOGxGiGdIEOQ8vfCGYMPJ4vNTJsMz2L/Rfz+D+jCmRZlYw1/fB+
# MZgiLQfcZ/vj4DmGfItoRa7a+l6a/WnI5z5eJXSM2Sg60rifZRT7T4GjB5v+RbrC
# c2T5fXW6tYES0zKO4hhxVZdtW4zRuhMNR+VgB/ZNPPgNapQI+U8w277LklWCGSYY
# cVW+40yY4C8vBoeV5y16p4ZNLIH/J7VOAUVQj6nVD7c06JPDh7KtIlssK+EPYBjF
# 0yyqmQlPYjIv5myi93eKu0HOMadZiUVrD04ouBLU39MFYYR1M+Y16bqqdO4H/pkj
# 0GYyYnxPEe0Fyg5XrNzvP5598soYB/7eC9W9oY//s1iKoOW4lLPBUC5i82LWFqwx
# P14vL+8Jsw==
# SIG # End signature block
