<#
.SYNOPSIS
  Export M365 license assignments with Users/Tenant/Groups plus compact user service-plan state codes and a service-plan catalog.
  WeeklyHistory retains the detailed IsEnabled and PlanStatus representation.
  Detects Direct vs Group via user.LicenseAssignmentStates.assignedByGroup.
  Maps SKU & Service Plan friendly names from the Microsoft CSV (default: script folder).
  Every full run publishes the license report (snapshot + M365_Licenses_Report*.csv) as optional outputs of its source receipt.
  DATA-LAST changes only when a run completes: CSVs and report snapshot are staged and promoted with the receipt (Core 1.0.95).
  A user whose license details return 404 is excluded only when GET /users/{id} confirms the deletion; the count is
  bounded (LicenseDeletedUsersMaxCount, default 100, and LicenseDeletedUsersMaxPercent, default 1) and recorded
  as the receipt qualification UsersDeletedDuringCollection. Any other user error still stops publication.
  The normal email renders the published report; the single-recipient test preview recalculates selected indicators in memory.
  A receipted integrity CSV binds the report snapshot bytes to the licensing run for downstream consumers.
  ForceAdCsvAnalysis (full runs only) uses a fresh, structurally valid AD CSV for the report when only its collector receipt is rejected.
  ForceLicenseSummaryEmail sends the report again even when it was already sent in the current Europe/Paris period.
  The report also lists target-suite users awaiting license capacity and other assignment errors from qualified existing CSVs.
  Qualified PartialAccepted AD coverage is usable but remains provisional; available allowlisted domains remain included.
  Per-SKU decisions (disabled accounts on every paid SKU, Copilot without licensed activity, unassigned capacity, dependency guard) are published
  as optional files M365_Licenses_ReportSkuCandidates.csv and M365_Licenses_ReportSkuCapacity.csv with the report snapshot identity;
  ReportSkuCapacity names the report product family of each SKU (ReportProduct) so consumers never re-implement the SKU rules.
  Licensed users are attributed to their AD domain and AD country (AD_Users_AllDomains.csv, ImmutableId then unique UPN):
  the tenant email shows licenses by AD domain and by country before section 01 (M365_Licenses_ReportByDomain.csv and
  M365_Licenses_ReportByCountry.csv), and LicenseSummaryDomainMails sends each configured AD domain its own report with a
  workbook limited to its users, in addition to the tenant email. Email-only mode sends the tenant email only, or with
  LicenseSummaryEmailDomain one AD domain or All domains (1.62). When a run sends both, the tenant email goes first and the
  domain emails follow after LicenseSummaryDomainMailDelaySeconds (default 30, 1.63).
  LicenseSummaryEmailFrequency (1.64) is Weekly by default: once per Monday-to-Sunday week, due from
  LicenseSummaryEmailWeekDay (default Monday) and caught up later in the week; Daily keeps one email per day.
  A domain entry may set its own Frequency and WeekDay.
  The recovery workbook uses the email style (1.61): an Overview sheet with KPI tiles, recovery by license and sheet links,
  readable headers, AD domain and country columns, colored reasons and dates, print setup and a tenant or domain file name.
  The script parses under Windows PowerShell 5.1 again (1.65), so SmartInventory.cmd can resolve and start it.
  Section 08 (1.77) lists EXO user mailboxes convertible to shared mailboxes. The classification comes from
  MailboxSharedConversionEvidence.csv of the latest qualified prepared batch (DATA-POWERBI, at most 7 days old, normally
  the previous day because the Prepared build follows this run); it is never recomputed here. Licenses come from this
  run, and a Strong candidate whose owner signed in after the batch or is no longer found is shown as changed.
  The gain overlaps recovery candidates; the workbook adds a Shared conversion tab.
  A summary email already queued for the orchestrator report mail queue is reported as queued for scheduled delivery
  (1.78), no longer as pending or uncertain; the queue sends it and the gate still allows one email per period.
  When the prepared shared mailbox evidence is unavailable or unqualified, the warning gives the reason (1.79).
  When ReportMailCadence is configured, automatic tenant and domain reports use the common SmartInventory cadence.
  Graph calls retry a transient DNS failure (name resolution) instead of failing the user at once (1.82).
.VERSION
1.82
.REQUIREMENTS
    PowerShell 7+.
    Modules: SmartM365.Core; Microsoft.Graph.Authentication; Microsoft.Graph.Identity.DirectoryManagement; Microsoft.Graph.Users; Microsoft.Graph.Groups; ImportExcel for the report attachment.
    Minimum Graph application permissions: Directory.Read.All; User.Read.All; Group.Read.All.
    Conditional: Sites.Selected write is required only when SharePoint upload is enabled.
.NOTES
  Author: https://github.com/khda79/workplacecloudhub.com
     Version : 1.82
  PowerShell: PowerShell 7+
  Minimum application permissions: Directory.Read.All, User.Read.All, Group.Read.All
  Requires: Microsoft.Graph.Authentication
            Microsoft.Graph.Identity.DirectoryManagement
            Microsoft.Graph.Users
            Microsoft.Graph.Groups
            SmartM365.Core.psd1
#>

param(
    [string]$Tenant = 'test',
[string]$OutputPath,
  [switch]$Connect,
  [int]$TopUsers = 0,
  [switch]$FastSample,
  [switch]$ServicePlans,
  [string]$SkuNameCsvPath = $(Join-Path $PSScriptRoot 'Product names and service plan identifiers for licensing.csv'),
  [switch]$RequireSkuNameCsv,
  [switch]$InteractiveAuth,
  [switch]$SendLicenseSummaryEmailOnly,
  [ValidateSet('Administrators','Configured')][string]$ReportMailAudience,
  [string]$MailOnlyScratchPath,
  [string]$LicenseSummaryTestTo,
  [string]$LicenseSummaryTestDataPath,
  [switch]$ForceLicenseSummaryEmail,
  [string]$LicenseSummaryEmailDomain,
  [switch]$ForceAdCsvAnalysis,
    [int]$MaxItems = 0
)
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

# Defaults: enable RequireSkuNameCsv and ServicePlans unless explicitly set
if (-not $PSBoundParameters.ContainsKey('RequireSkuNameCsv')) { $RequireSkuNameCsv = $true }
if (-not $PSBoundParameters.ContainsKey('ServicePlans'))      { $ServicePlans      = $true }

# ==========================================================
# PowerShell 7 minimum
# ==========================================================
if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host "This script requires PowerShell 7 or later." -ForegroundColor Red
    Write-Host "Current PowerShell version: $($PSVersionTable.PSVersion)" -ForegroundColor Yellow
    exit 1
}

# Avoid PS function-capacity issues
$MaximumFunctionCount = 32768

# ==========================================================
# App-only authentication parameters (same app as other scripts)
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
$OrgDomain = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'OrgDomain' -DefaultValue 'contoso.onmicrosoft.com'

# ==========================================================
# Import SmartM365.Core module (psd1)
# ==========================================================
$modulePath = & { $d = $PSScriptRoot; while ($d) { $p = Join-Path $d 'Modules\SmartM365.Core\SmartM365.Core.psd1'; if (Test-Path -LiteralPath $p) { return $p }; $parent = Split-Path -Path $d -Parent; if ($parent -eq $d) { break }; $d = $parent }; throw 'SmartM365.Core module not found.' }
try {
    Import-Module -Name $modulePath -MinimumVersion '1.0.132' -ErrorAction Stop
} catch {
    Write-Host "Failed to import SmartM365.Core module from '$modulePath' : $_" -ForegroundColor Red
    exit 1
}

function Get-PrimarySmtpAddress {
    param([Parameter(Mandatory=$true)]$User)

    # 1) Prefer the Exchange primary SMTP from proxyAddresses (uppercase 'SMTP:')
    if ($User.ProxyAddresses) {
        $pri = $User.ProxyAddresses |
            Where-Object { $_ -cmatch '^SMTP:' } |
            Select-Object -First 1

        if ($pri) {
            return (($pri -replace '^SMTP:', '').Trim())
        }
    }

    # 2) Fallback to Mail if present (can be blank or not primary, but better than secondary alias)
    if (-not [string]::IsNullOrWhiteSpace([string]$User.Mail)) {
        return ([string]$User.Mail).Trim()
    }

    # 3) Last resort: UPN
    if (-not [string]::IsNullOrWhiteSpace([string]$User.UserPrincipalName)) {
        return ([string]$User.UserPrincipalName).Trim()
    }

    return $null
}

# ---------------- Mapping loader (SKU + Plans) ----------------
# CSV columns supported:
#   Product_Display_Name, String_Id (SkuPartNumber), GUID (SkuId),
#   Service_Plan_Name, Service_Plan_Id, Service_Plans_Included_Friendly_Names
function Load-SkuNameMap {
  param([string]$Path)

  $mapSkuByPart = @{}  # String_Id (UPPER) -> Product_Display_Name
  $mapSkuById   = @{}  # [Guid] Sku GUID   -> Product_Display_Name
  $mapSvcByName = @{}  # unused for this CSV (kept for compatibility)
  $mapSvcById   = @{}  # [Guid] Service_Plan_Id -> FriendlyName (rebuilt)

  if (-not $Path -or -not (Test-Path -LiteralPath $Path)) {
    Write-Warning "SkuNameCsvPath not found: $Path"
    return @($mapSkuByPart,$mapSkuById,$mapSvcByName,$mapSvcById)
  }

  try {
    $rows = Import-Csv -Path $Path

    # Temp stores to align plan IDs with friendly names per product
    $planIdsBySkuId       = @{} # [Guid Sku] -> List[Guid] of Service_Plan_Id (unique, ordered)
    $friendlyListBySkuId  = @{} # [Guid Sku] -> List[string] of friendly names

    $nSkuP=0; $nSkuI=0; $nSvcI=0

    foreach ($r in $rows) {
      # ---- SKU mapping ----
      $prodName = $r.Product_Display_Name
      $skuPN    = $r.String_Id
      $skuIdTxt = $r.GUID

      if ($prodName -and $skuPN) {
        $key = $skuPN.ToUpper()
        if (-not $mapSkuByPart.ContainsKey($key)) { $mapSkuByPart[$key] = $prodName; $nSkuP++ }
      }
      $skuGuid = $null
      if ($prodName -and $skuIdTxt) {
        try { $skuGuid = [Guid]$skuIdTxt } catch { $skuGuid = $null }
        if ($skuGuid -and -not $mapSkuById.ContainsKey($skuGuid)) { $mapSkuById[$skuGuid] = $prodName; $nSkuI++ }
      }

      # ---- Plan IDs (one per line) ----
      $planIdTxt = $r.Service_Plan_Id
      if ($skuGuid -and $planIdTxt) {
        try { $planGuid = [Guid]$planIdTxt } catch { $planGuid = $null }
        if ($planGuid) {
          if (-not $planIdsBySkuId.ContainsKey($skuGuid)) {
            $planIdsBySkuId[$skuGuid] = New-Object System.Collections.Generic.List[System.Guid]
          }
          if (-not $planIdsBySkuId[$skuGuid].Contains($planGuid)) {
            $planIdsBySkuId[$skuGuid].Add($planGuid) | Out-Null
          }
        }
      }

      # ---- Friendly list per product (aggregated) ----
      $agg = $r.Service_Plans_Included_Friendly_Names
      if ($skuGuid -and $agg -and -not $friendlyListBySkuId.ContainsKey($skuGuid)) {
        $parts = @()
        foreach ($p in ($agg -split '[;,\|]')) {
          $t = ($p -as [string]).Trim()
          if ($t) { $parts += $t }
        }
        $friendlyListBySkuId[$skuGuid] = $parts
      }
    }

    # ---- Build PlanId -> FriendlyName by index alignment when counts match ----
    foreach ($skuKey in $planIdsBySkuId.Keys) {
      $ids = $planIdsBySkuId[$skuKey]
      $friendly = $friendlyListBySkuId[$skuKey]
      if ($ids -and $friendly -and $ids.Count -eq $friendly.Count) {
        for ($i=0; $i -lt $ids.Count; $i++) {
          $planIdToMap = $ids[$i]
          $fn = $friendly[$i]
          if ($planIdToMap -and $fn -and -not $mapSvcById.ContainsKey($planIdToMap)) {
            $mapSvcById[$planIdToMap] = $fn
            $nSvcI++
          }
        }
      }
    }

    Write-Host ("SKU/Service mapping loaded: SKU(byPart)={0}, SKU(byId)={1}, Svc(byId)={2}" -f $nSkuP,$nSkuI,$nSvcI)
  } catch {
    Write-Warning "Failed to parse CSV mapping: $($_.Exception.Message)"
  }

  return @($mapSkuByPart,$mapSkuById,$mapSvcByName,$mapSvcById)
}

function Get-SkuDisplayName {
  param([Guid]$SkuId,[string]$SkuPartNumber,[hashtable]$MapByPart,[hashtable]$MapById)
  if ($SkuId -and $MapById -and $MapById.ContainsKey($SkuId)) { return $MapById[$SkuId] }
  if ($SkuPartNumber) { $key=$SkuPartNumber.ToUpper(); if ($MapByPart -and $MapByPart.ContainsKey($key)) { return $MapByPart[$key] } }
  return $SkuPartNumber
}

function Get-ServiceFriendly {
  param([string]$PlanName,[Guid]$PlanId,[hashtable]$ByName,[hashtable]$ById)
  if ($PlanId -and $ById -and $ById.ContainsKey($PlanId)) { return $ById[$PlanId] }
  return $PlanName
}

# ---------------- Robust helpers ----------------
function Invoke-GraphWithRetry {
  [CmdletBinding()]
  param([Parameter(Mandatory)][scriptblock]$ScriptBlock,[int]$MaxRetries=6,[int]$BaseDelaySeconds=2)
  $attempt=0
  while ($true) {
    try { return & $ScriptBlock } catch {
      $attempt++; $msg=$_.Exception.Message
      # Get-Mg* errors carry the status in ResponseStatusCode or only in the message (InternalServerError).
      $statusCode=Get-SmartM365GraphErrorStatusCode -ErrorRecord $_
      # A short DNS outage on the collection host surfaces as 'No such host is known' (2026-12-16: 27 users lost in 17 s).
      $nameResolutionFailure=$false
      for ($cause=$_.Exception; $null -ne $cause; $cause=$cause.InnerException) {
        if (($cause -is [Net.Sockets.SocketException] -and $cause.SocketErrorCode -in 'HostNotFound','TryAgain','NoData') -or $cause.Message -match '(?i)No such host is known|Temporary failure in name resolution|The requested name is valid, but no data of the requested type was found|Name or service not known') { $nameResolutionFailure=$true; break }
      }
      $isTransient=$statusCode -notin @(401,403) -and ($nameResolutionFailure -or $statusCode -in @(408,409,429,500,502,503,504) -or $msg -match '(?i)throttl|TooManyRequests|temporarily unavailable|timeout|timed out|An error occurred while sending the request|connection (?:was )?(?:reset|closed|aborted|forcibly closed)')
      if (-not $isTransient) { throw }
      if ($attempt -ge $MaxRetries) { throw "Max retry attempts reached: $msg" }
      $retryAfter=$null; try {
        if ($_.Exception.Response -and $_.Exception.Response.Headers) { $retryAfter = @($_.Exception.Response.Headers.GetValues('Retry-After') | Select-Object -First 1)[0] }
        elseif ($_.Exception.Data['Retry-After']) { $retryAfter = $_.Exception.Data['Retry-After'] }
      } catch {}
      $retrySeconds=0
      if ($retryAfter -and [int]::TryParse([string]$retryAfter,[ref]$retrySeconds) -and $retrySeconds -gt 0) { $delay=[Math]::Min(300,$retrySeconds) } else { $delay=[math]::Min(60, ($BaseDelaySeconds * [math]::Pow(2, $attempt))) }
      Write-Warning ("Graph throttled/unavailable (attempt {0}/{1}). Sleeping {2}s. Error: {3}" -f $attempt,$MaxRetries,$delay,$msg)
      Start-Sleep -Seconds $delay
    }
  }
}

# True when an error (or one of its inner exceptions) is a Graph 404 / Request_ResourceNotFound.
function Test-LicensesGraphNotFound {
  param([Parameter(Mandatory)]$ErrorRecord)
  $exception = if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
  while ($exception) {
    $status = $null
    try { if ($exception.PSObject.Properties['ResponseStatusCode']) { $status = [int]$exception.ResponseStatusCode } } catch { $status = $null }
    try { if ($null -eq $status -and $exception.Response) { $status = [int]$exception.Response.StatusCode } } catch { $status = $null }
    if ($status -eq 404 -or [string]$exception.Message -match 'Request_ResourceNotFound|Status:\s*404\b') { return $true }
    $exception = $exception.InnerException
  }
  return $false
}

# Classifies a failed user. Only a 404 on the license details, confirmed by a direct directory lookup,
# counts as a user deleted during collection; its assignment paths are removed. Anything else is a failure.
function Register-LicensesUserFailure {
  param(
    [Parameter(Mandatory)]$ErrorRecord,
    [Parameter(Mandatory)][string]$UserId,
    [Parameter(Mandatory)][bool]$LicenseDetailStage,
    [Parameter(Mandatory)][AllowEmptyCollection()][System.Collections.Generic.List[object]]$AssignmentPaths,
    [Parameter(Mandatory)][int]$AssignmentPathCountBefore,
    [Parameter(Mandatory)][hashtable]$State
  )
  if ($LicenseDetailStage -and -not [string]::IsNullOrWhiteSpace($UserId) -and (Test-LicensesGraphNotFound -ErrorRecord $ErrorRecord)) {
    $confirmed = $false
    try {
      $null = Invoke-GraphWithRetry { Get-MgUser -UserId $UserId -Property 'Id' -ErrorAction Stop }
      WriteLog -Message ("License details returned 404 but user {0} still exists; the user counts as a resolution failure." -f $UserId) 'ERROR'
    }
    catch {
      if (Test-LicensesGraphNotFound -ErrorRecord $_) { $confirmed = $true }
      else { WriteLog -Message ("Deletion of user {0} could not be confirmed: {1}" -f $UserId, $_.Exception.Message) 'ERROR' }
    }
    if ($confirmed) {
      while ($AssignmentPaths.Count -gt $AssignmentPathCountBefore) { $AssignmentPaths.RemoveAt($AssignmentPaths.Count - 1) }
      $State.UsersDeletedDuringCollection = [int]$State.UsersDeletedDuringCollection + 1
      WriteLog -Message ("User {0} was deleted from the directory during collection and is excluded from the licensing CSVs." -f $UserId) 'WARNING'
      return 'Deleted'
    }
  }
  $State.UserResolutionFailures = [int]$State.UserResolutionFailures + 1
  return 'Failure'
}

# Stops publication on any unresolved user, or when more users were deleted than the configured limit.
function Assert-LicensesUserResolution {
  param(
    [Parameter(Mandatory)][hashtable]$State,
    [Parameter(Mandatory)][int]$ListedUsers,
    [int]$MaxDeletedCount = 100,
    [double]$MaxDeletedPercent = 1
  )
  if ([int]$State.UserResolutionFailures -gt 0) {
    throw "License collection is incomplete: $([int]$State.UserResolutionFailures) user(s) could not be resolved. Current CSV publication is stopped."
  }
  $deleted = [int]$State.UsersDeletedDuringCollection
  if ($deleted -eq 0) { return $null }
  $limit = [int][math]::Min([math]::Max(0, $MaxDeletedCount), [math]::Ceiling([math]::Max(0, $ListedUsers) * [math]::Max(0, $MaxDeletedPercent) / 100.0))
  if ($deleted -gt $limit) {
    throw "License collection is incomplete: $deleted user(s) were deleted during collection, above the limit of $limit; a mass deletion needs review. Current CSV publication is stopped."
  }
  WriteLog -Message ("Users deleted during collection: {0} of {1} listed (limit {2}); they are excluded from the licensing CSVs." -f $deleted, $ListedUsers, $limit) 'WARNING'
  return ('UsersDeletedDuringCollection={0}' -f $deleted)
}

function Ensure-GraphModules {
  [CmdletBinding()]
  param()

  $requiredModules = @(
    'Microsoft.Graph.Authentication',
    'Microsoft.Graph.Identity.DirectoryManagement',
    'Microsoft.Graph.Users',
    'Microsoft.Graph.Groups'
  )

  foreach ($moduleName in $requiredModules) {
    $module = Get-Module -ListAvailable -Name $moduleName |
      Sort-Object Version -Descending |
      Select-Object -First 1

    if (-not $module) {
      throw "Required Microsoft Graph module '$moduleName' is not installed. Install it with: Install-Module $moduleName -Scope CurrentUser"
    }

    Import-Module $moduleName -ErrorAction Stop | Out-Null
  }
}

function Get-InnerExceptionSummary {
  param([System.Exception]$Exception)

  $innerMessages = New-Object System.Collections.Generic.List[string]
  $inner = if ($Exception) { $Exception.InnerException } else { $null }
  while ($null -ne $inner) {
    if (-not [string]::IsNullOrWhiteSpace($inner.Message)) {
      $innerMessages.Add($inner.Message) | Out-Null
    }
    $inner = $inner.InnerException
  }

  return ($innerMessages -join " | ")
}

function Get-GeneratedCsvSummary {
  $paths = @()
  if ($global:csvGeneratedPaths) {
    $paths = @($global:csvGeneratedPaths | Sort-Object -Unique)
  }

  if ($paths.Count -eq 0) {
    return ""
  }

  return ($paths | ForEach-Object { [System.IO.Path]::GetFileName($_) }) -join "; "
}

function Remove-LegacyDetailedServicePlansExport {
  [CmdletBinding(SupportsShouldProcess)]
  param(
    [Parameter(Mandatory)][string]$CurrentOutputPath,
    [Parameter(Mandatory)][string]$LatestOutputPath
  )

  if (Test-SmartM365MaxItemsMode) {
    WriteLog -Message "Legacy detailed ServicePlans retirement skipped during MaxItems validation." "INFO"
    return
  }

  $legacyFileName = "M365_Licenses_ServicePlans_Detailed.csv"
  if (-not $PSCmdlet.ShouldProcess($legacyFileName, 'Retire legacy detailed ServicePlans export after compact publication')) {
    return
  }

  $legacyLatestPath = Join-Path -Path $LatestOutputPath -ChildPath $legacyFileName

  $collectorPolicy=Get-Variable SmartM365CollectorUploadPolicies -Scope Global -ValueOnly -ErrorAction SilentlyContinue
  if ($global:EnableSharePointUpload -and (-not $collectorPolicy -or (Test-SmartM365CollectorUploadEnabled -Category DataLast -Policies $collectorPolicy -RunEnabled $true))) {
    $removedFromSharePoint = Remove-SmartM365SharePointFile -LocalFilePath $legacyLatestPath
    if (-not $removedFromSharePoint) {
      WriteLog -Message "Legacy detailed ServicePlans SharePoint file could not be confirmed as removed." "WARN"
    }
  }

  $legacyPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
  [void]$legacyPaths.Add((Join-Path -Path $CurrentOutputPath -ChildPath $legacyFileName))
  [void]$legacyPaths.Add($legacyLatestPath)

  foreach ($legacyPath in $legacyPaths) {
    if (-not (Test-Path -LiteralPath $legacyPath)) {
      continue
    }

    try {
      Remove-Item -LiteralPath $legacyPath -Force -ErrorAction Stop
      WriteLog -Message ("Legacy detailed ServicePlans CSV removed: {0}" -f $legacyPath) "INFO"
    }
    catch {
      throw ("Failed to remove legacy detailed ServicePlans CSV '{0}': {1}" -f $legacyPath, $_.Exception.Message)
    }
  }

  WriteLog -Message "Legacy export M365_Licenses_ServicePlans_Detailed.csv is disabled." "INFO"
}
function Send-LicensesInventoryErrorNotification {
  param(
    [Parameter(Mandatory)]$ErrorRecord,
    [string]$Operation,
    [string]$OutputPath
  )

  try {
    $exception = $ErrorRecord.Exception
    $scriptName = [System.IO.Path]::GetFileName($PSCommandPath)
    $errorContext = @(
      "Script: $scriptName"
      "Tenant/Organization: $OrgDomain"
      "Operation: $Operation"
      "Error: $($exception.Message)"
      "Output path: $OutputPath"
    ) -join "`n"

    $helpUrl = "https://chat.openai.com/?q={0}" -f [System.Uri]::EscapeDataString("Help troubleshoot this SmartM365 M365 licenses inventory error:`n$errorContext")
    $facts = @{
      "Script name"         = $scriptName
      "Tenant/Organization" = $OrgDomain
      "Failed operation"    = $Operation
      "Exception message"   = $exception.Message
      "Inner exception"     = Get-InnerExceptionSummary -Exception $exception
      "Log path"            = $global:LogTextFile
      "Transcript path"     = $global:logTranscriptFile
      "Output path"         = $OutputPath
      "Generated CSV files" = Get-GeneratedCsvSummary
    }

    Send-SmartM365TeamsNotification `
      -Title "SmartM365 M365 licenses inventory failed" `
      -Message "A terminal error occurred in Microsoft 365 licenses inventory." `
      -Level "ERROR" `
      -Channel "Alerts" `
      -Facts $facts `
      -HelpUrl $helpUrl | Out-Null
  }
  catch {
    WriteLog -Message ("Failed to send Teams error notification: {0}" -f $_.Exception.Message) "ERROR"
  }
}

function Send-LicensesInventorySuccessNotification {
  param(
    [int]$UsersProcessed,
    [int]$UserLicenseRows,
    [int]$ServicePlanRows,
    [int]$TenantSkuRows,
    [int]$GroupRows,
    [int]$UsersDeletedDuringCollection = 0,
    [string]$OutputPath
  )

  try {
    $scriptName = [System.IO.Path]::GetFileName($PSCommandPath)
    $resultSummary = "Microsoft 365 licenses inventory completed without error. Users processed: {0}; user license rows: {1}; service plan rows: {2}; tenant SKUs: {3}; groups: {4}; users deleted during collection (excluded): {5}." -f $UsersProcessed, $UserLicenseRows, $ServicePlanRows, $TenantSkuRows, $GroupRows, $UsersDeletedDuringCollection
    $facts = @{
      "Script name"         = $scriptName
      "Tenant/Organization" = $OrgDomain
      "Users processed"     = $UsersProcessed
      "User license rows"   = $UserLicenseRows
      "Service plan rows"   = $ServicePlanRows
      "Tenant SKU rows"     = $TenantSkuRows
      "Group rows"          = $GroupRows
      "Users deleted during collection" = $UsersDeletedDuringCollection
      "Output path"         = $OutputPath
      "Generated CSV files" = Get-GeneratedCsvSummary
      "Log path"            = $global:LogTextFile
      "Transcript path"     = $global:logTranscriptFile
    }

    Send-SmartM365TeamsNotification `
      -Title "SmartM365 M365 licenses inventory success" `
      -Message $resultSummary `
      -Level "SUCCESS" `
      -Channel "Infos" `
      -ResultSummary $resultSummary `
      -Facts $facts | Out-Null
  }
  catch {
    WriteLog -Message ("Failed to send Teams completion notification: {0}" -f $_.Exception.Message) "WARN"
  }
}

function Get-LicensesSuiteProduct {
  param([AllowNull()][string]$SkuId, [AllowNull()][string]$SkuPartNumber)
  # Suites by part number, plus EEA and no-Teams editions by SkuId GUID (Microsoft product names and service plan identifiers CSV).
  # Unattended licenses are not user suites and stay out.
  $part = ([string]$SkuPartNumber).Trim().ToUpperInvariant()
  $id = ([string]$SkuId).Trim().ToLowerInvariant()
  if ($part -in @('M365_F1','M365_F1_COMM') -or $id -in @('0666269f-b167-4c5b-a76f-fc574f2b1118')) { return 'Microsoft 365 F1' }
  if ($part -eq 'SPE_F1' -or $id -in @('f7ee79a7-7aec-4ca4-9fb9-34d6b930ad87')) { return 'Microsoft 365 F3' }
  if ($part -eq 'SPE_E3' -or $id -in @('dcf0408c-aaec-446c-afd4-43e3683943ea','c2fe850d-fbbb-4858-b67d-bd0c6e746da3','602e6573-55a3-46b1-a1a0-cc267991501a')) { return 'Microsoft 365 E3' }
  if ($part -eq 'SPE_E5' -or $id -in @('18a4bd3f-0b5b-4887-b04f-61dd0ee15f5e','3271cf8e-2be5-4a09-a549-70fd05baaa17','1e988bf3-8b7c-4731-bec0-4e2a2946600c',
      '6ee4114a-9b2d-4577-9e7a-49fa43d222d3','90277bc7-a6fe-4181-99d8-712b08b8d32b','a640eead-25f6-4bec-97e3-23cfd382d7c2')) { return 'Microsoft 365 E5' }
  return ''
}

function Get-LicensesFocusedSummaryRows {
  param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$TenantRows)

  $products = @(
    @{ Name = 'Microsoft 365 F1'; PartNumbers = @('M365_F1', 'M365_F1_COMM') }
    @{ Name = 'Microsoft 365 F3'; PartNumbers = @('SPE_F1') }
    @{ Name = 'Microsoft 365 E3'; PartNumbers = @('SPE_E3') }
    @{ Name = 'Microsoft 365 E5'; PartNumbers = @('SPE_E5') }
  )
  foreach ($product in $products) {
    $enabled = [long]0
    $consumed = [long]0
    $found = $false
    foreach ($tenantRow in $TenantRows) {
      if ((Get-LicensesSuiteProduct -SkuId (Get-LicensesOptionalProperty $tenantRow 'Id') -SkuPartNumber $tenantRow.TenantSkuPartNumber) -ne $product.Name) { continue }
      if ($null -eq $tenantRow.TenantPrepaidEnabled -or $null -eq $tenantRow.TenantConsumedUnits) {
        throw "License counts are unavailable for SKU '$($tenantRow.TenantSkuPartNumber)'."
      }
      $found = $true
      $enabled += [long]$tenantRow.TenantPrepaidEnabled
      $consumed += [long]$tenantRow.TenantConsumedUnits
    }
    [pscustomobject]@{
      Product = $product.Name
      Enabled = $enabled
      Consumed = $consumed
      Subscribed = $found
    }
  }
}

function Get-LicensesOtherProduct {
  param([AllowNull()][string]$SkuPartNumber)
  $sku = ([string]$SkuPartNumber).Trim()
  if ($sku -in @('Microsoft_365_Copilot','M365_COPILOT')) { return 'Microsoft 365 Copilot' }
  if ($sku -match '^(DYN365_|DYNAMICS_365_)' -and $sku -notmatch '(SANDBOX|TRIAL|PREVIEW|VIRAL|FREE|DEMO|TEST)') { return 'Dynamics 365' }
  if ($sku -in @('POWER_BI_PRO','PBI_PREMIUM_PER_USER')) { return 'Power BI' }
  return ''
}

function Get-LicensesAdditionalOverviewRows {
  param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$TenantRows)

  $totals = @{}
  foreach ($name in @('Microsoft 365 Copilot','Dynamics 365','Power BI')) {
    $totals[$name] = @{ Enabled=[long]0; Consumed=[long]0; Subscribed=$false }
  }
  foreach ($tenantRow in $TenantRows) {
    $sku = ([string]$tenantRow.TenantSkuPartNumber).Trim()
    $name = Get-LicensesOtherProduct -SkuPartNumber $sku
    if (-not $name) { continue }
    if ($null -eq $tenantRow.TenantPrepaidEnabled -or $null -eq $tenantRow.TenantConsumedUnits) {
      throw "License counts are unavailable for SKU '$sku'."
    }
    $totals[$name].Enabled += [long]$tenantRow.TenantPrepaidEnabled
    $totals[$name].Consumed += [long]$tenantRow.TenantConsumedUnits
    $totals[$name].Subscribed = $true
  }
  foreach ($name in @('Microsoft 365 Copilot','Dynamics 365','Power BI')) {
    [pscustomobject]@{ Product=$name; Enabled=$totals[$name].Enabled; Consumed=$totals[$name].Consumed; Subscribed=$totals[$name].Subscribed }
  }
}

function New-LicensesOverviewCardHtml {
  param([Parameter(Mandatory)]$Row, [int]$Width, [Parameter(Mandatory)][string]$Accent)
  $label = [System.Net.WebUtility]::HtmlEncode(([string]$Row.Product).Replace('Microsoft 365 ',''))
  $percent = if ([long]$Row.Enabled -gt 0) {
    (([decimal]$Row.Consumed * 100 / [decimal]$Row.Enabled).ToString('0.#', [Globalization.CultureInfo]::InvariantCulture) + '%')
  } else { 'N/A' }
  $status = if ($Row.Subscribed) { 'License utilization' } else { 'Not subscribed' }
  return '<td width="{0}%" style="width:{0}%;padding:5px;vertical-align:top;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="width:100%;background:#ffffff;border:1px solid #dce6ed;border-top:4px solid {1};"><tr><td style="padding:12px 10px;"><div style="font-size:12px;line-height:17px;font-weight:700;color:#334155;">{2}</div><div style="margin-top:6px;font-size:26px;line-height:30px;font-weight:700;color:{1};">{3}</div><div style="font-size:10px;line-height:14px;color:#64748b;">{4}</div><div style="margin-top:8px;font-size:12px;line-height:17px;color:#334155;"><strong>{5}</strong> used of <strong>{6}</strong> enabled</div></td></tr></table></td>' -f `
    $Width,$Accent,$label,$percent,$status,$Row.Consumed,$Row.Enabled
}

function ConvertTo-LicensesActivityDate {
  param([AllowNull()]$Value)
  $valueText = ([string]$Value).Trim()
  if (-not $valueText) { return $null }
  $adDate = [datetime]::MinValue
  if ([datetime]::TryParseExact($valueText, [string[]]@('dd/MM/yyyy HH:mm:ss','dd/MM/yyyy H:mm:ss'),
      [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$adDate)) {
    return $adDate.Date
  }
  $parsed = [datetimeoffset]::MinValue
  if ([datetimeoffset]::TryParse($valueText, [Globalization.CultureInfo]::InvariantCulture,
      [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsed)) {
    return $parsed.UtcDateTime.Date
  }
  return $null
}

function ConvertTo-LicensesMailboxSizeGb {
  param([AllowNull()]$Value)
  $sizeText = ([string]$Value).Trim()
  if ($sizeText -notmatch '^\d+(?:[.,]\d+)?$') { return $null }
  $size = [decimal]0
  if ([decimal]::TryParse($sizeText.Replace(',','.'), [Globalization.NumberStyles]::AllowDecimalPoint,
      [Globalization.CultureInfo]::InvariantCulture, [ref]$size)) { return $size }
  return $null
}

function Get-LicensesQualifiedPartialAdCoverage {
  param([Parameter(Mandatory)]$Manifest, [Parameter(Mandatory)]$FileRecord)
  $adScope = 'CMDB:ad_users,ad_computers,ad_domains,ad_groups,ad_objects,ad_members'
  if ($Manifest.Producer -cne 'SmartM365-ActiveDirectory-Inventory.ps1' -or
      $Manifest.Status -cne 'Completed' -or $Manifest.Scope -cne $adScope -or
      $Manifest.ScopeQualification -cne 'ConsumerScope' -or $Manifest.Errors -ne 0 -or
      $Manifest.ConsumerScopeQualified -isnot [bool] -or -not $Manifest.ConsumerScopeQualified -or
      $Manifest.IsPartialInventory -isnot [bool] -or -not $Manifest.IsPartialInventory -or
      $Manifest.FullInventoryQualified -isnot [bool] -or $Manifest.FullInventoryQualified -or
      $FileRecord.File -cne 'AD_Users_AllDomains.csv' -or $FileRecord.Status -cne 'Success' -or
      $FileRecord.Errors -ne 0 -or $FileRecord.Scope -cne $adScope -or
      $FileRecord.IsPartialInventory -isnot [bool] -or -not $FileRecord.IsPartialInventory -or
      @($Manifest.RequiredFiles) -notcontains 'AD_Users_AllDomains.csv') {
    throw 'Partial AD producer/file identity, status or consumer scope is not qualified.'
  }
  $sets = @{}
  foreach ($coverage in @($Manifest.DomainCoverage, $FileRecord.DomainCoverage)) {
    if ($coverage.Kind -cne 'ADDomainCoverage' -or $coverage.Status -cne 'PartialAccepted' -or
        $coverage.Reason -cne 'NonBlockingDomainErrors') { throw 'Accepted AD domain coverage is missing.' }
    $current = @{}
    foreach ($field in @('ExpectedDomains','CollectedDomains','UnavailableDomains','NonBlockingDomainErrors')) {
      $set = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
      foreach ($domain in @($coverage.$field)) {
        if ($domain -isnot [string] -or $domain -notmatch '^[a-zA-Z0-9](?:[a-zA-Z0-9.-]*[a-zA-Z0-9])?$' -or
            -not $set.Add($domain)) { throw "Invalid or duplicate AD coverage domain: $field" }
      }
      $current[$field] = $set
    }
    if (-not $current.ExpectedDomains.Count -or -not $current.CollectedDomains.Count -or
        -not $current.UnavailableDomains.Count -or
        $current.CollectedDomains.Overlaps($current.UnavailableDomains) -or
        -not $current.UnavailableDomains.IsSubsetOf($current.NonBlockingDomainErrors)) {
      throw 'Partial AD domains are empty, overlapping or not explicitly tolerated.'
    }
    $union = [Collections.Generic.HashSet[string]]::new($current.CollectedDomains, [StringComparer]::OrdinalIgnoreCase)
    $union.UnionWith($current.UnavailableDomains)
    if (-not $union.SetEquals($current.ExpectedDomains)) { throw 'AD coverage does not account for every expected domain.' }
    if ($sets.Count) {
      foreach ($field in $current.Keys) {
        if (-not $sets[$field].SetEquals($current[$field])) { throw 'AD file and producer domain coverage differ.' }
      }
    }
    else { $sets = $current }
  }
  return $Manifest.DomainCoverage
}

# Write or read target of a DATA-LAST file of this run: its staged copy while Core staging is active.
function Get-LicensesPublicationPath {
  param([Parameter(Mandatory)][string]$Path,[switch]$Artifact)
  if (-not (Get-Command -Name Resolve-SmartM365SourcePublicationPath -ErrorAction SilentlyContinue)) { return $Path }
  return (Resolve-SmartM365SourcePublicationPath -Path $Path -Artifact:$Artifact)
}

function Get-LicensesCsvSource {
  param(
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)][string]$FileName,
    [Parameter(Mandatory)][string[]]$Columns,
    [Parameter(Mandatory)][datetime]$AsOfUtc,
    [string]$CollectorManifestName = '',
    [switch]$RequireFileReceipt,
    [switch]$RequireConsumerScope,
    [switch]$AllowQualifiedPartialAdScope,
    [AllowNull()]$CurrentRunPublication
  )
  $path = Join-Path -Path $Folder -ChildPath $FileName
  $canonicalPath = [IO.Path]::GetFullPath($path)
  $currentRunSource = $CurrentRunPublication -and $CollectorManifestName -ceq 'SmartInventory_SmartM365-Licences-Inventory.current.json.txt'
  if ($currentRunSource) {
    # A staged run has not promoted its CSVs yet: read the copy that its completion will promote.
    $stagedPath = Get-LicensesPublicationPath -Path $path
    if ($stagedPath -cne $path -and (Test-Path -LiteralPath $stagedPath -PathType Leaf)) { $path = $stagedPath }
  }
  $source = [pscustomobject]@{ Name=$FileName; Path=$path; Ready=$false; Reason=''; Date=''; ModifiedUtc=$null; Provenance='CSV only'; Forced=$false; PartialScopeAccepted=$false; DomainCoverage=$null; SHA256=''; ReceiptPath=''; ReceiptHash=''; Proof=$null }
  if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { $source.Reason='missing'; return $source }
  $item = Get-Item -LiteralPath $path
  $source.ModifiedUtc = $item.LastWriteTimeUtc
  $source.Date = $item.LastWriteTimeUtc.ToString('yyyy-MM-dd')
  $source.SHA256=(Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
  if ($item.LastWriteTimeUtc.Date -lt $AsOfUtc.Date.AddDays(-14)) { $source.Reason='older than 14 days'; return $source }
  $header = Get-Content -LiteralPath $path -TotalCount 1 -ErrorAction Stop
  $foundColumns = @($header.TrimStart([char]0xFEFF).Replace('"','').Split(','))
  foreach ($column in $Columns) {
    if ($column -notin $foundColumns) { $source.Reason="missing column: $column"; return $source }
  }
  # During the licensing run its own receipt is still Running: prove the file by this run's publication instead.
  if ($currentRunSource) {
    if (-not $CurrentRunPublication.Hashes.ContainsKey($canonicalPath)) { $source.Reason = 'file was not published by the current licensing run'; return $source }
    if ([string]$CurrentRunPublication.Hashes[$canonicalPath] -cne $source.SHA256) { $source.Reason = 'file hash differs from the current-run publication'; return $source }
    $source.Provenance = 'current run publication'
    $source.Proof = [pscustomobject]@{ RunId = [string]$CurrentRunPublication.RunId }
    if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -cne $source.SHA256) { $source.Reason='source changed during validation'; return $source }
    $source.Ready = $true
    return $source
  }
  if ($CollectorManifestName) {
    $manifestPath = Join-Path -Path $Folder -ChildPath $CollectorManifestName
    if (Test-Path -LiteralPath $manifestPath -PathType Leaf) {
      try {
        $manifestHash=(Get-FileHash -LiteralPath $manifestPath -Algorithm SHA256).Hash
        $manifest = Get-Content -LiteralPath $manifestPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        Assert-SmartM365SourcePublication -ReceiptPath $manifestPath -Proof $manifest
        $partialAdCoverage = $null
        if ($AllowQualifiedPartialAdScope -and $FileName -ceq 'AD_Users_AllDomains.csv' -and [bool]$manifest.IsPartialInventory) {
          try {
            $adFile = @($manifest.Files | Where-Object { $_.File -ceq $FileName })
            if ($adFile.Count -ne 1) { throw 'Exactly one AD file receipt is required.' }
            $partialAdCoverage = Get-LicensesQualifiedPartialAdCoverage -Manifest $manifest -FileRecord $adFile[0]
            if ($foundColumns -notcontains 'DomainName') { throw 'Partial AD CSV requires DomainName.' }
          }
          catch { $source.Reason = "collector receipt partial AD scope is not qualified: $($_.Exception.Message)"; return $source }
        }
        if ([string]$manifest.Status -ne 'Completed' -or ([bool]$manifest.IsPartialInventory -and -not $partialAdCoverage)) {
          $source.Reason = "collector receipt is $($manifest.Status) or partial"
          return $source
        }
        if ($RequireConsumerScope -and -not [bool]$manifest.ConsumerScopeQualified) {
          $source.Reason = 'collector receipt does not qualify the consumer scope'
          return $source
        }
        $fileReceipts = @($manifest.Files | Where-Object { [string]$_.File -eq $FileName })
        if (($RequireFileReceipt -or $manifest.PSObject.Properties['PublicationProtocol']) -and $fileReceipts.Count -eq 0) {
          $source.Reason = 'file missing from collector receipt'
          return $source
        }
        if ($fileReceipts.Count -gt 1 -or ($fileReceipts.Count -eq 1 -and
            ([string]$fileReceipts[0].Status -ne 'Success' -or ([bool]$fileReceipts[0].IsPartialInventory -and -not $partialAdCoverage)))) {
          $source.Reason = 'file receipt is not a single successful complete export'
          return $source
        }
        if ($RequireFileReceipt -or $partialAdCoverage -or $manifest.PSObject.Properties['PublicationProtocol']) {
          if (-not [string]$fileReceipts[0].SHA256 -or
              (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne [string]$fileReceipts[0].SHA256) {
            $source.Reason = 'file hash differs from collector receipt'
            return $source
          }
        }
        $source.Provenance = 'collector completed'
        if ($partialAdCoverage) {
          $source.PartialScopeAccepted = $true
          $source.DomainCoverage = $partialAdCoverage
          $source.Reason = 'Qualified partial AD scope: {0}/{1} domains collected; tolerated unavailable domains: {2}. Full inventory coverage is not qualified.' -f
            @($partialAdCoverage.CollectedDomains).Count, @($partialAdCoverage.ExpectedDomains).Count, (@($partialAdCoverage.UnavailableDomains) -join ', ')
          $source.Provenance = $source.Reason
        }
        $source.ReceiptPath=$manifestPath
        $source.ReceiptHash=$manifestHash
        if ((Get-FileHash -LiteralPath $manifestPath -Algorithm SHA256).Hash -cne $manifestHash) { throw 'collector receipt changed during validation' }
        $source.Proof=$manifest
      }
      catch { $source.Reason='collector receipt is unreadable'; return $source }
    }
    elseif ($RequireFileReceipt) { $source.Reason='collector receipt is missing'; return $source }
  }
  if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -cne $source.SHA256) { $source.Reason='source changed during validation'; return $source }
  $source.Ready = $true
  return $source
}

function Import-LicensesSourceCsv {
  param([Parameter(Mandatory)]$Source)
  if ($Source.ReceiptPath) {
    Assert-SmartM365SourcePublication -ReceiptPath $Source.ReceiptPath -Proof $Source.Proof
    if ((Get-FileHash -LiteralPath $Source.ReceiptPath).Hash -cne $Source.ReceiptHash) { throw 'collector receipt changed during read' }
  }
  if ((Get-FileHash -LiteralPath $Source.Path).Hash -cne $Source.SHA256) { throw 'source changed before read' }
  $data=@(Import-Csv -LiteralPath $Source.Path -ErrorAction Stop)
  if ((Get-FileHash -LiteralPath $Source.Path).Hash -cne $Source.SHA256) { throw 'source changed during read' }
  if ($Source.ReceiptPath) {
    Assert-SmartM365SourcePublication -ReceiptPath $Source.ReceiptPath -Proof $Source.Proof
    if ((Get-FileHash -LiteralPath $Source.ReceiptPath).Hash -cne $Source.ReceiptHash) { throw 'collector receipt changed during read' }
  }
  return $data
}

# One verified read per source when the same rows feed the tenant view and every AD domain view.
function Import-LicensesSourceCsvCached {
  param([Parameter(Mandatory)]$Source, [AllowNull()][hashtable]$Cache)
  if ($null -eq $Cache) { return (Import-LicensesSourceCsv -Source $Source) }
  if (-not $Cache.ContainsKey($Source.Path)) { $Cache[$Source.Path] = @(Import-LicensesSourceCsv -Source $Source) }
  return $Cache[$Source.Path]
}

function Read-LicensesIndexedSource {
  param(
    [Parameter(Mandatory)]$Source,
    [Parameter(Mandatory)][string]$ExpectedTenantKey,
    [Parameter(Mandatory)][string]$KeyColumn,
    [Parameter(Mandatory)][System.Collections.IDictionary]$WantedKeys,
    [Parameter(Mandatory)][datetime]$AsOfUtc,
    [string]$RefreshColumn,
    [string]$PeriodColumn,
    [string]$ExpectedPeriod
  )
  $index = @{}
  $duplicates = @{}
  $refreshDate = $null
  if (-not $Source.Ready) { return [pscustomobject]@{ Ready=$false; Rows=$index; Duplicates=$duplicates; Source=$Source } }
  try {
    foreach ($row in (Import-LicensesSourceCsv -Source $Source)) {
      if ([string]$row.TenantKey -ine $ExpectedTenantKey) { throw 'another tenant is present' }
      if ($PeriodColumn -and ([string]$row.$PeriodColumn).Trim() -ne $ExpectedPeriod) { throw 'unexpected report period' }
      if ($RefreshColumn) {
        $rowDate = ConvertTo-LicensesActivityDate $row.$RefreshColumn
        if ($null -eq $rowDate -or $rowDate -lt $AsOfUtc.Date.AddDays(-14)) { throw 'report refresh date is missing or older than 14 days' }
        if ($null -eq $refreshDate) { $refreshDate = $rowDate }
        elseif ($refreshDate -ne $rowDate) { throw 'mixed report refresh dates' }
      }
      $key = ([string]$row.$KeyColumn).Trim().ToLowerInvariant()
      if (-not $key -or -not $WantedKeys.Contains($key)) { continue }
      if ($index.ContainsKey($key)) { $duplicates[$key] = $true; continue }
      $index[$key] = $row
    }
    if ($RefreshColumn -and $null -eq $refreshDate) { throw 'empty report' }
    if ($refreshDate) { $Source.Date = $refreshDate.ToString('yyyy-MM-dd') }
  }
  catch {
    $Source.Ready = $false
    $Source.Reason = $_.Exception.Message
    $index = @{}
    $duplicates = @{}
  }
  return [pscustomobject]@{ Ready=$Source.Ready; Rows=$index; Duplicates=$duplicates; Source=$Source }
}

function Get-LicensesMailboxGapSummary {
  param(
    [Parameter(Mandatory)]$MailboxSource,
    [Parameter(Mandatory)]$OnPremSource,
    [Parameter(Mandatory)]$ActiveSource,
    [Parameter(Mandatory)][string]$ExpectedTenantKey,
    [Parameter(Mandatory)][System.Collections.IDictionary]$TargetSuitesByUser,
    [Parameter(Mandatory)][System.Collections.IDictionary]$AllSkusByUser,
    # Entra IDs of one AD domain; rows without an Entra ID cannot be attributed and stay in the tenant view only.
    [AllowNull()][System.Collections.IDictionary]$ScopeUserIds,
    [AllowNull()][hashtable]$ReadCache
  )

  $userMailboxes = [pscustomobject]@{ Available=$false; Universe=0; Total=0; OtherSkus=0; NoSkus=0; Unknown=0; EntraEnabled=0; EntraDisabled=0; EntraStateUnknown=0; EntraStateAvailable=$false; EntraStateReason=''; Reason='' }
  $noUserMailbox = [pscustomobject]@{ Available=$false; Universe=0; Total=0; OtherSkus=0; NoSkus=0; MemberEnabled=0; MemberDisabled=0; Guests=0; Unknown=0; Members=@{}; Reason='' }
  if (-not $MailboxSource.Ready) {
    $userMailboxes.Reason = [string]$MailboxSource.Reason
    $noUserMailbox.Reason = [string]$MailboxSource.Reason
    return [pscustomobject]@{ UserMailboxes=$userMailboxes; NoUserMailbox=$noUserMailbox }
  }

  $mailboxTypes = @{}
  $duplicateMailboxIds = @{}
  $unqualifiedUserMailboxIds = @{}
  $userMailboxCandidateIds = @{}
  $unjoinedMailboxRows = 0
  try {
    foreach ($row in (Import-LicensesSourceCsvCached -Source $MailboxSource -Cache $ReadCache)) {
      if ([string]$row.TenantKey -ine $ExpectedTenantKey) { throw 'another tenant is present' }
      $id = ([string]$row.ExternalDirectoryObjectId).Trim().ToLowerInvariant()
      $kind = ([string]$row.RecipientTypeDetails).Trim()
      $observed = ([string]$row.NativeIdentityStatus).Trim() -eq 'Observed'
      if (-not $id) {
        $unjoinedMailboxRows++
        if ($kind -eq 'UserMailbox' -and $null -eq $ScopeUserIds) { $userMailboxes.Unknown++ }
        continue
      }
      if ($mailboxTypes.ContainsKey($id)) {
        $duplicateMailboxIds[$id] = $true
        if ($kind -eq 'UserMailbox' -or $mailboxTypes[$id] -eq 'UserMailbox') { $unqualifiedUserMailboxIds[$id] = $true }
        continue
      }
      $mailboxTypes[$id] = if ($observed -and $kind) { $kind } else { 'Unknown' }
      if ((-not $observed -or -not $kind) -and $kind -eq 'UserMailbox' -and
          -not $TargetSuitesByUser.ContainsKey($id)) { $unqualifiedUserMailboxIds[$id] = $true }
    }
    foreach ($id in $mailboxTypes.Keys) {
      if ($null -ne $ScopeUserIds -and -not $ScopeUserIds.Contains($id)) { continue }
      if ($duplicateMailboxIds.ContainsKey($id) -or $mailboxTypes[$id] -eq 'Unknown') {
        if (-not $TargetSuitesByUser.ContainsKey($id) -and $unqualifiedUserMailboxIds.ContainsKey($id)) { $userMailboxes.Unknown++ }
        continue
      }
      if ($mailboxTypes[$id] -ne 'UserMailbox') { continue }
      $userMailboxes.Universe++
      if ($TargetSuitesByUser.ContainsKey($id)) { continue }
      $userMailboxes.Total++
      $userMailboxCandidateIds[$id] = $true
      if ($AllSkusByUser.ContainsKey($id)) { $userMailboxes.OtherSkus++ }
      else { $userMailboxes.NoSkus++ }
    }
    $userMailboxes.Available = $true
  }
  catch { $userMailboxes.Reason=$_.Exception.Message; $noUserMailbox.Reason=$_.Exception.Message; return [pscustomobject]@{ UserMailboxes=$userMailboxes; NoUserMailbox=$noUserMailbox } }

  $accounts = @{}
  $duplicateAccounts = @{}
  $activeReadError = ''
  if ($ActiveSource.Ready) {
    try {
      $accountRows = 0
      foreach ($row in (Import-LicensesSourceCsvCached -Source $ActiveSource -Cache $ReadCache)) {
        $accountRows++
        if (-not $row.PSObject.Properties['UserType']) { throw 'missing UserType column' }
        if ([string]$row.TenantKey -ine $ExpectedTenantKey) { throw 'another tenant is present' }
        $id = ([string]$row.'Object Id').Trim().ToLowerInvariant()
        if (-not $id) { if ($null -eq $ScopeUserIds) { $noUserMailbox.Unknown++ }; continue }
        if ($accounts.ContainsKey($id)) { $duplicateAccounts[$id] = $true; continue }
        $accounts[$id] = $row
      }
      if ($accountRows -eq 0) { throw 'empty Entra user export' }
      foreach ($id in $userMailboxCandidateIds.Keys) {
        if (-not $accounts.ContainsKey($id) -or $duplicateAccounts.ContainsKey($id)) {
          $userMailboxes.EntraStateUnknown++
          continue
        }
        $enabled = ([string]$accounts[$id].AccountEnabled).Trim().ToLowerInvariant()
        if ($enabled -eq 'true') { $userMailboxes.EntraEnabled++ }
        elseif ($enabled -eq 'false') { $userMailboxes.EntraDisabled++ }
        else { $userMailboxes.EntraStateUnknown++ }
      }
      if ($userMailboxes.EntraEnabled + $userMailboxes.EntraDisabled + $userMailboxes.EntraStateUnknown -ne $userMailboxes.Total) {
        throw 'UserMailbox Entra states do not reconcile with the unlicensed mailbox total.'
      }
      $userMailboxes.EntraStateAvailable = $true
    }
    catch { $activeReadError = $_.Exception.Message; $userMailboxes.EntraStateReason = $activeReadError }
  }
  else { $userMailboxes.EntraStateReason = [string]$ActiveSource.Reason }

  if (-not $ActiveSource.Ready -or $activeReadError) {
    $noUserMailbox.Reason = if ($activeReadError) { $activeReadError } else { [string]$ActiveSource.Reason }
  }
  elseif (-not $OnPremSource.Ready) {
    $noUserMailbox.Reason = "on-premises UserMailbox source: $($OnPremSource.Reason)"
  }
  elseif ($unjoinedMailboxRows -gt 0) {
    $noUserMailbox.Reason = "$unjoinedMailboxRows mailbox rows have no Entra ID; absence of a mailbox cannot be established"
  }
  else {
    try {
      $byImmutable = @{}
      $byUpn = @{}
      $duplicateImmutable = @{}
      $duplicateUpn = @{}
      foreach ($id in $accounts.Keys) {
        $account = $accounts[$id]
        $immutable = ([string]$account.OnPremisesImmutableId).Trim().ToLowerInvariant()
        $upn = ([string]$account.'User principal name').Trim().ToLowerInvariant()
        if ($immutable) {
          if ($byImmutable.ContainsKey($immutable)) { $duplicateImmutable[$immutable] = $true }
          else { $byImmutable[$immutable] = $id }
        }
        if ($upn) {
          if ($byUpn.ContainsKey($upn)) { $duplicateUpn[$upn] = $true }
          else { $byUpn[$upn] = $id }
        }
      }
      $onPremTypes = @{}
      $onPremAmbiguousAccounts = @{}
      $onPremConflicts = 0
      $onPremTypeConflicts = 0
      $onPremUnmatched = 0
      foreach ($row in (Import-LicensesSourceCsvCached -Source $OnPremSource -Cache $ReadCache)) {
        if ([string]$row.TenantKey -ine $ExpectedTenantKey) { throw 'another tenant is present in on-premises mailboxes' }
        if (([string]$row.NativeIdentityStatus).Trim() -ne 'Observed') { throw 'on-premises mailbox identity is not observed' }
        $kind = ([string]$row.RecipientType).Trim()
        if (-not $kind) { throw 'on-premises mailbox type is missing' }
        $guidValue = [guid]::Empty
        if (-not [guid]::TryParse(([string]$row.ObjectGUID).Trim(), [ref]$guidValue)) { throw 'on-premises mailbox ObjectGUID is missing or invalid' }
        $immutable = [Convert]::ToBase64String($guidValue.ToByteArray()).ToLowerInvariant()
        $upn = ([string]$row.UserPrincipalName).Trim().ToLowerInvariant()
        $immutableId = if ($byImmutable.ContainsKey($immutable)) { $byImmutable[$immutable] } else { '' }
        $upnId = if ($upn -and $byUpn.ContainsKey($upn)) { $byUpn[$upn] } else { '' }
        if ($duplicateImmutable.ContainsKey($immutable) -or ($upnId -and $duplicateUpn.ContainsKey($upn))) {
          throw 'ambiguous on-premises mailbox identity match'
        }
        if ($immutableId -and $upnId -and $immutableId -ne $upnId) {
          $onPremAmbiguousAccounts[$immutableId] = $true
          $onPremAmbiguousAccounts[$upnId] = $true
          $onPremConflicts++
          continue
        }
        $id = if ($immutableId) { $immutableId } else { $upnId }
        if (-not $id) { $onPremUnmatched++; continue }
        if ($onPremTypes.ContainsKey($id)) { throw 'multiple on-premises mailboxes match one Entra account' }
        if ($mailboxTypes.ContainsKey($id) -and $mailboxTypes[$id] -ne $kind) {
          $onPremAmbiguousAccounts[$id] = $true
          $onPremTypeConflicts++
          continue
        }
        $onPremTypes[$id] = $kind
      }
      if ($onPremConflicts -gt 0 -or $onPremTypeConflicts -gt 0 -or $onPremUnmatched -gt 0) {
        $OnPremSource.Provenance = "collector completed; $onPremConflicts identity conflicts, $onPremTypeConflicts EXO/on-premises type conflicts and $onPremUnmatched unmatched mailbox rows"
      }
      foreach ($id in $accounts.Keys) {
        if ($null -ne $ScopeUserIds -and -not $ScopeUserIds.Contains($id)) { continue }
        if ($duplicateAccounts.ContainsKey($id) -or $onPremAmbiguousAccounts.ContainsKey($id) -or $duplicateMailboxIds.ContainsKey($id) -or
            ($mailboxTypes.ContainsKey($id) -and $mailboxTypes[$id] -eq 'Unknown')) {
          if (-not $TargetSuitesByUser.ContainsKey($id)) { $noUserMailbox.Unknown++ }
          continue
        }
        if (($mailboxTypes.ContainsKey($id) -and $mailboxTypes[$id] -ne 'UserMailbox') -or
            ($onPremTypes.ContainsKey($id) -and $onPremTypes[$id] -ne 'UserMailbox')) { continue }
        $noUserMailbox.Universe++
        if ($TargetSuitesByUser.ContainsKey($id)) { continue }
        if ($mailboxTypes.ContainsKey($id) -or $onPremTypes.ContainsKey($id)) { continue }
        $userType = ([string]$accounts[$id].UserType).Trim()
        $enabled = ([string]$accounts[$id].AccountEnabled).Trim().ToLowerInvariant()
        if ($userType -eq 'Member' -and $enabled -notin @('true','false')) { $noUserMailbox.Unknown++; continue }
        if ($userType -notin @('Member','Guest')) { $noUserMailbox.Unknown++; continue }
        $noUserMailbox.Total++
        if ($AllSkusByUser.ContainsKey($id)) { $noUserMailbox.OtherSkus++ }
        else { $noUserMailbox.NoSkus++ }
        if ($userType -eq 'Guest') { $noUserMailbox.Guests++ }
        elseif ($enabled -eq 'true') { $noUserMailbox.MemberEnabled++; $noUserMailbox.Members[$id] = $accounts[$id] }
        else { $noUserMailbox.MemberDisabled++; $noUserMailbox.Members[$id] = $accounts[$id] }
      }
      $noUserMailbox.Available = $true
    }
    catch { $noUserMailbox.Reason=$_.Exception.Message }
  }
  return [pscustomobject]@{ UserMailboxes=$userMailboxes; NoUserMailbox=$noUserMailbox }
}

function Get-LicensesAdAccountActivitySummary {
  param(
    [Parameter(Mandatory)]$MailboxGap,
    [Parameter(Mandatory)]$AdSource,
    [Parameter(Mandatory)][System.Collections.IDictionary]$AdByImmutable,
    [Parameter(Mandatory)][System.Collections.IDictionary]$AdByUpn,
    [Parameter(Mandatory)][System.Collections.IDictionary]$DuplicateAdUpns,
    [Parameter(Mandatory)][datetime]$Cutoff
  )
  $result = [pscustomobject]@{
    Available=$false; Provisional=([bool]$AdSource.Forced -or ($AdSource.PSObject.Properties['PartialScopeAccepted'] -and $AdSource.PartialScopeAccepted)); Members=0; AdObserved=0
    AdEnabledRecent=0; AdEnabledInactive=0; AdEnabledNoDate=0; AdEnabledUnknown=0
    AdDisabled=0; Ambiguous=0; NoObservedMatch=0; UnmatchedScopeUnknown=0; Reason=''
  }
  if (-not $MailboxGap.NoUserMailbox.Available) {
    $result.Reason = [string]$MailboxGap.NoUserMailbox.Reason
    return $result
  }
  if (-not $AdSource.Ready) {
    $result.Reason = [string]$AdSource.Reason
    return $result
  }
  foreach ($account in $MailboxGap.NoUserMailbox.Members.Values) {
    $result.Members++
    $immutable = ([string]$account.OnPremisesImmutableId).Trim().ToLowerInvariant()
    $upn = ([string]$account.'User principal name').Trim().ToLowerInvariant()
    $byImmutable = if ($immutable -and $AdByImmutable.ContainsKey($immutable)) { $AdByImmutable[$immutable] } else { $null }
    $upnDuplicated = ($upn -and $DuplicateAdUpns.ContainsKey($upn))
    $byUpn = if ($upn -and -not $upnDuplicated -and $AdByUpn.ContainsKey($upn)) { $AdByUpn[$upn] } else { $null }
    if (($byImmutable -and $byUpn -and -not [object]::ReferenceEquals($byImmutable,$byUpn)) -or ($upnDuplicated -and -not $byImmutable)) {
      $result.Ambiguous++
      continue
    }
    $ad = if ($byImmutable) { $byImmutable } else { $byUpn }
    if (-not $ad) {
      if ($AdSource.PSObject.Properties['PartialScopeAccepted'] -and $AdSource.PartialScopeAccepted) { $result.UnmatchedScopeUnknown++ }
      else { $result.NoObservedMatch++ }
      continue
    }
    $result.AdObserved++
    $enabled = ([string]$ad.Enabled).Trim().ToLowerInvariant()
    if ($enabled -eq 'false') { $result.AdDisabled++; continue }
    if ($enabled -ne 'true') { $result.AdEnabledUnknown++; continue }
    $lastLogon = ConvertTo-LicensesActivityDate $ad.LastLogonDate
    if (-not $lastLogon) { $result.AdEnabledNoDate++ }
    elseif ($lastLogon -ge $Cutoff) { $result.AdEnabledRecent++ }
    else { $result.AdEnabledInactive++ }
  }
  if ($result.AdObserved + $result.Ambiguous + $result.NoObservedMatch + $result.UnmatchedScopeUnknown -ne $result.Members -or
      $result.AdEnabledRecent + $result.AdEnabledInactive + $result.AdEnabledNoDate + $result.AdEnabledUnknown + $result.AdDisabled -ne $result.AdObserved) {
    throw 'AD account activity categories do not reconcile with section 07 members.'
  }
  $result.Available = $true
  if ($AdSource.PSObject.Properties['PartialScopeAccepted'] -and $AdSource.PartialScopeAccepted) {
    $result.NoObservedMatch = $null
    $result.Reason = $AdSource.Reason + " $($result.UnmatchedScopeUnknown) unmatched section 07 member(s) remain unassessed; their AD domain cannot be inferred from their UPN. Members retains the Entra section 07 population, not an exhaustive AD population."
  }
  return $result
}

function Get-LicensesUserAdScopes {
  param(
    [Parameter(Mandatory)]$ActiveSource,
    [Parameter(Mandatory)]$AdSource,
    [Parameter(Mandatory)][string]$ExpectedTenantKey,
    [AllowNull()][hashtable]$ReadCache
  )
  # AD domain and country of each Entra account: ImmutableId first, then a unique UPN, as for AD activity.
  # Never inferred from the UPN suffix; unmatched or ambiguous accounts keep an explicit label.
  $result = [pscustomobject]@{ Available=$false; Provisional=$false; Reason=''; Users=@{} }
  if (-not $ActiveSource.Ready) { $result.Reason = "Entra user source: $($ActiveSource.Reason)"; return $result }
  if (-not $AdSource.Ready) { $result.Reason = "AD user source: $($AdSource.Reason)"; return $result }
  $partial = [bool]($AdSource.PSObject.Properties['PartialScopeAccepted'] -and $AdSource.PartialScopeAccepted)
  try {
    $byImmutable = @{}
    $byUpn = @{}
    $ambiguousImmutable = @{}
    $ambiguousUpn = @{}
    $adRows = 0
    foreach ($row in (Import-LicensesSourceCsvCached -Source $AdSource -Cache $ReadCache)) {
      if ($adRows -eq 0 -and -not $row.PSObject.Properties['DomainName']) { throw 'AD user export has no DomainName column' }
      $adRows++
      if ([string]$row.TenantKey -ine $ExpectedTenantKey) { throw 'another tenant is present in AD users' }
      $domain = ([string]$row.DomainName).Trim().ToLowerInvariant()
      if (-not $domain) { throw 'an AD user has no DomainName' }
      $country = ''
      foreach ($column in @('CountryName','Country')) {
        $property = $row.PSObject.Properties[$column]
        $text = if ($property) { ([string]$property.Value).Trim() } else { '' }
        if ($text -and $text -ne 'Unknown') { $country = $text; break }
      }
      $value = [pscustomobject]@{ Domain=$domain; Country=$country }
      $immutable = ([string]$row.ImmutableId_AD).Trim().ToLowerInvariant()
      $upn = ([string]$row.UserPrincipalName).Trim().ToLowerInvariant()
      if ($immutable) {
        if ($byImmutable.ContainsKey($immutable)) { $ambiguousImmutable[$immutable] = $true }
        else { $byImmutable[$immutable] = $value }
      }
      if ($upn) {
        if ($byUpn.ContainsKey($upn)) { $ambiguousUpn[$upn] = $true }
        else { $byUpn[$upn] = $value }
      }
    }
    if ($adRows -eq 0) { throw 'empty AD user export' }
    $accountRows = 0
    foreach ($row in (Import-LicensesSourceCsvCached -Source $ActiveSource -Cache $ReadCache)) {
      $accountRows++
      if ([string]$row.TenantKey -ine $ExpectedTenantKey) { throw 'another tenant is present in Entra users' }
      $id = ([string]$row.'Object Id').Trim().ToLowerInvariant()
      if (-not $id) { continue }
      $immutable = ([string]$row.OnPremisesImmutableId).Trim().ToLowerInvariant()
      $upn = ([string]$row.'User principal name').Trim().ToLowerInvariant()
      $status = 'Matched'
      $match = $null
      if ($result.Users.ContainsKey($id)) { $status = 'Ambiguous' }
      elseif (-not $immutable) { $status = 'CloudOnly' }
      else {
        $immutableMatch = if (-not $ambiguousImmutable.ContainsKey($immutable) -and $byImmutable.ContainsKey($immutable)) { $byImmutable[$immutable] } else { $null }
        $upnMatch = if ($upn -and -not $ambiguousUpn.ContainsKey($upn) -and $byUpn.ContainsKey($upn)) { $byUpn[$upn] } else { $null }
        if ($ambiguousImmutable.ContainsKey($immutable) -or
            ($immutableMatch -and $upnMatch -and -not [object]::ReferenceEquals($immutableMatch,$upnMatch)) -or
            ($upn -and $ambiguousUpn.ContainsKey($upn) -and -not $immutableMatch)) { $status = 'Ambiguous' }
        elseif ($immutableMatch) { $match = $immutableMatch }
        elseif ($upnMatch) { $match = $upnMatch }
        elseif ($partial) { $status = 'Unassessed' }
        else { $status = 'NoMatch' }
      }
      $result.Users[$id] = if ($match) {
        [pscustomobject]@{ Status='Matched'; Domain=$match.Domain; Country=if ($match.Country) { $match.Country } else { 'Country not set' } }
      }
      else {
        $label = switch ($status) {
          'CloudOnly' { 'Cloud-only (no AD account)' }
          'NoMatch' { 'No AD match' }
          'Unassessed' { 'AD domain not collected' }
          default { 'Ambiguous AD match' }
        }
        [pscustomobject]@{ Status=$status; Domain=$label; Country=$label }
      }
    }
    if ($accountRows -eq 0) { throw 'empty Entra user export' }
    $result.Available = $true
    $result.Provisional = ([bool]$AdSource.Forced -or $partial)
  }
  catch { $result.Reason = $_.Exception.Message; $result.Users = @{} }
  return $result
}

function Get-LicensesUserScope {
  param([Parameter(Mandatory)]$AdScopes, [AllowNull()][string]$UserId)
  $key = ([string]$UserId).Trim().ToLowerInvariant()
  if ($AdScopes.Available -and $key -and $AdScopes.Users.ContainsKey($key)) { return $AdScopes.Users[$key] }
  $label = if ($AdScopes.Available) { 'Not in Entra user export' } else { 'AD scope N/D' }
  return [pscustomobject]@{ Status='NotFound'; Domain=$label; Country=$label }
}

function Get-LicensesScopeBreakdown {
  param(
    [Parameter(Mandatory)]$AdScopes,
    [Parameter(Mandatory)][ValidateSet('Domain','Country')][string]$Dimension,
    [Parameter(Mandatory)][System.Collections.IDictionary]$ProductUsers,
    [Parameter(Mandatory)][System.Collections.IDictionary]$CopilotUsers,
    [Parameter(Mandatory)][System.Collections.IDictionary]$RecoveryUsers
  )
  # Distinct assigned users per scope; every licensed user lands in exactly one row, so the rows add up to the tenant.
  $suites = [ordered]@{ F1='Microsoft 365 F1'; F3='Microsoft 365 F3'; E3='Microsoft 365 E3'; E5='Microsoft 365 E5' }
  $licensed = @{}
  foreach ($label in $suites.Keys) { foreach ($userId in $ProductUsers[$suites[$label]].Keys) { $licensed[$userId] = $true } }
  foreach ($userId in $CopilotUsers.Keys) { $licensed[$userId] = $true }
  $rows = @{}
  foreach ($userId in $licensed.Keys) {
    $scope = Get-LicensesUserScope -AdScopes $AdScopes -UserId $userId
    $name = if ($Dimension -eq 'Domain') { [string]$scope.Domain } else { [string]$scope.Country }
    $attributed = $scope.Status -eq 'Matched' -and $name -ne 'Country not set'
    if (-not $rows.ContainsKey($name)) {
      $rows[$name] = [ordered]@{ Scope=$name; ScopeKind=if ($attributed) { 'Attributed' } else { 'Unattributed' }; F1=0L; F3=0L; E3=0L; E5=0L; Copilot=0L; LicensedUsers=0L; RecoveryCandidates=0L }
    }
    $row = $rows[$name]
    foreach ($label in $suites.Keys) { if ($ProductUsers[$suites[$label]].ContainsKey($userId)) { $row[$label]++ } }
    if ($CopilotUsers.ContainsKey($userId)) { $row['Copilot']++ }
    $row['LicensedUsers']++
    if ($RecoveryUsers.ContainsKey($userId)) { $row['RecoveryCandidates']++ }
  }
  foreach ($userId in $RecoveryUsers.Keys) {
    if (-not $licensed.ContainsKey($userId)) { throw "A recovery candidate has no licensed suite in the $Dimension breakdown." }
  }
  $expected = [ordered]@{ Copilot=$CopilotUsers.Count; LicensedUsers=$licensed.Count; RecoveryCandidates=$RecoveryUsers.Count }
  foreach ($label in $suites.Keys) { $expected[$label] = $ProductUsers[$suites[$label]].Count }
  foreach ($label in $expected.Keys) {
    $sum = 0L
    foreach ($row in $rows.Values) { $sum += [long]$row[$label] }
    if ($sum -ne [long]$expected[$label]) { throw "License $Dimension breakdown does not reconcile with the tenant for ${label}: $sum versus $($expected[$label])." }
  }
  return @($rows.Values | Sort-Object @{ Expression={ if ($_['ScopeKind'] -eq 'Attributed') { 0 } else { 1 } } },
    @{ Expression={ [long]$_['LicensedUsers'] }; Descending=$true }, @{ Expression={ [string]$_['Scope'] } })
}

function Get-LicensesFocusedUsageRows {
  param(
    [Parameter(Mandatory)][string]$CsvFolderPath,
    [Parameter(Mandatory)][string]$ExpectedTenantKey,
    [datetimeoffset]$LicenseSnapshotUtc = [datetimeoffset]::MinValue,
    [datetime]$AsOfUtc = [datetime]::UtcNow,
    [switch]$ForceAdCsvAnalysis,
    [AllowNull()]$CurrentRunPublication
  )
  $products = @(
    @{ Name='Microsoft 365 F1'; PartNumbers=@('M365_F1','M365_F1_COMM') }
    @{ Name='Microsoft 365 F3'; PartNumbers=@('SPE_F1') }
    @{ Name='Microsoft 365 E3'; PartNumbers=@('SPE_E3') }
    @{ Name='Microsoft 365 E5'; PartNumbers=@('SPE_E5') }
  )
  $sources = [System.Collections.Generic.List[object]]::new()
  $licenseSource = Get-LicensesCsvSource -Folder $CsvFolderPath -FileName 'M365_Licenses_Users.csv' -Columns @('TenantKey','UserId','SkuPartNumber') -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-Licences-Inventory.current.json.txt' -RequireFileReceipt -CurrentRunPublication $CurrentRunPublication
  if ($licenseSource.Ready -and $LicenseSnapshotUtc -ne [datetimeoffset]::MinValue -and
      [math]::Abs(($licenseSource.ModifiedUtc - $LicenseSnapshotUtc.UtcDateTime).TotalHours) -gt 24) {
    $licenseSource.Ready = $false
    $licenseSource.Reason = 'license user assignments do not match the tenant snapshot date (over 24 hours apart)'
  }
  $sources.Add($licenseSource)
  $productUsers = @{}
  foreach ($product in $products) { $productUsers[$product.Name] = @{} }
  $targetSuitesByUser = @{}
  $allSkusByUser = @{}
  $copilotUsers = @{}
  $readCache = @{}
  $licenseIdentityByUser = @{}
  if ($licenseSource.Ready) {
    try {
      foreach ($row in (Import-LicensesSourceCsv -Source $licenseSource)) {
        if ([string]$row.TenantKey -ine $ExpectedTenantKey) { throw 'another tenant is present' }
        $rowUserId = ([string]$row.UserId).Trim().ToLowerInvariant()
        $rowSku = ([string]$row.SkuPartNumber).Trim().ToUpperInvariant()
        if ($rowUserId -and $rowSku) {
          if (-not $allSkusByUser.ContainsKey($rowUserId)) { $allSkusByUser[$rowUserId] = @{} }
          $allSkusByUser[$rowUserId][$rowSku] = $true
          if ((Get-LicensesOtherProduct -SkuPartNumber $rowSku) -eq 'Microsoft 365 Copilot') { $copilotUsers[$rowUserId] = $true }
          if (-not $licenseIdentityByUser.ContainsKey($rowUserId)) {
            $licenseIdentityByUser[$rowUserId] = [pscustomobject]@{
              UserPrincipalName = if ($row.PSObject.Properties['User principal name']) { [string]$row.'User principal name' } else { '' }
              DisplayName = if ($row.PSObject.Properties['Display name']) { [string]$row.'Display name' } else { '' }
            }
          }
        }
        $rowProduct = Get-LicensesSuiteProduct -SkuId (Get-LicensesOptionalProperty $row 'SkuId') -SkuPartNumber $row.SkuPartNumber
        foreach ($product in $products) {
          if ($rowProduct -ne $product.Name) { continue }
          $userId = $rowUserId
          if (-not $userId) { throw 'a target license row has no UserId' }
          $productUsers[$product.Name][$userId] = $true
          if (-not $targetSuitesByUser.ContainsKey($userId)) { $targetSuitesByUser[$userId] = @{} }
          $targetSuitesByUser[$userId][$product.Name] = $true
          break
        }
      }
    }
    catch { $licenseSource.Ready=$false; $licenseSource.Reason=$_.Exception.Message }
  }
  if (-not $licenseSource.Ready) {
    $unavailableRows = foreach ($product in $products) {
      [pscustomobject]@{ Product=$product.Name; Counts=@{}; Available=$false }
    }
    return [pscustomobject]@{ Rows=@($unavailableRows); RecoveryDetails=@(); DowngradeReview=$null; DowngradeDetails=@(); Sources=$sources.ToArray(); SharedSourceReady=$false; IntuneSourceReady=$false; AdSourceForced=$false; MailboxGap=$null; AdGapActivity=$null; AdScope=$null; SharedConversion=$null }
  }

  $sharedSource = Get-LicensesCsvSource -Folder $CsvFolderPath -FileName 'Exchange_EXO_Mailboxes_AllDomains.csv' -Columns @(
    'TenantKey','ExternalDirectoryObjectId','RecipientTypeDetails','NativeIdentityStatus','TotalItemSizeGB',
    'ArchiveStatus','LitigationHoldEnabled','RetentionHoldEnabled'
  ) -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-EXO-Mailboxes-Inventory.current.json.txt'
  $sources.Add($sharedSource)
  $mailboxes = Read-LicensesIndexedSource -Source $sharedSource -ExpectedTenantKey $ExpectedTenantKey -KeyColumn 'ExternalDirectoryObjectId' -WantedKeys $targetSuitesByUser -AsOfUtc $AsOfUtc

  $activeSource = Get-LicensesCsvSource -Folder $CsvFolderPath -FileName 'M365_Users_Active.csv' -Columns @('TenantKey','Object Id','User principal name','AccountEnabled','OnPremisesImmutableId','LastSuccessfulSignInDateTime') -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-ActiveUsers-Inventory.current.json.txt'
  $sources.Add($activeSource)
  $active = Read-LicensesIndexedSource -Source $activeSource -ExpectedTenantKey $ExpectedTenantKey -KeyColumn 'Object Id' -WantedKeys $targetSuitesByUser -AsOfUtc $AsOfUtc
  $onPremSource = Get-LicensesCsvSource -Folder $CsvFolderPath -FileName 'Exchange_OnPrem_Mailboxes_AllDomains.csv' -Columns @('TenantKey','ObjectGUID','UserPrincipalName','RecipientType','NativeIdentityStatus') -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-Exchange-Local-Mailboxes-Inventory.current.json.txt' -RequireFileReceipt -RequireConsumerScope
  $sources.Add($onPremSource)
  $mailboxGap = Get-LicensesMailboxGapSummary -MailboxSource $sharedSource -OnPremSource $onPremSource -ActiveSource $activeSource -ExpectedTenantKey $ExpectedTenantKey -TargetSuitesByUser $targetSuitesByUser -AllSkusByUser $allSkusByUser -ReadCache $readCache
  $wantedUpns = @{}
  $wantedImmutableIds = @{}
  if ($active.Ready) {
    foreach ($user in $active.Rows.Values) {
      $upn = ([string]$user.'User principal name').Trim().ToLowerInvariant()
      if ($upn) { $wantedUpns[$upn] = $true }
      $immutableId = ([string]$user.OnPremisesImmutableId).Trim().ToLowerInvariant()
      if ($immutableId) { $wantedImmutableIds[$immutableId] = $true }
    }
  }
  if ($mailboxGap.NoUserMailbox.Available) {
    foreach ($user in $mailboxGap.NoUserMailbox.Members.Values) {
      $upn = ([string]$user.'User principal name').Trim().ToLowerInvariant()
      if ($upn) { $wantedUpns[$upn] = $true }
      $immutableId = ([string]$user.OnPremisesImmutableId).Trim().ToLowerInvariant()
      if ($immutableId) { $wantedImmutableIds[$immutableId] = $true }
    }
  }

  $intuneSource = Get-LicensesCsvSource -Folder $CsvFolderPath -FileName 'Intune_Devices_Inventory.csv' -Columns @(
    'TenantKey','Device ID','OS','UserId','Primary user UPN'
  ) -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-Devices-Inventory.current.json.txt'
  $sources.Add($intuneSource)
  $intunePrimaryPcUsers = @{}
  if ($intuneSource.Ready) {
    try {
      $deviceOwners = @{}
      foreach ($device in (Import-LicensesSourceCsv -Source $intuneSource)) {
        if ([string]$device.TenantKey -ine $ExpectedTenantKey) { throw 'another tenant is present' }
        if (([string]$device.OS).Trim() -ine 'Windows') { continue }
        $deviceId = ([string]$device.'Device ID').Trim().ToLowerInvariant()
        if (-not $deviceId) { throw 'a Windows Intune device has no Device ID' }
        $primaryUserId = ([string]$device.UserId).Trim().ToLowerInvariant()
        if ($deviceOwners.ContainsKey($deviceId)) {
          if ($deviceOwners[$deviceId] -ne $primaryUserId) { throw 'conflicting primary users for an Intune device' }
          continue
        }
        $deviceOwners[$deviceId] = $primaryUserId
        if ($primaryUserId -and $targetSuitesByUser.ContainsKey($primaryUserId)) {
          $intunePrimaryPcUsers[$primaryUserId] = $true
        }
      }
    }
    catch {
      $intuneSource.Ready = $false
      $intuneSource.Reason = $_.Exception.Message
      $intunePrimaryPcUsers = @{}
    }
  }

  $adSource = Get-LicensesCsvSource -Folder $CsvFolderPath -FileName 'AD_Users_AllDomains.csv' -Columns @('TenantKey','ImmutableId_AD','UserPrincipalName','Enabled','LastLogonDate') -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-ActiveDirectory-Inventory.current.json.txt' -AllowQualifiedPartialAdScope
  $adReceiptReason = ''
  if ($ForceAdCsvAnalysis -and -not $adSource.Ready -and $adSource.Reason -match '^(collector receipt|file receipt)') {
    $adReceiptReason = [string]$adSource.Reason
    $adSource = Get-LicensesCsvSource -Folder $CsvFolderPath -FileName 'AD_Users_AllDomains.csv' -Columns @('TenantKey','ImmutableId_AD','UserPrincipalName','Enabled','LastLogonDate') -AsOfUtc $AsOfUtc
  }
  $sources.Add($adSource)
  $adByImmutable = @{}
  $adByUpn = @{}
  $adDuplicateUpns = @{}
  if ($adSource.Ready) {
    try {
      Import-LicensesSourceCsvCached -Source $adSource -Cache $readCache | ForEach-Object {
        if ([string]$_.TenantKey -ine $ExpectedTenantKey) { throw 'another tenant is present' }
        if ($adSource.PartialScopeAccepted -and ([string]$_.DomainName).Trim() -notin @($adSource.DomainCoverage.CollectedDomains)) {
          throw 'AD CSV row is outside the qualified collected domains.'
        }
        $immutableId = ([string]$_.ImmutableId_AD).Trim().ToLowerInvariant()
        $upn = ([string]$_.UserPrincipalName).Trim().ToLowerInvariant()
        $adValue = [pscustomobject]@{ LastLogonDate=$_.LastLogonDate; Enabled=if ($_.PSObject.Properties['Enabled']) { [string]$_.Enabled } else { '' } }
        if ($immutableId -and $wantedImmutableIds.ContainsKey($immutableId)) {
          if ($adByImmutable.ContainsKey($immutableId)) { throw 'duplicate AD immutable ID' }
          $adByImmutable[$immutableId] = $adValue
        }
        if ($upn -and $wantedUpns.ContainsKey($upn)) {
          if ($adByUpn.ContainsKey($upn)) { $adDuplicateUpns[$upn] = $true }
          else { $adByUpn[$upn] = $adValue }
        }
      }
    }
    catch { $adSource.Ready=$false; $adSource.PartialScopeAccepted=$false; $adSource.Reason=$_.Exception.Message; $adByImmutable=@{}; $adByUpn=@{} }
  }
  if ($adSource.Ready -and $adReceiptReason) {
    $adSource.Forced = $true
    $adSource.Provenance = "FORCED AD CSV; ignored collector receipt: $adReceiptReason"
    WriteLog -Message ("AD CSV analysis forced despite collector receipt: {0}. AD/Entra inactivity is provisional." -f $adReceiptReason) 'WARNING'
  }
  $adGapActivity = Get-LicensesAdAccountActivitySummary -MailboxGap $mailboxGap -AdSource $adSource -AdByImmutable $adByImmutable -AdByUpn $adByUpn -DuplicateAdUpns $adDuplicateUpns -Cutoff $AsOfUtc.Date.AddDays(-90)
  $adScopes = Get-LicensesUserAdScopes -ActiveSource $activeSource -AdSource $adSource -ExpectedTenantKey $ExpectedTenantKey -ReadCache $readCache
  [void]$readCache.Remove($adSource.Path)

  $reportDefinitions = @(
    @{ Name='M365_Users_Activity.csv'; Key='UserPrincipalName'; Columns=@('TenantKey','UserPrincipalName','ReportPeriod','ReportRefreshDate','LastActivityDate','IsDeleted'); Refresh='ReportRefreshDate'; Period='ReportPeriod'; Expected='D180' }
    @{ Name='M365_Mailbox_Usage.csv'; Key='User Principal Name'; Columns=@('TenantKey','User Principal Name','Report Period','Report Refresh Date','Last Activity Date','Is Deleted'); Refresh='Report Refresh Date'; Period='Report Period'; Expected='180' }
    @{ Name='M365_Email_Activity.csv'; Key='User Principal Name'; Columns=@('TenantKey','User Principal Name','Report Period','Report Refresh Date','Last Activity Date','Is Deleted','Send Count','Read Count'); Refresh='Report Refresh Date'; Period='Report Period'; Expected='180' }
    @{ Name='M365_Apps_Usage_180D.csv'; Key='User Principal Name'; Columns=@('TenantKey','User Principal Name','Report Period','Report Refresh Date','Last Activity Date','Windows','Mac'); Refresh='Report Refresh Date'; Period='Report Period'; Expected='180' }
    @{ Name='M365_OneDrive_Usage.csv'; Key='Owner Principal Name'; Columns=@('TenantKey','Owner Principal Name','Is Deleted','Storage Used (Byte)','Report Refresh Date','Report Period'); Refresh='Report Refresh Date'; Period='Report Period'; Expected='180' }
  )
  # Usage reports are used only when the completed UserActivity receipt lists them with the same hash.
  $reports = @{}
  foreach ($definition in $reportDefinitions) {
    $source = Get-LicensesCsvSource -Folder $CsvFolderPath -FileName $definition.Name -Columns $definition.Columns -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-M365UserActivity-Inventory.current.json.txt' -RequireFileReceipt
    $sources.Add($source)
    $reports[$definition.Name] = Read-LicensesIndexedSource -Source $source -ExpectedTenantKey $ExpectedTenantKey -KeyColumn $definition.Key -WantedKeys $wantedUpns -AsOfUtc $AsOfUtc -RefreshColumn $definition.Refresh -PeriodColumn $definition.Period -ExpectedPeriod $definition.Expected
  }
  $oneDrive = $reports['M365_OneDrive_Usage.csv']

  $cutoff = $AsOfUtc.Date.AddDays(-90)
  # Measures the tenant ($null) or one AD domain; per-user rules never depend on other users, so a domain is an exact subset.
  $measureScope = {
  param([AllowNull()][System.Collections.IDictionary]$ScopeUsers)
  $recoveryDetails = [System.Collections.Generic.List[object]]::new()
  $metricRows = foreach ($product in $products) {
    $count = @{ Assigned=0; Disabled=0; DisabledUnknown=0; AdEntraInactive=0; AdEntraUnknown=0; MailboxInactive=0; MailboxUnknown=0; M365Inactive=0; M365Unknown=0; LocalAppsInactive=0; LocalAppsUnknown=0; Multiple=0; MultipleUnknown=0; MultipleAll=0; MultipleAllUnknown=0; SharedLicensed=0; SharedUnder50=0; SharedEligible=0; SharedUnknown=0; SharedE3Plan2Review=0; RecoveryCandidates=0; RecoveryUnknown=0; RecoveryPrimaryPc=0; RecoveryPrimaryPcUnknown=0 }
    if (-not $licenseSource.Ready) { [pscustomobject]@{ Product=$product.Name; Counts=$count; Available=$false }; continue }
    $candidateUsers = @{}
    $candidateReasons = @{}
    $unknownUsers = @{}
    foreach ($userId in $productUsers[$product.Name].Keys) {
      if ($null -ne $ScopeUsers -and -not $ScopeUsers.Contains($userId)) { continue }
      $count.Assigned++
      $sharedStatus = 'NotShared'
      $mailboxKind = 'Other'
      if (-not $mailboxes.Ready -or $mailboxes.Duplicates.ContainsKey($userId)) {
        $sharedStatus = 'Unknown'
        $mailboxKind = 'Unknown'
        $count.SharedUnknown++
      }
      elseif ($mailboxes.Rows.ContainsKey($userId)) {
        $mailbox = $mailboxes.Rows[$userId]
        $recipientType = ([string]$mailbox.RecipientTypeDetails).Trim()
        if (-not $recipientType -or ([string]$mailbox.NativeIdentityStatus).Trim() -ne 'Observed') {
          $sharedStatus = 'Unknown'
          $mailboxKind = 'Unknown'
          $count.SharedUnknown++
        }
        elseif ($recipientType -eq 'SharedMailbox') {
          $mailboxKind = 'Shared'
          $count.SharedLicensed++
          $sizeGb = ConvertTo-LicensesMailboxSizeGb $mailbox.TotalItemSizeGB
          $archiveStatus = ([string]$mailbox.ArchiveStatus).Trim().ToLowerInvariant()
          $litigationHold = ([string]$mailbox.LitigationHoldEnabled).Trim().ToLowerInvariant()
          $retentionHold = ([string]$mailbox.RetentionHoldEnabled).Trim().ToLowerInvariant()
          if ($null -ne $sizeGb -and $sizeGb -lt 50) { $count.SharedUnder50++ }
          # EXO exports round to two decimal places: 50.00 and 100.00 cannot
          # establish which side of the exact boundary the mailbox is on.
          if ($product.Name -eq 'Microsoft 365 E3' -and $null -ne $sizeGb -and $sizeGb -gt 50 -and $sizeGb -lt 100) {
            $count.SharedE3Plan2Review++
          }
          if ($null -eq $sizeGb -or $archiveStatus -notin @('none','disabled','false','active','enabled','true') -or
              $litigationHold -notin @('true','false') -or $retentionHold -notin @('true','false')) {
            $sharedStatus = 'Unknown'
            $count.SharedUnknown++
          }
          elseif ($sizeGb -ge 50 -or $archiveStatus -in @('active','enabled','true') -or
                  $litigationHold -eq 'true' -or $retentionHold -eq 'true') { $sharedStatus = 'Blocked' }
          else { $sharedStatus = 'Eligible'; $count.SharedEligible++ }
        }
      }
      if ($sharedStatus -eq 'Eligible') { $candidateUsers[$userId] = $true; $candidateReasons[$userId] = 'Eligible shared mailbox under 50 GB' }
      elseif ($sharedStatus -eq 'Unknown') { $unknownUsers[$userId] = $true }
      if ($mailboxKind -eq 'Shared') { continue }
      if ($mailboxKind -eq 'Unknown') {
        $count.DisabledUnknown++; $count.AdEntraUnknown++; $count.MailboxUnknown++; $count.M365Unknown++
        $count.MultipleUnknown++; $count.MultipleAllUnknown++
        if ($product.Name -in @('Microsoft 365 E3','Microsoft 365 E5')) { $count.LocalAppsUnknown++ }
        continue
      }
      if ($targetSuitesByUser[$userId].Count -gt 1) { $count.Multiple++ }
      if ($allSkusByUser[$userId].Count -gt 1) { $count.MultipleAll++ }
      if (-not $active.Ready -or -not $active.Rows.ContainsKey($userId) -or $active.Duplicates.ContainsKey($userId)) {
        $count.DisabledUnknown++; $count.AdEntraUnknown++; $count.MailboxUnknown++; $count.M365Unknown++
        if ($sharedStatus -eq 'NotShared') { $unknownUsers[$userId] = $true }
        if ($product.Name -in @('Microsoft 365 E3','Microsoft 365 E5')) { $count.LocalAppsUnknown++ }
        continue
      }
      $user = $active.Rows[$userId]
      $enabledText = ([string]$user.AccountEnabled).Trim().ToLowerInvariant()
      if ($enabledText -eq 'false') {
        $count.Disabled++
        $candidateUsers[$userId] = $true
        $candidateReasons[$userId] = 'Disabled account'
        continue
      }
      if ($enabledText -ne 'true') {
        $count.DisabledUnknown++; $count.AdEntraUnknown++; $count.MailboxUnknown++; $count.M365Unknown++
        if ($sharedStatus -eq 'NotShared') { $unknownUsers[$userId] = $true }
        if ($product.Name -in @('Microsoft 365 E3','Microsoft 365 E5')) { $count.LocalAppsUnknown++ }
        continue
      }
      $upn = ([string]$user.'User principal name').Trim().ToLowerInvariant()
      $entraDate = ConvertTo-LicensesActivityDate $user.LastSuccessfulSignInDateTime
      $immutableId = ([string]$user.OnPremisesImmutableId).Trim().ToLowerInvariant()
      $adRow = $null
      if ($adSource.Ready -and $immutableId) {
        if ($adByImmutable.ContainsKey($immutableId)) { $adRow = $adByImmutable[$immutableId] }
        elseif ($upn -and $adByUpn.ContainsKey($upn) -and -not $adDuplicateUpns.ContainsKey($upn)) { $adRow = $adByUpn[$upn] }
      }
      $adDate = if ($adRow) { ConvertTo-LicensesActivityDate $adRow.LastLogonDate } else { $null }
      if (($entraDate -and $entraDate -ge $cutoff) -or ($adDate -and $adDate -ge $cutoff)) { }
      elseif ($entraDate -and (-not $immutableId -or $adDate)) { $count.AdEntraInactive++ }
      else { $count.AdEntraUnknown++ }

      $mail = $reports['M365_Mailbox_Usage.csv']
      $email = $reports['M365_Email_Activity.csv']
      $mailRow = if ($mail.Ready -and $upn -and $mail.Rows.ContainsKey($upn) -and -not $mail.Duplicates.ContainsKey($upn)) { $mail.Rows[$upn] } else { $null }
      $emailRow = if ($email.Ready -and $upn -and $email.Rows.ContainsKey($upn) -and -not $email.Duplicates.ContainsKey($upn)) { $email.Rows[$upn] } else { $null }
      if ($mailRow -and ([string]$mailRow.'Is Deleted').Trim().ToLowerInvariant() -eq 'true') { $mailRow = $null }
      if ($emailRow -and ([string]$emailRow.'Is Deleted').Trim().ToLowerInvariant() -eq 'true') { $emailRow = $null }
      $mailDate = if ($mailRow) { ConvertTo-LicensesActivityDate $mailRow.'Last Activity Date' } else { $null }
      $emailDate = if ($emailRow) { ConvertTo-LicensesActivityDate $emailRow.'Last Activity Date' } else { $null }
      $emailUserAction = $false
      if ($emailRow -and $emailDate -and $emailDate -ge $cutoff) {
        foreach ($field in @('Send Count','Read Count','Meeting Created Count','Meeting Interacted Count')) {
          $number = 0L
          if ([long]::TryParse(([string]$emailRow.$field).Trim(), [ref]$number) -and $number -gt 0) { $emailUserAction=$true; break }
        }
      }
      if ($mailRow) {
        if ((-not $mailDate -or $mailDate -lt $cutoff) -and -not $emailUserAction) { $count.MailboxInactive++ }
      }
      else { $count.MailboxUnknown++ }

      $m365 = $reports['M365_Users_Activity.csv']
      $apps = $reports['M365_Apps_Usage_180D.csv']
      $m365Row = if ($m365.Ready -and $upn -and $m365.Rows.ContainsKey($upn) -and -not $m365.Duplicates.ContainsKey($upn)) { $m365.Rows[$upn] } else { $null }
      if ($m365Row -and ([string]$m365Row.IsDeleted).Trim().ToLowerInvariant() -eq 'true') { $m365Row = $null }
      $appsRow = if ($apps.Ready -and $upn -and $apps.Rows.ContainsKey($upn) -and -not $apps.Duplicates.ContainsKey($upn)) { $apps.Rows[$upn] } else { $null }
      $m365Date = if ($m365Row) { ConvertTo-LicensesActivityDate $m365Row.LastActivityDate } else { $null }
      $appsDate = if ($appsRow) { ConvertTo-LicensesActivityDate $appsRow.'Last Activity Date' } else { $null }
      $hasRecentM365 = ($m365Date -and $m365Date -ge $cutoff) -or ($appsDate -and $appsDate -ge $cutoff) -or ($mailDate -and $mailDate -ge $cutoff) -or $emailUserAction
      if (-not $hasRecentM365 -and $m365Row) {
        $count.M365Inactive++
        if ($sharedStatus -eq 'NotShared') { $candidateUsers[$userId] = $true; $candidateReasons[$userId] = 'No M365 activity in 90 days' }
      }
      elseif (-not $hasRecentM365) {
        $count.M365Unknown++
        if ($sharedStatus -eq 'NotShared') { $unknownUsers[$userId] = $true }
      }

      if ($product.Name -in @('Microsoft 365 E3','Microsoft 365 E5')) {
        if ($appsRow) {
          $windows = ([string]$appsRow.Windows).Trim().ToLowerInvariant()
          $mac = ([string]$appsRow.Mac).Trim().ToLowerInvariant()
          if ($windows -notin @('yes','no') -or $mac -notin @('yes','no')) { $count.LocalAppsUnknown++ }
          elseif ($windows -eq 'no' -and $mac -eq 'no') { $count.LocalAppsInactive++ }
        }
        else { $count.LocalAppsUnknown++ }
      }
    }
    $count.RecoveryCandidates = $candidateUsers.Count
    $count.RecoveryUnknown = $unknownUsers.Count
    $count.RecoveryPrimaryPcUnknown = $unknownUsers.Count
    if ($intuneSource.Ready) {
      foreach ($userId in $candidateUsers.Keys) {
        if ($intunePrimaryPcUsers.ContainsKey($userId)) { $count.RecoveryPrimaryPc++ }
      }
    }
    else { $count.RecoveryPrimaryPcUnknown += $candidateUsers.Count }
    foreach ($userId in $candidateUsers.Keys) {
      $identity = if ($licenseIdentityByUser.ContainsKey($userId)) { $licenseIdentityByUser[$userId] } else { $null }
      $activeUser = if ($active.Ready -and $active.Rows.ContainsKey($userId) -and -not $active.Duplicates.ContainsKey($userId)) { $active.Rows[$userId] } else { $null }
      $upn = if ($activeUser -and $activeUser.'User principal name') { [string]$activeUser.'User principal name' } elseif ($identity) { [string]$identity.UserPrincipalName } else { '' }
      $displayName = if ($activeUser -and $activeUser.PSObject.Properties['Display name'] -and $activeUser.'Display name') { [string]$activeUser.'Display name' } elseif ($identity) { [string]$identity.DisplayName } else { '' }
      $detailUpn = $upn.Trim().ToLowerInvariant()
      $adActivityDate = $null
      $m365ActivityDate = $null
      $detailMailbox = if ($mailboxes.Ready -and $mailboxes.Rows.ContainsKey($userId) -and -not $mailboxes.Duplicates.ContainsKey($userId)) { $mailboxes.Rows[$userId] } else { $null }
      $isSharedMailbox = $detailMailbox -and ([string]$detailMailbox.RecipientTypeDetails).Trim() -eq 'SharedMailbox'
      if (-not $isSharedMailbox -and $activeUser -and $adSource.Ready) {
        $detailImmutable = ([string]$activeUser.OnPremisesImmutableId).Trim().ToLowerInvariant()
        $byImmutable = if ($detailImmutable -and $adByImmutable.ContainsKey($detailImmutable)) { $adByImmutable[$detailImmutable] } else { $null }
        $byUpn = if ($detailUpn -and -not $adDuplicateUpns.ContainsKey($detailUpn) -and $adByUpn.ContainsKey($detailUpn)) { $adByUpn[$detailUpn] } else { $null }
        if (-not ($byImmutable -and $byUpn -and -not [object]::ReferenceEquals($byImmutable,$byUpn)) -and
            -not ($detailUpn -and $adDuplicateUpns.ContainsKey($detailUpn) -and -not $byImmutable)) {
          $adMatch = if ($byImmutable) { $byImmutable } else { $byUpn }
          if ($adMatch) { $adActivityDate = ConvertTo-LicensesActivityDate $adMatch.LastLogonDate }
        }
      }
      $m365Report = $reports['M365_Users_Activity.csv']
      if (-not $isSharedMailbox -and $m365Report.Ready -and $detailUpn -and
          $m365Report.Rows.ContainsKey($detailUpn) -and -not $m365Report.Duplicates.ContainsKey($detailUpn)) {
        $m365ActivityRow = $m365Report.Rows[$detailUpn]
        if (([string]$m365ActivityRow.IsDeleted).Trim().ToLowerInvariant() -ne 'true') {
          $m365ActivityDate = ConvertTo-LicensesActivityDate $m365ActivityRow.LastActivityDate
        }
      }
      $recoveryDetails.Add([pscustomobject]@{
        License = $product.Name
        UserId = $userId
        UserPrincipalName = $upn
        DisplayName = $displayName
        RecoveryReason = [string]$candidateReasons[$userId]
        LastAdActivityDate = if ($adActivityDate) { $adActivityDate.ToString('yyyy-MM-dd') } else { 'N/D' }
        LastM365ActivityDate = if ($m365ActivityDate) { $m365ActivityDate.ToString('yyyy-MM-dd') } else { 'N/D' }
        PrimaryOnIntuneWindowsPc = if (-not $intuneSource.Ready) { 'N/D' } elseif ($intunePrimaryPcUsers.ContainsKey($userId)) { 'Yes' } else { 'No' }
        TargetSuites = (@($targetSuitesByUser[$userId].Keys | Sort-Object) -join ', ')
      })
    }
    [pscustomobject]@{ Product=$product.Name; Counts=$count; Available=$true }
  }
  $e3Review = [pscustomobject]@{ Available=$false; Assigned=0; Candidates=0; Unknown=0; Excluded=0; RecoveryExcluded=0; Reason='' }
  $e3Review.Assigned = @($productUsers['Microsoft 365 E3'].Keys | Where-Object { $null -eq $ScopeUsers -or $ScopeUsers.Contains($_) }).Count
  $e3Review.Available = $true
  $e3ReviewDetails = [System.Collections.Generic.List[object]]::new()
  $e3RecoveryIds = @{}
  foreach ($item in $recoveryDetails) { if ($item.License -eq 'Microsoft 365 E3') { $e3RecoveryIds[[string]$item.UserId] = $true } }
  $appsReport = $reports['M365_Apps_Usage_180D.csv']
  foreach ($userId in $productUsers['Microsoft 365 E3'].Keys) {
    if ($null -ne $ScopeUsers -and -not $ScopeUsers.Contains($userId)) { continue }
    if ($e3RecoveryIds.ContainsKey($userId)) { $e3Review.RecoveryExcluded++; continue }
    if ($targetSuitesByUser[$userId].Count -gt 1) { $e3Review.Excluded++; continue }
    if (-not $active.Ready -or $active.Duplicates.ContainsKey($userId) -or -not $active.Rows.ContainsKey($userId) -or
        -not $mailboxes.Ready -or $mailboxes.Duplicates.ContainsKey($userId) -or -not $mailboxes.Rows.ContainsKey($userId)) { $e3Review.Unknown++; continue }
    $user = $active.Rows[$userId]
    $mailbox = $mailboxes.Rows[$userId]
    $enabled = ([string]$user.AccountEnabled).Trim().ToLowerInvariant()
    $kind = ([string]$mailbox.RecipientTypeDetails).Trim()
    $identityStatus = ([string]$mailbox.NativeIdentityStatus).Trim()
    if ($enabled -notin @('true','false') -or -not $kind -or $identityStatus -ne 'Observed') { $e3Review.Unknown++; continue }
    if ($enabled -eq 'false' -or $kind -ne 'UserMailbox') { $e3Review.Excluded++; continue }
    $sizeGb = ConvertTo-LicensesMailboxSizeGb $mailbox.TotalItemSizeGB
    $archive = ([string]$mailbox.ArchiveStatus).Trim().ToLowerInvariant()
    $litigation = ([string]$mailbox.LitigationHoldEnabled).Trim().ToLowerInvariant()
    $retention = ([string]$mailbox.RetentionHoldEnabled).Trim().ToLowerInvariant()
    if ($null -eq $sizeGb -or $archive -notin @('none','disabled','false','active','enabled','true') -or
        $litigation -notin @('true','false') -or $retention -notin @('true','false')) { $e3Review.Unknown++; continue }
    if ($sizeGb -ge 2 -or $archive -in @('active','enabled','true') -or $litigation -eq 'true' -or $retention -eq 'true') { $e3Review.Excluded++; continue }
    $upn = ([string]$user.'User principal name').Trim().ToLowerInvariant()
    if (-not $upn -or -not $appsReport.Ready -or $appsReport.Duplicates.ContainsKey($upn) -or -not $appsReport.Rows.ContainsKey($upn) -or
        -not $oneDrive.Ready -or $oneDrive.Duplicates.ContainsKey($upn) -or -not $oneDrive.Rows.ContainsKey($upn)) { $e3Review.Unknown++; continue }
    $appsRow = $appsReport.Rows[$upn]
    $driveRow = $oneDrive.Rows[$upn]
    $windows = ([string]$appsRow.Windows).Trim().ToLowerInvariant()
    $mac = ([string]$appsRow.Mac).Trim().ToLowerInvariant()
    $deleted = ([string]$driveRow.'Is Deleted').Trim().ToLowerInvariant()
    $bytesText = ([string]$driveRow.'Storage Used (Byte)').Trim()
    $bytes = 0L
    if ($windows -notin @('yes','no') -or $mac -notin @('yes','no') -or $deleted -notin @('true','false') -or
        ($deleted -eq 'false' -and (-not [long]::TryParse($bytesText, [ref]$bytes) -or $bytes -lt 0))) { $e3Review.Unknown++; continue }
    if ($windows -eq 'yes' -or $mac -eq 'yes' -or $deleted -eq 'true' -or $bytes -ge 2GB) { $e3Review.Excluded++; continue }
    $e3Review.Candidates++
    $identity = if ($licenseIdentityByUser.ContainsKey($userId)) { $licenseIdentityByUser[$userId] } else { $null }
    $displayName = if ($user.PSObject.Properties['Display name'] -and $user.'Display name') { [string]$user.'Display name' } elseif ($identity) { [string]$identity.DisplayName } else { '' }
    $e3ReviewDetails.Add([pscustomobject]@{
      UserId = $userId
      UserPrincipalName = [string]$user.'User principal name'
      DisplayName = $displayName
      MailboxSizeGB = $sizeGb
      OneDriveUsedBytes = $bytes
      OneDriveUsedGB = [math]::Round(([decimal]$bytes / [decimal]1GB),4)
      ArchiveStatus = [string]$mailbox.ArchiveStatus
      LitigationHoldEnabled = [string]$mailbox.LitigationHoldEnabled
      RetentionHoldEnabled = [string]$mailbox.RetentionHoldEnabled
      WindowsAppsUse180d = [string]$appsRow.Windows
      MacAppsUse180d = [string]$appsRow.Mac
    })
  }
  if ($e3Review.Candidates + $e3Review.Unknown + $e3Review.Excluded + $e3Review.RecoveryExcluded -ne $e3Review.Assigned) {
    throw 'E3 to F3 review categories do not reconcile with assigned E3 users.'
  }
  if ($e3ReviewDetails.Count -ne $e3Review.Candidates) { throw 'E3 to F3 review details do not reconcile with candidate count.' }
  return [pscustomobject]@{ Rows=@($metricRows); RecoveryDetails=$recoveryDetails.ToArray(); DowngradeReview=$e3Review; DowngradeDetails=$e3ReviewDetails.ToArray() }
  }
  $tenantMeasure = & $measureScope $null

  # AD domain and country views are additive: their failure leaves the tenant report unchanged.
  $adScope = [pscustomobject]@{ Available=$false; Provisional=$false; Reason=[string]$adScopes.Reason; Users=@{}; ByDomain=@(); ByCountry=@(); Domains=@() }
  if ($adScopes.Available) {
    try {
      $recoveryUsers = @{}
      foreach ($item in $tenantMeasure.RecoveryDetails) { $recoveryUsers[[string]$item.UserId] = $true }
      $byDomain = @(Get-LicensesScopeBreakdown -AdScopes $adScopes -Dimension Domain -ProductUsers $productUsers -CopilotUsers $copilotUsers -RecoveryUsers $recoveryUsers)
      $byCountry = @(Get-LicensesScopeBreakdown -AdScopes $adScopes -Dimension Country -ProductUsers $productUsers -CopilotUsers $copilotUsers -RecoveryUsers $recoveryUsers)
      $domainUsers = @{}
      foreach ($userId in $adScopes.Users.Keys) {
        $scope = $adScopes.Users[$userId]
        if ($scope.Status -ne 'Matched') { continue }
        if (-not $domainUsers.ContainsKey($scope.Domain)) { $domainUsers[$scope.Domain] = @{} }
        $domainUsers[$scope.Domain][$userId] = $true
      }
      $recoveryByDomain = @{}
      foreach ($item in $tenantMeasure.RecoveryDetails) {
        $domain = [string](Get-LicensesUserScope -AdScopes $adScopes -UserId $item.UserId).Domain
        if (-not $recoveryByDomain.ContainsKey($domain)) { $recoveryByDomain[$domain] = 0 }
        $recoveryByDomain[$domain]++
      }
      $domains = foreach ($domain in @($domainUsers.Keys | Sort-Object)) {
        $measure = & $measureScope $domainUsers[$domain]
        $expected = if ($recoveryByDomain.ContainsKey($domain)) { $recoveryByDomain[$domain] } else { 0 }
        if (@($measure.RecoveryDetails).Count -ne $expected) { throw "Recovery candidates of AD domain $domain do not reconcile with the tenant report." }
        $domainGap = Get-LicensesMailboxGapSummary -MailboxSource $sharedSource -OnPremSource $onPremSource -ActiveSource $activeSource -ExpectedTenantKey $ExpectedTenantKey -TargetSuitesByUser $targetSuitesByUser -AllSkusByUser $allSkusByUser -ScopeUserIds $domainUsers[$domain] -ReadCache $readCache
        $domainAdGap = Get-LicensesAdAccountActivitySummary -MailboxGap $domainGap -AdSource $adSource -AdByImmutable $adByImmutable -AdByUpn $adByUpn -DuplicateAdUpns $adDuplicateUpns -Cutoff $AsOfUtc.Date.AddDays(-90)
        [pscustomobject]@{ Domain=$domain; Rows=@($measure.Rows); DowngradeReview=$measure.DowngradeReview; DowngradeCount=@($measure.DowngradeDetails).Count; MailboxGap=$domainGap; AdGapActivity=$domainAdGap }
      }
      $adScope = [pscustomobject]@{ Available=$true; Provisional=[bool]$adScopes.Provisional; Reason=''; Users=$adScopes.Users; ByDomain=$byDomain; ByCountry=$byCountry; Domains=@($domains) }
    }
    catch {
      $adScope.Reason = $_.Exception.Message
      WriteLog -Message ("License views by AD domain and country unavailable: {0}" -f $adScope.Reason) 'WARNING'
    }
  }
  # Additive: user mailboxes convertible to shared, classified by the prepared batch and revalidated on this run.
  $conversionBatch = Get-LicensesSharedConversionBatch -Folder $CsvFolderPath -TenantKey $ExpectedTenantKey -AsOfUtc $AsOfUtc
  $sharedConversion = Get-LicensesSharedConversionDetails -Batch $conversionBatch -ActiveSource $activeSource -ExpectedTenantKey $ExpectedTenantKey `
    -AllSkusByUser $allSkusByUser -TargetSuitesByUser $targetSuitesByUser -RecoveryDetails @($tenantMeasure.RecoveryDetails) -ReadCache $readCache
  return [pscustomobject]@{ Rows=@($tenantMeasure.Rows); RecoveryDetails=$tenantMeasure.RecoveryDetails; DowngradeReview=$tenantMeasure.DowngradeReview; DowngradeDetails=$tenantMeasure.DowngradeDetails; Sources=$sources.ToArray(); SharedSourceReady=$mailboxes.Ready; IntuneSourceReady=$intuneSource.Ready; AdSourceForced=$adSource.Forced; MailboxGap=$mailboxGap; AdGapActivity=$adGapActivity; AdScope=$adScope; SharedConversion=$sharedConversion }
}

function Format-LicensesMetric {
  param(
    [AllowNull()]$Counts,
    [Parameter(Mandatory)][string]$ValueName,
    [Parameter(Mandatory)][string]$UnknownName,
    [bool]$Available
  )
  if (-not $Available -or $null -eq $Counts) { return 'N/D' }
  $value = [long]$Counts[$ValueName]
  $unknown = [long]$Counts[$UnknownName]
  if ($unknown -eq 0) { return [string]$value }
  if ($value -eq 0 -and $unknown -eq [long]$Counts.Assigned) { return "N/D ($unknown)" }
  return "$value (N/D: $unknown)"
}

function Get-LicensesAssignmentIssues {
  param(
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)][string]$TenantKey,
    [Parameter(Mandatory)][object[]]$TenantRows,
    [Parameter(Mandatory)][datetimeoffset]$LicenseSnapshotUtc,
    [datetime]$AsOfUtc = [datetime]::UtcNow,
    [AllowNull()]$CurrentRunPublication
  )
  $productParts = [ordered]@{
    'Microsoft 365 F1' = @('M365_F1','M365_F1_COMM')
    'Microsoft 365 F3' = @('SPE_F1')
    'Microsoft 365 E3' = @('SPE_E3')
    'Microsoft 365 E5' = @('SPE_E5')
  }
  $counts = [ordered]@{}
  foreach ($product in $productParts.Keys) { $counts[$product] = [ordered]@{ CapacityWait=0; OtherErrors=0 } }
  $specs = @(
    @{File='M365_Licenses_AssignmentPaths.csv'; Columns=@('TenantKey','UserId','SkuId','AssignedByGroupId','AssignmentRoute','AssignmentState','AssignmentError','LastUpdatedDateTime'); Receipt='SmartInventory_SmartM365-Licences-Inventory.current.json.txt'},
    @{File='M365_Licenses_Users.csv'; Columns=@('TenantKey','UserId','SkuPartNumber'); Receipt='SmartInventory_SmartM365-Licences-Inventory.current.json.txt'},
    @{File='M365_Users_Active.csv'; Columns=@('TenantKey','Object Id','User principal name','Display name','AccountEnabled','UserType'); Receipt='SmartInventory_SmartM365-ActiveUsers-Inventory.current.json.txt'},
    @{File='M365_EntraGroups_All.csv'; Columns=@('TenantKey','GroupId','DisplayName'); Receipt='SmartInventory_SmartM365-Licences-Inventory.current.json.txt'}
  )
  $sources = [System.Collections.Generic.List[object]]::new()
  foreach ($spec in $specs) {
    $source = Get-LicensesCsvSource -Folder $Folder -FileName $spec.File -Columns $spec.Columns -AsOfUtc $AsOfUtc -CollectorManifestName $spec.Receipt -RequireFileReceipt -CurrentRunPublication $CurrentRunPublication
    if ($source.Ready -and $spec.File -ne 'M365_Users_Active.csv' -and
        [math]::Abs(($source.ModifiedUtc - $LicenseSnapshotUtc.UtcDateTime).TotalHours) -gt 24) {
      $source.Ready = $false
      $source.Reason = 'assignment source does not match the tenant snapshot date (over 24 hours apart)'
    }
    $sources.Add($source)
  }
  $result = [pscustomobject]@{ Available=$false; Reason=''; Counts=$counts; Rows=@(); Sources=$sources.ToArray() }
  $rejected = @($sources | Where-Object { -not $_.Ready })
  if ($rejected.Count -gt 0) {
    $result.Reason = (@($rejected | ForEach-Object { '{0}: {1}' -f $_.Name,$_.Reason }) -join '; ')
    return $result
  }
  $runIds = @($sources | Where-Object { $_.Name -ne 'M365_Users_Active.csv' } | ForEach-Object { [string]$_.Proof.RunId } | Sort-Object -Unique)
  if ($runIds.Count -ne 1 -or [string]::IsNullOrWhiteSpace($runIds[0])) {
    $result.Reason = 'license assignment files do not share one completed collection run'
    return $result
  }
  try {
    $skuProduct = @{}
    foreach ($tenantRow in $TenantRows) {
      $suite = Get-LicensesSuiteProduct -SkuId $tenantRow.Id -SkuPartNumber $tenantRow.TenantSkuPartNumber
      foreach ($product in $productParts.Keys) {
        if ($suite -ne $product) { continue }
        $skuId = ([string]$tenantRow.Id).Trim().ToLowerInvariant()
        if (-not $skuId) { throw "Tenant SKU ID is missing for $product." }
        if ($skuProduct.ContainsKey($skuId) -and $skuProduct[$skuId] -ne $product) { throw "Tenant SKU ID maps to multiple target suites: $skuId" }
        $skuProduct[$skuId] = $product
      }
    }
    $effective = @{}
    foreach ($row in (Import-LicensesSourceCsv -Source $sources[1])) {
      if ([string]$row.TenantKey -ine $TenantKey) { throw 'another tenant is present in effective license assignments' }
      $userId = ([string]$row.UserId).Trim().ToLowerInvariant()
      $suite = Get-LicensesSuiteProduct -SkuId (Get-LicensesOptionalProperty $row 'SkuId') -SkuPartNumber $row.SkuPartNumber
      if (-not $userId) { throw 'effective license assignment has no UserId' }
      foreach ($product in $productParts.Keys) {
        if ($suite -eq $product) { $effective["$userId|$product"] = $true; break }
      }
    }
    $paths = @{}
    $wantedUsers = @{}
    foreach ($row in (Import-LicensesSourceCsv -Source $sources[0])) {
      if ([string]$row.TenantKey -ine $TenantKey) { throw 'another tenant is present in license assignment paths' }
      $skuId = ([string]$row.SkuId).Trim().ToLowerInvariant()
      if (-not $skuProduct.ContainsKey($skuId)) { continue }
      $state = ([string]$row.AssignmentState).Trim()
      $errorCode = ([string]$row.AssignmentError).Trim()
      if ($state -notin @('Error','ActiveWithError') -and $errorCode -in @('','None')) { continue }
      $userId = ([string]$row.UserId).Trim().ToLowerInvariant()
      if (-not $userId) { throw 'failed license assignment has no UserId' }
      $groupId = ([string]$row.AssignedByGroupId).Trim()
      $route = ([string]$row.AssignmentRoute).Trim()
      if (($groupId -and $route -ne 'Group') -or (-not $groupId -and $route -ne 'Direct')) { throw 'failed license assignment route differs from its group ID' }
      $product = $skuProduct[$skuId]
      $hasEffective = $effective.ContainsKey("$userId|$product")
      $category = if ($errorCode -eq 'CountViolation' -and -not $hasEffective) { 'Capacity wait' } else { 'Licensing error' }
      $key = "$userId|$product|$category|$errorCode"
      if (-not $paths.ContainsKey($key)) { $paths[$key] = [System.Collections.Generic.List[object]]::new() }
      $paths[$key].Add([pscustomobject]@{ UserId=$userId; Product=$product; SkuId=$skuId; Category=$category; ErrorCode=$errorCode; State=$state; GroupId=$groupId; Route=$route; Updated=[string]$row.LastUpdatedDateTime; HasEffective=$hasEffective })
      $wantedUsers[$userId] = $true
    }
    $users = Read-LicensesIndexedSource -Source $sources[2] -ExpectedTenantKey $TenantKey -KeyColumn 'Object Id' -WantedKeys $wantedUsers -AsOfUtc $AsOfUtc
    if (-not $users.Ready) { throw "Active user source: $($users.Source.Reason)" }
    $groups = @{}
    foreach ($row in (Import-LicensesSourceCsv -Source $sources[3])) {
      if ([string]$row.TenantKey -ine $TenantKey) { throw 'another tenant is present in licensing groups' }
      $groupId = ([string]$row.GroupId).Trim().ToLowerInvariant()
      if (-not $groupId -or $groups.ContainsKey($groupId)) { throw 'licensing group ID is missing or duplicated' }
      $groups[$groupId] = [string]$row.DisplayName
    }
    $rows = foreach ($key in ($paths.Keys | Sort-Object)) {
      $items = @($paths[$key])
      $first = $items[0]
      $identity = if ($users.Rows.ContainsKey($first.UserId) -and -not $users.Duplicates.ContainsKey($first.UserId)) { $users.Rows[$first.UserId] } else { $null }
      $groupIds = @($items.GroupId | Where-Object { $_ } | Sort-Object -Unique)
      $groupNames = @($groupIds | ForEach-Object { if ($groups.ContainsKey($_.ToLowerInvariant())) { $groups[$_.ToLowerInvariant()] } else { 'N/D' } })
      [pscustomobject][ordered]@{
        Product=$first.Product; Category=$first.Category; UserId=$first.UserId
        UserPrincipalName=if ($identity) { [string]$identity.'User principal name' } else { '' }
        DisplayName=if ($identity) { [string]$identity.'Display name' } else { '' }
        IdentityStatus=if ($users.Duplicates.ContainsKey($first.UserId)) { 'Ambiguous' } elseif ($identity) { 'Matched' } else { 'Not found' }
        AccountEnabled=if ($identity) { [string]$identity.AccountEnabled } else { '' }
        UserType=if ($identity) { [string]$identity.UserType } else { '' }
        SkuIds=(@($items.SkuId | Sort-Object -Unique) -join ';')
        AssignmentStates=(@($items.State | Sort-Object -Unique) -join ';')
        AssignmentError=$first.ErrorCode; AssignmentRoutes=(@($items.Route | Sort-Object -Unique) -join ';')
        AssignedByGroupIds=($groupIds -join ';'); AssignedByGroupNames=($groupNames -join ';')
        HasEffectiveTargetSuite=[bool]$first.HasEffective
        LastUpdatedDateTime=(@($items.Updated | Where-Object { $_ } | Sort-Object -Descending | Select-Object -First 1) -join '')
        AssignmentPaths=$items.Count
      }
    }
    foreach ($product in $productParts.Keys) {
      $counts[$product].CapacityWait = @($rows | Where-Object { $_.Product -eq $product -and $_.Category -eq 'Capacity wait' } | Select-Object -ExpandProperty UserId -Unique).Count
      $counts[$product].OtherErrors = @($rows | Where-Object { $_.Product -eq $product -and $_.Category -eq 'Licensing error' } | Select-Object -ExpandProperty UserId -Unique).Count
    }
    $result.Available = $true
    $result.Rows = @($rows)
  }
  catch { $result.Reason = $_.Exception.Message; $result.Rows = @() }
  return $result
}

function Get-LicensesAlertSummary {
  param([AllowNull()]$AssignmentIssues)
  $products = [ordered]@{ F1='Microsoft 365 F1'; F3='Microsoft 365 F3'; E3='Microsoft 365 E3'; E5='Microsoft 365 E5' }
  $result = [pscustomobject]@{
    AwaitingCapacity='N/D'; LicensingErrors='N/D'
    AwaitingBreakdown='F1 N/D · F3 N/D · E3 N/D · E5 N/D'
    ErrorsBreakdown='F1 N/D · F3 N/D · E3 N/D · E5 N/D'
  }
  if (-not $AssignmentIssues -or -not $AssignmentIssues.Available) { return $result }

  $waitingUsers = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
  $errorUsers = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
  foreach ($row in @($AssignmentIssues.Rows)) {
    if ($row.Category -eq 'Capacity wait') { [void]$waitingUsers.Add([string]$row.UserId) }
    elseif ($row.Category -eq 'Licensing error') { [void]$errorUsers.Add([string]$row.UserId) }
  }
  $result.AwaitingCapacity = [string]$waitingUsers.Count
  $result.LicensingErrors = [string]$errorUsers.Count
  $result.AwaitingBreakdown = (@(foreach ($label in $products.Keys) { '{0} {1}' -f $label,[long]$AssignmentIssues.Counts[$products[$label]].CapacityWait }) -join ' · ')
  $result.ErrorsBreakdown = (@(foreach ($label in $products.Keys) { '{0} {1}' -f $label,[long]$AssignmentIssues.Counts[$products[$label]].OtherErrors }) -join ' · ')
  return $result
}

function New-LicensesRecoveryWorkbook {
  param(
    [Parameter(Mandatory)][string]$Path,
    [Parameter(Mandatory)][object[]]$SummaryRows,
    [AllowNull()]$Usage,
    [AllowNull()]$AssignmentIssues,
    [Parameter(Mandatory)][string]$CollectedAtUtc,
    [string]$ScopeLabel = '',
    [string]$ScopeDomain = '',
    [string]$SnapshotId = '',
    # UserId -> AD domain and country; adds those columns when the report carries its AD views.
    [AllowNull()][System.Collections.IDictionary]$UserScopes
  )

  Initialize-SmartM365ImportExcel | Out-Null
  $usageByProduct = @{}
  if ($Usage) { foreach ($item in $Usage.Rows) { $usageByProduct[$item.Product] = $item } }
  $details = @(if ($Usage -and $Usage.RecoveryDetails) { $Usage.RecoveryDetails })
  $downgradeDetails = @(if ($Usage -and $Usage.DowngradeDetails) { $Usage.DowngradeDetails })
  $downgradeReview = if ($Usage) { $Usage.DowngradeReview } else { $null }
  if ($downgradeReview -and $downgradeReview.Available -and
      [long]$downgradeReview.Candidates -ne $downgradeDetails.Count) {
    throw ("E3 to F3 review detail count differs from the email KPI: {0} versus {1}." -f $downgradeDetails.Count,$downgradeReview.Candidates)
  }
  $summary = foreach ($product in $SummaryRows) {
    $metric = if ($usageByProduct.ContainsKey($product.Product)) { $usageByProduct[$product.Product] } else { $null }
    $available = ($metric -and $metric.Available)
    $expected = if ($available) { [long]$metric.Counts.RecoveryCandidates } else { $null }
    $actual = @($details | Where-Object License -eq $product.Product).Count
    if ($available -and $expected -ne $actual) {
      throw ("Recovery detail count differs from the email KPI for {0}: {1} versus {2}." -f $product.Product,$actual,$expected)
    }
    [ordered]@{
      'License' = $product.Product
      'Recovery candidates' = if ($available) { $expected } else { 'N/D' }
      'Not qualified' = if ($available) { [long]$metric.Counts.RecoveryUnknown } else { 'N/D' }
      'E3 to F3 review' = if ($product.Product -ne 'Microsoft 365 E3') { 'N/A' } elseif ($downgradeReview -and $downgradeReview.Available) { [long]$downgradeReview.Candidates } else { 'N/D' }
      'Awaiting license' = if ($AssignmentIssues -and $AssignmentIssues.Available) { [long]$AssignmentIssues.Counts[$product.Product].CapacityWait } else { 'N/D' }
      'Licensing errors' = if ($AssignmentIssues -and $AssignmentIssues.Available) { [long]$AssignmentIssues.Counts[$product.Product].OtherErrors } else { 'N/D' }
      'Qualification' = if (-not $available) { 'Source not qualified' } else { 'Qualified' }
    }
  }

  # Email palette: navy title, slate text, teal accent, blue-grey table headers and borders.
  $color = { param([string]$Hex) $value = [Convert]::ToInt32($Hex.TrimStart('#'), 16); [System.Drawing.Color]::FromArgb(255, ($value -shr 16) -band 255, ($value -shr 8) -band 255, $value -band 255) }
  $palette = @{ Navy='#0f172a'; Text='#334155'; Muted='#64748b'; Teal='#0f766e'; Head='#eaf1f8'; HeadBorder='#cbd5e1'; Row='#e2e8f0'; Band='#f8fafc'; Panel='#eff6f8'; PanelBorder='#cbdfe2'; Link='#2563eb' }
  $fontName = 'Segoe UI'
  $setFill = { param($Range, [string]$Hex) $Range.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid; $Range.Style.Fill.BackgroundColor.SetColor((& $color $Hex)) }
  $setFont = { param($Range, [double]$Size, [string]$Hex, [bool]$Bold) $Range.Style.Font.Name = $fontName; $Range.Style.Font.Size = $Size; $Range.Style.Font.Color.SetColor((& $color $Hex)); $Range.Style.Font.Bold = $Bold }
  $safeText = { param($Value) $text = [string]$Value; if ($text -match '^\s*[=+\-@]') { "'$text" } else { $text } }
  $scopeLookup = { param($UserId) $key = ([string]$UserId).Trim().ToLowerInvariant(); if ($UserScopes -and $key -and $UserScopes.Contains($key)) { $UserScopes[$key] } else { $null } }
  $withDomain = [bool]($UserScopes -and -not $ScopeDomain)
  $withCountry = [bool]$UserScopes
  $scopeColumns = {
    param($UserId)
    $scope = & $scopeLookup $UserId
    $values = [ordered]@{}
    if ($withDomain) { $values['AD domain'] = if ($scope) { [string]$scope.Domain } else { 'N/D' } }
    if ($withCountry) { $values['Country'] = if ($scope) { [string]$scope.Country } else { 'N/D' } }
    return $values
  }
  $collected = [datetimeoffset]::MinValue
  $collectedText = if ([datetimeoffset]::TryParse($CollectedAtUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$collected)) { $collected.ToUniversalTime().ToString('yyyy-MM-dd HH:mm') } else { $CollectedAtUtc }
  $snapshotText = if ($SnapshotId) { 'Snapshot {0} UTC ({1})' -f $collectedText, $SnapshotId } else { 'Snapshot {0} UTC' -f $collectedText }
  $scopeText = if ($ScopeDomain) { 'AD domain {0}' -f $ScopeDomain } elseif ($ScopeLabel) { $ScopeLabel } else { 'Tenant' }

  # Data sheets: one Excel table from A1 so sorting and filtering stay native; banding survives a sort.
  $writeSheet = {
    param($Package, [string]$Name, [string]$TableName, [object[]]$Columns, [object[]]$Rows, [string]$TabHex)
    $sheet = $Package.Workbook.Worksheets.Add($Name)
    $sheet.TabColor = & $color $TabHex
    for ($c = 0; $c -lt $Columns.Count; $c++) {
      $sheet.Cells[1, ($c + 1)].Value = $Columns[$c].Header
      $sheet.Column($c + 1).Width = $Columns[$c].Width
    }
    $last = [Math]::Max(1, $Rows.Count + 1)
    for ($r = 0; $r -lt $Rows.Count; $r++) {
      for ($c = 0; $c -lt $Columns.Count; $c++) { $sheet.Cells[($r + 2), ($c + 1)].Value = $Rows[$r][$Columns[$c].Header] }
    }
    $all = $sheet.Cells[1, 1, $last, $Columns.Count]
    & $setFont $all 10 $palette.Text $false
    $all.Style.VerticalAlignment = [OfficeOpenXml.Style.ExcelVerticalAlignment]::Top
    $header = $sheet.Cells[1, 1, 1, $Columns.Count]
    & $setFill $header $palette.Head
    & $setFont $header 10 $palette.Text $true
    $header.Style.WrapText = $true
    $header.Style.VerticalAlignment = [OfficeOpenXml.Style.ExcelVerticalAlignment]::Bottom
    $header.Style.Border.Bottom.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Medium
    $header.Style.Border.Bottom.Color.SetColor((& $color $palette.HeadBorder))
    $sheet.Row(1).Height = 32
    for ($c = 0; $c -lt $Columns.Count; $c++) {
      if ($Rows.Count -eq 0) { continue }
      $range = $sheet.Cells[2, ($c + 1), $last, ($c + 1)]
      if ($Columns[$c]['Format']) { $range.Style.Numberformat.Format = $Columns[$c]['Format'] }
      if ($Columns[$c]['Wrap']) { $range.Style.WrapText = $true }
      if ($Columns[$c]['Center']) { $range.Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::Center }
    }
    if ($Rows.Count -gt 0) {
      $body = $sheet.Cells[2, 1, $last, $Columns.Count]
      $body.Style.Border.Bottom.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thin
      $body.Style.Border.Bottom.Color.SetColor((& $color $palette.Row))
      # Range first: Windows PowerShell 5.1 (SmartInventory.cmd catalog check) cannot parse a multi-index inside method arguments.
      $tableRange = $sheet.Cells[1, 1, $last, $Columns.Count]
      $table = $sheet.Tables.Add($tableRange, $TableName)
      $table.TableStyle = [OfficeOpenXml.Table.TableStyles]::None
      $table.ShowFilter = $true
    }
    $sheet.View.FreezePanes(2, 1)
    $sheet.PrinterSettings.Orientation = [OfficeOpenXml.eOrientation]::Landscape
    $sheet.PrinterSettings.FitToPage = $true
    $sheet.PrinterSettings.FitToWidth = 1
    $sheet.PrinterSettings.FitToHeight = 0
    $sheet.PrinterSettings.RepeatRows = [OfficeOpenXml.ExcelAddress]::new('$1:$1')
    $sheet.HeaderFooter.OddFooter.LeftAlignedText = '{0} | {1}' -f $scopeText, $snapshotText
    $sheet.HeaderFooter.OddFooter.RightAlignedText = 'Page &P of &N'
    return $sheet
  }
  $addRule = {
    param($Sheet, [string]$Address, [string]$Formula, [string]$FillHex, [string]$FontHex, [bool]$Bold, [int]$Priority)
    $rule = $Sheet.ConditionalFormatting.AddExpression([OfficeOpenXml.ExcelAddress]::new($Address))
    $rule.Formula = $Formula
    $rule.Priority = $Priority
    if ($FillHex) { $rule.Style.Fill.BackgroundColor.Color = & $color $FillHex }
    if ($FontHex) { $rule.Style.Font.Color.Color = & $color $FontHex }
    if ($Bold) { $rule.Style.Font.Bold = $true }
  }
  $columnLetter = { param([int]$Index) [OfficeOpenXml.ExcelCellAddress]::new(1, $Index).Address -replace '\d', '' }
  $band = {
    param($Sheet, [int]$Rows, [int]$Columns)
    if ($Rows -eq 0) { return }
    & $addRule $Sheet ('A2:{0}{1}' -f (& $columnLetter $Columns), ($Rows + 1)) 'MOD(ROW(),2)=0' $palette.Band '' $false 100
  }
  $indexOf = { param([object[]]$Columns, [string]$Header) for ($i = 0; $i -lt $Columns.Count; $i++) { if ($Columns[$i].Header -ceq $Header) { return $i + 1 } }; return 0 }

  if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
  $package = Open-ExcelPackage -Path $Path -Create -ErrorAction Stop
  try {
    # Overview: the email header, KPI tiles, recovery by license and the sheet guide.
    $overview = $package.Workbook.Worksheets.Add('Overview')
    $overview.TabColor = & $color $palette.Teal
    $overview.View.ShowGridLines = $false
    $overview.Column(1).Width = 2
    $overview.Column(2).Width = 20
    for ($c = 3; $c -le 13; $c++) { $overview.Column($c).Width = 13 }
    $overview.Cells['B2'].Value = 'MICROSOFT 365 {0} LICENSE SUMMARY' -f [char]0x00B7
    & $setFont $overview.Cells['B2'] 9 $palette.Teal $true
    $overview.Cells['B3'].Value = 'License recovery workbook'
    & $setFont $overview.Cells['B3'] 20 $palette.Navy $true
    $overview.Row(3).Height = 30
    $overview.Cells['B4'].Value = '{0}  {1}  {2}' -f $scopeText, [char]0x00B7, $snapshotText
    & $setFont $overview.Cells['B4'] 10 $palette.Muted $false
    if ($ScopeDomain) {
      $overview.Cells['B5'].Value = 'Users, alerts, recovery and review rows count only accounts attributed to this AD domain. Subscription units are tenant-wide.'
      & $setFont $overview.Cells['B5'] 9 $palette.Muted $false
      $overview.Cells['B5'].Style.Font.Italic = $true
    }

    $metric = { param([string]$Product, [string]$Value, [string]$Unknown) $m = if ($usageByProduct.ContainsKey($Product)) { $usageByProduct[$Product] } else { $null }; Format-LicensesMetric -Counts $(if ($m) { $m.Counts } else { $null }) -ValueName $Value -UnknownName $Unknown -Available ($m -and $m.Available) }
    $f3f1 = 'N/D'
    $f3f1Counts = @{ Assigned=0; RecoveryCandidates=0; RecoveryUnknown=0 }
    $f3f1Ready = $true
    foreach ($name in @('Microsoft 365 F3','Microsoft 365 F1')) {
      if (-not $usageByProduct.ContainsKey($name) -or -not $usageByProduct[$name].Available) { $f3f1Ready = $false; continue }
      foreach ($key in @('Assigned','RecoveryCandidates','RecoveryUnknown')) { $f3f1Counts[$key] += [long]$usageByProduct[$name].Counts[$key] }
    }
    $f3f1 = Format-LicensesMetric -Counts $f3f1Counts -ValueName 'RecoveryCandidates' -UnknownName 'RecoveryUnknown' -Available $f3f1Ready
    $alerts = Get-LicensesAlertSummary -AssignmentIssues $AssignmentIssues
    $review = if ($downgradeReview -and $downgradeReview.Available) { [string]$downgradeReview.Candidates } else { 'N/D' }
    $tiles = @(
      @{ Value=(& $metric 'Microsoft 365 E5' 'RecoveryCandidates' 'RecoveryUnknown'); Label='Recovery candidates E5'; Note=''; Accent='#7c3aed'; Ink='#6d28d9' }
      @{ Value=(& $metric 'Microsoft 365 E3' 'RecoveryCandidates' 'RecoveryUnknown'); Label='Recovery candidates E3'; Note=''; Accent='#2563eb'; Ink='#1d4ed8' }
      @{ Value=$f3f1; Label='Recovery candidates F3/F1'; Note=''; Accent='#0f766e'; Ink='#0f766e' }
      @{ Value=$review; Label='E3 to F3 review'; Note='Manual review'; Accent='#d97706'; Ink='#b45309' }
      @{ Value=[string]$alerts.AwaitingCapacity; Label='Awaiting capacity'; Note=[string]$alerts.AwaitingBreakdown; Accent='#d97706'; Ink='#b45309' }
      @{ Value=[string]$alerts.LicensingErrors; Label='Licensing errors'; Note=[string]$alerts.ErrorsBreakdown; Accent='#dc2626'; Ink='#b91c1c' }
    )
    $panel = $overview.Cells['B7:M11']
    & $setFill $panel $palette.Panel
    for ($t = 0; $t -lt $tiles.Count; $t++) {
      $first = 2 + 2 * $t
      $tile = $overview.Cells[8, $first, 10, ($first + 1)]
      & $setFill $tile '#ffffff'
      $overview.Cells[8, $first, 10, $first].Style.Border.Left.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thick
      $overview.Cells[8, $first, 10, $first].Style.Border.Left.Color.SetColor((& $color $tiles[$t].Accent))
      foreach ($line in @(@{ Row=8; Text=$tiles[$t].Value; Size=20; Hex=$tiles[$t].Ink; Bold=$true }, @{ Row=9; Text=$tiles[$t].Label; Size=10; Hex=$palette.Text; Bold=$false }, @{ Row=10; Text=$tiles[$t].Note; Size=8; Hex=$palette.Muted; Bold=$false })) {
        $cell = $overview.Cells[$line.Row, $first, $line.Row, ($first + 1)]
        $cell.Merge = $true
        $cell.Value = $line.Text
        & $setFont $cell $line.Size $line.Hex $line.Bold
        $cell.Style.Indent = 1
        $cell.Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::Left
        $cell.Style.WrapText = $line.Row -eq 10
      }
    }
    $overview.Row(8).Height = 30
    $overview.Row(10).Height = 24

    $overview.Cells['B13'].Value = 'Recovery by license'
    & $setFont $overview.Cells['B13'] 13 $palette.Navy $true
    $summaryHeaders = @('License','Recovery candidates','Not qualified','E3 to F3 review','Awaiting license','Licensing errors','Qualification')
    for ($c = 0; $c -lt $summaryHeaders.Count; $c++) { $overview.Cells[14, (2 + $c)].Value = $summaryHeaders[$c] }
    $summaryRowsOut = @($summary)
    for ($r = 0; $r -lt $summaryRowsOut.Count; $r++) {
      for ($c = 0; $c -lt $summaryHeaders.Count; $c++) { $overview.Cells[(15 + $r), (2 + $c)].Value = $summaryRowsOut[$r][$summaryHeaders[$c]] }
    }
    $summaryLast = 14 + $summaryRowsOut.Count
    $summaryRange = $overview.Cells[14, 2, $summaryLast, (1 + $summaryHeaders.Count)]
    & $setFont $summaryRange 10 $palette.Text $false
    $summaryHead = $overview.Cells[14, 2, 14, (1 + $summaryHeaders.Count)]
    & $setFill $summaryHead $palette.Head
    & $setFont $summaryHead 10 $palette.Text $true
    $summaryHead.Style.WrapText = $true
    $summaryHead.Style.Border.Bottom.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Medium
    $summaryHead.Style.Border.Bottom.Color.SetColor((& $color $palette.HeadBorder))
    $overview.Row(14).Height = 30
    if ($summaryRowsOut.Count -gt 0) {
      $summaryBody = $overview.Cells[15, 2, $summaryLast, (1 + $summaryHeaders.Count)]
      $summaryBody.Style.Border.Bottom.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thin
      $summaryBody.Style.Border.Bottom.Color.SetColor((& $color $palette.Row))
      $overview.Cells[15, 2, $summaryLast, 2].Style.Font.Bold = $true
      $overview.Cells[15, 3, $summaryLast, 3].Style.Font.Color.SetColor((& $color $palette.Teal))
      $overview.Cells[15, 3, $summaryLast, 3].Style.Font.Bold = $true
      $overview.Cells[15, 3, $summaryLast, 7].Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::Center
      $summaryTable = $overview.Tables.Add($summaryRange, 'LicenseRecoverySummary')
      $summaryTable.TableStyle = [OfficeOpenXml.Table.TableStyles]::None
      $summaryTable.ShowFilter = $false
    }

    $guideRow = $summaryLast + 3
    $overview.Cells[$guideRow, 2].Value = 'Contents'
    & $setFont $overview.Cells[$guideRow, 2] 13 $palette.Navy $true
    $guide = @(
      @{ Sheet='Recovery candidates'; Text='One row per qualified recovery candidate and suite, with the reason, primary Intune PC and last activity dates.' }
      @{ Sheet='E3 to F3 review'; Text='Enabled E3 user mailboxes meeting every downgrade check; a manual review list, not recoverable licenses.' }
      @{ Sheet='Shared conversion'; Text='User mailboxes used only through delegates (Strong candidates, licensed Review): convert to shared before removing a license.' }
      @{ Sheet='Awaiting licenses'; Text='Users waiting for capacity on a F1/F3/E3/E5 assignment (CountViolation without an effective suite).' }
      @{ Sheet='Licensing errors'; Text='Other failed assignment paths, with error codes and assigning groups.' }
    )
    for ($g = 0; $g -lt $guide.Count; $g++) {
      $row = $guideRow + 1 + $g
      $link = $overview.Cells[$row, 2]
      $link.Hyperlink = [OfficeOpenXml.ExcelHyperLink]::new(("'{0}'!A1" -f $guide[$g].Sheet), $guide[$g].Sheet)
      $link.Value = $guide[$g].Sheet
      & $setFont $link 10 $palette.Link $true
      $link.Style.Font.UnderLine = $true
      $text = $overview.Cells[$row, 3, $row, 13]
      $text.Merge = $true
      $text.Value = $guide[$g].Text
      & $setFont $text 10 $palette.Text $false
    }
    $noteRow = $guideRow + $guide.Count + 2
    $note = $overview.Cells[$noteRow, 2, ($noteRow + 1), 13]
    $note.Merge = $true
    $note.Value = 'These are indicators, not removals. Before removing a license, confirm advanced features, the assignment path (direct or group) and the commercial contract. Indicators overlap and must not be added together. N/D means a source or identity could not be qualified.'
    & $setFill $note $palette.Band
    & $setFont $note 9 $palette.Text $false
    $note.Style.WrapText = $true
    $note.Style.VerticalAlignment = [OfficeOpenXml.Style.ExcelVerticalAlignment]::Center
    $note.Style.Border.Left.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thick
    $note.Style.Border.Left.Color.SetColor((& $color '#94a3b8'))
    $overview.Row($noteRow).Height = 22
    $overview.Row($noteRow + 1).Height = 22
    $overview.PrinterSettings.Orientation = [OfficeOpenXml.eOrientation]::Landscape
    $overview.PrinterSettings.FitToPage = $true
    $overview.PrinterSettings.FitToWidth = 1
    $overview.PrinterSettings.FitToHeight = 1
    $overview.HeaderFooter.OddFooter.LeftAlignedText = '{0} | {1}' -f $scopeText, $snapshotText

    $identity = @(
      @{ Header='User ID'; Width=38 }, @{ Header='User principal name'; Width=36 }, @{ Header='Display name'; Width=28 }
    )
    $scopeHeaders = @()
    if ($withDomain) { $scopeHeaders += @{ Header='AD domain'; Width=20 } }
    if ($withCountry) { $scopeHeaders += @{ Header='Country'; Width=16 } }

    $candidateColumns = @(@{ Header='License'; Width=18 }) + $identity + $scopeHeaders + @(
      @{ Header='Recovery reason'; Width=34; Wrap=$true }, @{ Header='Last AD logon'; Width=14; Format='yyyy-mm-dd'; Center=$true },
      @{ Header='Last M365 activity'; Width=14; Format='yyyy-mm-dd'; Center=$true }, @{ Header='Primary Intune PC'; Width=12; Center=$true },
      @{ Header='Target suites'; Width=32; Wrap=$true })
    $toDate = { param($Text) $value = ([string]$Text).Trim(); if ($value -and $value -ne 'N/D') { [datetime]::ParseExact($value,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture) } else { $null } }
    $candidateRows = @(foreach ($item in ($details | Sort-Object License,UserPrincipalName,UserId)) {
      $row = [ordered]@{ 'License'=$item.License; 'User ID'=[string]$item.UserId; 'User principal name'=(& $safeText $item.UserPrincipalName); 'Display name'=(& $safeText $item.DisplayName) }
      foreach ($pair in (& $scopeColumns $item.UserId).GetEnumerator()) { $row[$pair.Key] = $pair.Value }
      $row['Recovery reason'] = $item.RecoveryReason
      $row['Last AD logon'] = & $toDate $item.LastAdActivityDate
      $row['Last M365 activity'] = & $toDate $item.LastM365ActivityDate
      $row['Primary Intune PC'] = $item.PrimaryOnIntuneWindowsPc
      $row['Target suites'] = $item.TargetSuites
      $row
    })
    $sheet = & $writeSheet $package 'Recovery candidates' 'LicenseRecoveryCandidates' $candidateColumns $candidateRows '#0f766e'
    if ($candidateRows.Count -gt 0) {
      $last = $candidateRows.Count + 1
      $reason = & $columnLetter (& $indexOf $candidateColumns 'Recovery reason')
      $pc = & $columnLetter (& $indexOf $candidateColumns 'Primary Intune PC')
      $priority = 1
      foreach ($rule in @(
          @{ Text='Disabled account'; Fill='#fee2e2'; Font='#991b1b' },
          @{ Text='No M365 activity in 90 days'; Fill='#ffedd5'; Font='#9a3412' },
          @{ Text='Eligible shared mailbox under 50 GB'; Fill='#dbeafe'; Font='#1e40af' })) {
        & $addRule $sheet ('{0}2:{0}{1}' -f $reason, $last) ('{0}2="{1}"' -f $reason, $rule.Text) $rule.Fill $rule.Font $false ($priority++)
      }
      & $addRule $sheet ('{0}2:{0}{1}' -f $pc, $last) ('{0}2="Yes"' -f $pc) '#fef3c7' '#92400e' $true ($priority++)
      foreach ($header in @('Last AD logon','Last M365 activity')) {
        $letter = & $columnLetter (& $indexOf $candidateColumns $header)
        & $addRule $sheet ('{0}2:{0}{1}' -f $letter, $last) ('AND(ISNUMBER({0}2),{0}2<TODAY()-90)' -f $letter) '' '#94a3b8' $false ($priority++)
      }
    }
    & $band $sheet $candidateRows.Count $candidateColumns.Count

    $reviewColumns = $identity + $scopeHeaders + @(
      @{ Header='Mailbox (GB)'; Width=13; Format='0.00' }, @{ Header='OneDrive (GB)'; Width=13; Format='0.00' }, @{ Header='OneDrive (bytes)'; Width=16; Format='#,##0' },
      @{ Header='Archive status'; Width=13; Center=$true }, @{ Header='Litigation hold'; Width=12; Center=$true }, @{ Header='Retention hold'; Width=12; Center=$true },
      @{ Header='Windows Apps 180d'; Width=12; Center=$true }, @{ Header='Mac Apps 180d'; Width=12; Center=$true })
    $reviewRows = @(foreach ($item in ($downgradeDetails | Sort-Object UserPrincipalName,UserId)) {
      $row = [ordered]@{ 'User ID'=[string]$item.UserId; 'User principal name'=(& $safeText $item.UserPrincipalName); 'Display name'=(& $safeText $item.DisplayName) }
      foreach ($pair in (& $scopeColumns $item.UserId).GetEnumerator()) { $row[$pair.Key] = $pair.Value }
      $row['Mailbox (GB)'] = [decimal]$item.MailboxSizeGB
      $row['OneDrive (GB)'] = [decimal]$item.OneDriveUsedGB
      $row['OneDrive (bytes)'] = [long]$item.OneDriveUsedBytes
      $row['Archive status'] = [string]$item.ArchiveStatus
      $row['Litigation hold'] = [string]$item.LitigationHoldEnabled
      $row['Retention hold'] = [string]$item.RetentionHoldEnabled
      $row['Windows Apps 180d'] = [string]$item.WindowsAppsUse180d
      $row['Mac Apps 180d'] = [string]$item.MacAppsUse180d
      $row
    })
    $sheet = & $writeSheet $package 'E3 to F3 review' 'LicenseE3ToF3Review' $reviewColumns $reviewRows '#d97706'
    if ($reviewRows.Count -gt 0) {
      foreach ($header in @('Mailbox (GB)','OneDrive (GB)')) {
        $letter = & $columnLetter (& $indexOf $reviewColumns $header)
        [void]$sheet.ConditionalFormatting.AddDatabar([OfficeOpenXml.ExcelAddress]::new(('{0}2:{0}{1}' -f $letter, ($reviewRows.Count + 1))), (& $color '#5eead4'))
      }
    }
    & $band $sheet $reviewRows.Count $reviewColumns.Count

    # Strong candidates and licensed Review mailboxes of section 08, in the email scope.
    $conversion = if ($Usage -and $Usage.PSObject.Properties['SharedConversion']) { $Usage.SharedConversion } else { $null }
    $toNumber = { param($Value) $text = ([string]$Value).Trim(); $number = [decimal]0
      if ($text -and [decimal]::TryParse($text, [Globalization.NumberStyles]::Number, [Globalization.CultureInfo]::InvariantCulture, [ref]$number)) { $number } else { $null } }
    $conversionColumns = @(
      @{ Header='Conversion state'; Width=16 }, @{ Header='Same-day check'; Width=26; Wrap=$true }, @{ Header='Mailbox'; Width=36 }, @{ Header='Owner user ID'; Width=38 },
      @{ Header='AD domain'; Width=20 }, @{ Header='Country'; Width=16 }, @{ Header='Current licenses'; Width=30; Wrap=$true }, @{ Header='Target suites'; Width=14 },
      @{ Header='Already in recovery'; Width=14 }, @{ Header='Days since owner sign-in'; Width=12; Center=$true }, @{ Header='Active delegates'; Width=11; Center=$true },
      @{ Header='Delegates'; Width=10; Center=$true }, @{ Header='Mailbox (GB)'; Width=12; Format='0.00' }, @{ Header='Decision reason'; Width=40; Wrap=$true })
    $conversionRows = @(if ($conversion -and $conversion.Available) {
      foreach ($item in (@($conversion.Rows) | Where-Object { [string]$_.State -ceq 'Strong candidate' -or ([string]$_.Licenses).Trim() } | Sort-Object @{ Expression={ [string]$_.State -cne 'Strong candidate' } }, PrimarySmtpAddress)) {
        [ordered]@{ 'Conversion state'=[string]$item.State; 'Same-day check'=[string]$item.SameDayCheck; 'Mailbox'=(& $safeText $item.PrimarySmtpAddress); 'Owner user ID'=[string]$item.UserId
          'AD domain'=$(if ($item.Domain) { [string]$item.Domain } else { 'Unknown' }); 'Country'=(& $safeText $item.Country); 'Current licenses'=[string]$item.Licenses; 'Target suites'=[string]$item.TargetSuites
          'Already in recovery'=[string]$item.RecoveryLicenses; 'Days since owner sign-in'=(& $toNumber $item.DaysSinceOwnerSignIn); 'Active delegates'=(& $toNumber $item.ActiveDelegates)
          'Delegates'=(& $toNumber $item.Delegates); 'Mailbox (GB)'=(& $toNumber $item.MailboxSizeGB); 'Decision reason'=(& $safeText $item.DecisionReason) }
      }
    })
    $sheet = & $writeSheet $package 'Shared conversion' 'LicenseSharedConversion' $conversionColumns $conversionRows '#2563eb'
    & $band $sheet $conversionRows.Count $conversionColumns.Count

    $issueColumns = @(@{ Header='License'; Width=18 }) + $identity + $scopeHeaders + @(
      @{ Header='Account enabled'; Width=11; Center=$true }, @{ Header='User type'; Width=10; Center=$true }, @{ Header='Identity status'; Width=12 },
      @{ Header='Error code'; Width=18 }, @{ Header='Assignment states'; Width=18; Wrap=$true }, @{ Header='Assignment routes'; Width=14 },
      @{ Header='Assigning groups'; Width=36; Wrap=$true }, @{ Header='Assigning group IDs'; Width=38; Wrap=$true },
      @{ Header='Effective target suite'; Width=12; Center=$true }, @{ Header='Last updated (UTC)'; Width=19; Format='yyyy-mm-dd hh:mm:ss'; Center=$true },
      @{ Header='Assignment paths'; Width=11; Center=$true })
    foreach ($category in @('Capacity wait','Licensing error')) {
      $sheetName = if ($category -eq 'Capacity wait') { 'Awaiting licenses' } else { 'Licensing errors' }
      $tableName = if ($category -eq 'Capacity wait') { 'LicenseCapacityWait' } else { 'LicenseAssignmentErrors' }
      $categoryRows = @(if ($AssignmentIssues -and $AssignmentIssues.Available) { $AssignmentIssues.Rows | Where-Object Category -eq $category })
      $issueRows = @(foreach ($item in ($categoryRows | Sort-Object Product,UserPrincipalName,UserId)) {
        $updated = ([string]$item.LastUpdatedDateTime).Trim()
        $row = [ordered]@{ 'License'=$item.Product; 'User ID'=[string]$item.UserId; 'User principal name'=(& $safeText $item.UserPrincipalName); 'Display name'=(& $safeText $item.DisplayName) }
        foreach ($pair in (& $scopeColumns $item.UserId).GetEnumerator()) { $row[$pair.Key] = $pair.Value }
        $row['Account enabled'] = $item.AccountEnabled
        $row['User type'] = $item.UserType
        $row['Identity status'] = $item.IdentityStatus
        $row['Error code'] = $item.AssignmentError
        $row['Assignment states'] = $item.AssignmentStates
        $row['Assignment routes'] = $item.AssignmentRoutes
        $row['Assigning groups'] = & $safeText $item.AssignedByGroupNames
        $row['Assigning group IDs'] = $item.AssignedByGroupIds
        $row['Effective target suite'] = $item.HasEffectiveTargetSuite
        $row['Last updated (UTC)'] = if ($updated) { [datetimeoffset]::Parse($updated,[Globalization.CultureInfo]::InvariantCulture).UtcDateTime } else { $null }
        $row['Assignment paths'] = $item.AssignmentPaths
        $row
      })
      $tab = if ($category -eq 'Capacity wait') { '#d97706' } else { '#dc2626' }
      $sheet = & $writeSheet $package $sheetName $tableName $issueColumns $issueRows $tab
      & $band $sheet $issueRows.Count $issueColumns.Count
    }
    $package.Workbook.Properties.Title = 'Microsoft 365 license recovery'
    $package.Workbook.Properties.Subject = '{0} | {1}' -f $scopeText, $snapshotText
    $package.Workbook.View.ActiveTab = 0
  }
  finally { Close-ExcelPackage -ExcelPackage $package -ErrorAction Stop }
  $file = Get-Item -LiteralPath $Path -ErrorAction Stop
  if ($file.Length -gt 3MB) {
    throw ('Recovery workbook is {0:N1} MB; Graph mail attachments must be at most 3 MB.' -f ($file.Length / 1MB))
  }
  return $file.FullName
}

function Publish-LicensesReportCsv {
  param(
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)]$Snapshot,
    [string]$SnapshotSha256 = ''
  )
  $summaryColumns = @('SnapshotId','TenantKey','GeneratedAtUtc','LicenseCollectedAtUtc','Product','Category','EnabledUnits','ConsumedUnits','AvailableUnits','Subscribed','AssignedUsers','AssignmentCapacityWait','AssignmentOtherErrors','AssignmentEvidenceStatus','RecoveryCandidates','RecoveryUnknown','DisabledUsers','DisabledUnknown','NoM365Activity','NoM365ActivityUnknown','MultipleTargetSuites','MultipleTargetSuitesUnknown','MultipleAssignedSkus','MultipleAssignedSkusUnknown','NoAdOrEntraActivity','NoAdOrEntraActivityUnknown','NoMailboxActivity','NoMailboxActivityUnknown','NoLocalAppsUse','NoLocalAppsUseUnknown','CandidatesPrimaryIntunePc','CandidatesPrimaryIntunePcUnknown','SharedMailboxesLicensed','SharedUnder50Gb','SharedRemovalCandidates','SharedUnknown','E3ToF3ReviewAssigned','E3ToF3ReviewCandidates','E3ToF3ReviewUnknown','E3ToF3ReviewExcluded','E3ToF3ReviewRecoveryExcluded','EvidenceStatus','WorkbookQualification')
  $candidateColumns = @('SnapshotId','TenantKey','CandidateType','Product','UserId','TenantUserKey','IdentityJoinStatus','UserPrincipalName','DisplayName','Reason','LastAdActivityDate','LastM365ActivityDate','PrimaryOnIntuneWindowsPc','TargetSuites','MailboxSizeGB','OneDriveUsedGB','OneDriveUsedBytes','ArchiveStatus','LitigationHoldEnabled','RetentionHoldEnabled','WindowsAppsUse180d','MacAppsUse180d')
  $assignmentColumns = @('SnapshotId','TenantKey','Product','Category','UserId','UserPrincipalName','DisplayName','IdentityStatus','AccountEnabled','UserType','SkuIds','AssignmentStates','AssignmentError','AssignmentRoutes','AssignedByGroupIds','AssignedByGroupNames','HasEffectiveTargetSuite','LastUpdatedDateTime','AssignmentPaths')
  $gapColumns = @('SnapshotId','TenantKey','Section','Metric','Value','EvidenceStatus')
  $sourceColumns = @('SnapshotId','TenantKey','Name','Ready','Provisional','Date','Reason','SHA256')
  $provisional = @($Snapshot.Sources | Where-Object Provisional).Count -gt 0
  $licenseProvisional = @($Snapshot.Sources | Where-Object { $_.Name -eq 'M365_Licenses_Users.csv' -and $_.Provisional }).Count -gt 0
  $summary = @(
    foreach ($category in @('Suite','Other paid product')) {
      $products = if ($category -eq 'Suite') { $Snapshot.Products } else { $Snapshot.OtherProducts }
      foreach ($product in $products) {
        $counts = if ($category -eq 'Suite') { $product.Counts } else { $null }
        $count = { param($key) if ($null -ne $counts) { $counts[$key] } else { $null } }
        $review = if ($product.Product -eq 'Microsoft 365 E3' -and $Snapshot.E3ToF3Review -and $Snapshot.E3ToF3Review.Available) { $Snapshot.E3ToF3Review } else { $null }
        [pscustomobject][ordered]@{
          SnapshotId=$Snapshot.SnapshotId; TenantKey=$Snapshot.TenantKey; GeneratedAtUtc=$Snapshot.GeneratedAtUtc; LicenseCollectedAtUtc=$Snapshot.LicenseCollectedAtUtc
          Product=$product.Product; Category=$category; EnabledUnits=$product.Enabled; ConsumedUnits=$product.Consumed
          AvailableUnits=([long]$product.Enabled - [long]$product.Consumed); Subscribed=[bool]$product.Subscribed
          AssignedUsers=(& $count 'Assigned'); RecoveryCandidates=(& $count 'RecoveryCandidates'); RecoveryUnknown=(& $count 'RecoveryUnknown')
          AssignmentCapacityWait=if ($category -eq 'Suite' -and $Snapshot.AssignmentIssues.Available) { $Snapshot.AssignmentIssues.Counts[$product.Product].CapacityWait } else { $null }
          AssignmentOtherErrors=if ($category -eq 'Suite' -and $Snapshot.AssignmentIssues.Available) { $Snapshot.AssignmentIssues.Counts[$product.Product].OtherErrors } else { $null }
          AssignmentEvidenceStatus=if ($category -ne 'Suite') { 'N/A' } elseif ($Snapshot.AssignmentIssues.Available) { 'Qualified' } else { 'N/D' }
          DisabledUsers=(& $count 'Disabled'); DisabledUnknown=(& $count 'DisabledUnknown')
          NoM365Activity=(& $count 'M365Inactive'); NoM365ActivityUnknown=(& $count 'M365Unknown')
          MultipleTargetSuites=(& $count 'Multiple'); MultipleTargetSuitesUnknown=(& $count 'MultipleUnknown')
          MultipleAssignedSkus=(& $count 'MultipleAll'); MultipleAssignedSkusUnknown=(& $count 'MultipleAllUnknown')
          NoAdOrEntraActivity=(& $count 'AdEntraInactive'); NoAdOrEntraActivityUnknown=(& $count 'AdEntraUnknown')
          NoMailboxActivity=(& $count 'MailboxInactive'); NoMailboxActivityUnknown=(& $count 'MailboxUnknown')
          NoLocalAppsUse=(& $count 'LocalAppsInactive'); NoLocalAppsUseUnknown=(& $count 'LocalAppsUnknown')
          CandidatesPrimaryIntunePc=(& $count 'RecoveryPrimaryPc'); CandidatesPrimaryIntunePcUnknown=(& $count 'RecoveryPrimaryPcUnknown')
          SharedMailboxesLicensed=(& $count 'SharedLicensed'); SharedUnder50Gb=(& $count 'SharedUnder50')
          SharedRemovalCandidates=(& $count 'SharedEligible'); SharedUnknown=(& $count 'SharedUnknown')
          E3ToF3ReviewAssigned=if ($review) { $review.Assigned } else { $null }
          E3ToF3ReviewCandidates=if ($review) { $review.Candidates } else { $null }; E3ToF3ReviewUnknown=if ($review) { $review.Unknown } else { $null }
          E3ToF3ReviewExcluded=if ($review) { $review.Excluded } else { $null }
          E3ToF3ReviewRecoveryExcluded=if ($review) { $review.RecoveryExcluded } else { $null }
          EvidenceStatus=if ($category -ne 'Suite') { 'Capacity only' } elseif (-not $product.UsageAvailable) { 'N/D' } elseif ($provisional) { 'Provisional' } else { 'Qualified' }
          WorkbookQualification=if ($category -ne 'Suite') { '' } elseif (-not $product.UsageAvailable) { 'Source not qualified' } elseif ($licenseProvisional) { 'Provisional: license receipt bypassed' } else { 'Qualified' }
        }
      }
    }
  )
  $candidates = @(
    foreach ($candidateType in @('Recovery','E3 to F3 review')) {
      $details = if ($candidateType -eq 'Recovery') { $Snapshot.RecoveryCandidates } else { $Snapshot.DowngradeCandidates }
      foreach ($detail in $details) {
        $recovery = $candidateType -eq 'Recovery'
        [pscustomobject][ordered]@{
          SnapshotId=$Snapshot.SnapshotId; TenantKey=$Snapshot.TenantKey; CandidateType=$candidateType
          Product=if ($recovery) { $detail.License } else { 'Microsoft 365 E3' }; UserId=$detail.UserId
          TenantUserKey=''; IdentityJoinStatus='Not joined in SmartM365'; UserPrincipalName=$detail.UserPrincipalName; DisplayName=$detail.DisplayName
          Reason=if ($recovery) { $detail.RecoveryReason } else { 'Manual downgrade review' }
          LastAdActivityDate=if ($recovery -and $detail.LastAdActivityDate -ne 'N/D') { $detail.LastAdActivityDate } else { '' }
          LastM365ActivityDate=if ($recovery -and $detail.LastM365ActivityDate -ne 'N/D') { $detail.LastM365ActivityDate } else { '' }
          PrimaryOnIntuneWindowsPc=if ($recovery) { $detail.PrimaryOnIntuneWindowsPc } else { '' }
          TargetSuites=if ($recovery) { $detail.TargetSuites } else { 'Microsoft 365 E3' }
          MailboxSizeGB=if ($recovery) { '' } else { $detail.MailboxSizeGB }; OneDriveUsedGB=if ($recovery) { '' } else { $detail.OneDriveUsedGB }
          OneDriveUsedBytes=if ($recovery) { '' } else { $detail.OneDriveUsedBytes }; ArchiveStatus=if ($recovery) { '' } else { $detail.ArchiveStatus }
          LitigationHoldEnabled=if ($recovery) { '' } else { $detail.LitigationHoldEnabled }; RetentionHoldEnabled=if ($recovery) { '' } else { $detail.RetentionHoldEnabled }
          WindowsAppsUse180d=if ($recovery) { '' } else { $detail.WindowsAppsUse180d }; MacAppsUse180d=if ($recovery) { '' } else { $detail.MacAppsUse180d }
        }
      }
    }
  )
  $assignmentIssues = @($Snapshot.AssignmentIssues.Rows | ForEach-Object {
    [pscustomobject][ordered]@{
      SnapshotId=$Snapshot.SnapshotId; TenantKey=$Snapshot.TenantKey; Product=$_.Product; Category=$_.Category
      UserId=$_.UserId; UserPrincipalName=$_.UserPrincipalName; DisplayName=$_.DisplayName; IdentityStatus=$_.IdentityStatus
      AccountEnabled=$_.AccountEnabled; UserType=$_.UserType; SkuIds=$_.SkuIds; AssignmentStates=$_.AssignmentStates
      AssignmentError=$_.AssignmentError; AssignmentRoutes=$_.AssignmentRoutes; AssignedByGroupIds=$_.AssignedByGroupIds
      AssignedByGroupNames=$_.AssignedByGroupNames; HasEffectiveTargetSuite=$_.HasEffectiveTargetSuite
      LastUpdatedDateTime=$_.LastUpdatedDateTime; AssignmentPaths=$_.AssignmentPaths
    }
  })
  $gapMetrics = [ordered]@{
    UserMailboxes=@('Total','Universe','OtherSkus','NoSkus','Unknown','EntraEnabled','EntraDisabled','EntraStateUnknown')
    NoUserMailbox=@('Total','Universe','OtherSkus','NoSkus','Unknown','Guests','MemberEnabled','MemberDisabled')
    AdGapActivity=@('Members','AdObserved','NoObservedMatch','Ambiguous','AdEnabledRecent','AdEnabledInactive','AdEnabledNoDate','AdDisabled','AdEnabledUnknown')
  }
  $gaps = @(
    foreach ($section in $gapMetrics.Keys) {
      $record = if ($section -eq 'AdGapActivity') { $Snapshot.AdGapActivity } elseif ($Snapshot.MailboxGap) { $Snapshot.MailboxGap[$section] } else { $null }
      foreach ($metric in $gapMetrics[$section]) {
        $value = if ($record -and $record.Available) { $record[$metric] } else { $null }
        [pscustomobject][ordered]@{ SnapshotId=$Snapshot.SnapshotId; TenantKey=$Snapshot.TenantKey; Section=$section; Metric=$metric; Value=$value
          EvidenceStatus=if ($null -eq $value) { 'N/D' } elseif ($record.Contains('Provisional') -and $record.Provisional) { 'Provisional' } else { 'Qualified' } }
      }
    }
  )
  $sources = @($Snapshot.Sources | ForEach-Object {
    [pscustomobject][ordered]@{ SnapshotId=$Snapshot.SnapshotId; TenantKey=$Snapshot.TenantKey; Name=$_.Name; Ready=$_.Ready; Provisional=$_.Provisional; Date=$_.Date; Reason=$_.Reason; SHA256=$_.SHA256 }
  })
  if ($Snapshot.AssignmentIssues.Available) {
    foreach ($product in @($Snapshot.Products)) {
      foreach ($check in @(@{Category='Capacity wait';Field='CapacityWait'},@{Category='Licensing error';Field='OtherErrors'})) {
        $actual = @($assignmentIssues | Where-Object { $_.Product -eq $product.Product -and $_.Category -eq $check.Category } | Select-Object -ExpandProperty UserId -Unique).Count
        $expected = [long]$Snapshot.AssignmentIssues.Counts[$product.Product][$check.Field]
        if ($actual -ne $expected) { throw "License assignment issue CSV does not reconcile with $($product.Product) $($check.Category): $actual versus $expected." }
      }
    }
  }
  if (@($summary).Count -ne 7 -or @($candidates | Where-Object CandidateType -eq 'Recovery').Count -ne @($Snapshot.RecoveryCandidates).Count -or
      @($candidates | Where-Object CandidateType -eq 'E3 to F3 review').Count -ne @($Snapshot.DowngradeCandidates).Count -or
      @($assignmentIssues).Count -ne @($Snapshot.AssignmentIssues.Rows).Count -or @($gaps).Count -ne 25) {
    throw 'License report CSV rows do not reconcile with the mail snapshot.'
  }
  $specs = [System.Collections.Generic.List[object]]::new()
  foreach ($spec in @(
    @{ Name='M365_Licenses_ReportSummary.csv'; Columns=$summaryColumns; Rows=$summary },
    @{ Name='M365_Licenses_ReportCandidates.csv'; Columns=$candidateColumns; Rows=$candidates },
    @{ Name='M365_Licenses_ReportAssignmentIssues.csv'; Columns=$assignmentColumns; Rows=$assignmentIssues },
    @{ Name='M365_Licenses_ReportGaps.csv'; Columns=$gapColumns; Rows=$gaps },
    @{ Name='M365_Licenses_ReportSources.csv'; Columns=$sourceColumns; Rows=$sources }
  )) { $specs.Add($spec) }
  # The JSON snapshot is promoted as an artifact and is not itself in the CSV
  # receipt. Bind its exact bytes to the current run using a receipted CSV.
  if ($SnapshotSha256) {
    if ($SnapshotSha256 -notmatch '^[A-Fa-f0-9]{64}$' -or -not $Snapshot.ReceiptRun -or
        -not [string]$Snapshot.ReceiptRun.RunId) { throw 'Invalid license snapshot integrity evidence.' }
    $integrity = [pscustomobject][ordered]@{
      SnapshotId=$Snapshot.SnapshotId; TenantKey=$Snapshot.TenantKey
      ReceiptRunId=[string]$Snapshot.ReceiptRun.RunId; SnapshotSHA256=$SnapshotSha256.ToUpperInvariant()
    }
    $specs.Add(@{ Name='M365_Licenses_ReportSnapshotIntegrity.csv'; Columns=@('SnapshotId','TenantKey','ReceiptRunId','SnapshotSHA256'); Rows=@($integrity) })
  }
  # New files rather than new columns: existing report CSV schemas are exact consumer contracts.
  $adScope = if ($Snapshot -is [System.Collections.IDictionary]) { if ($Snapshot.Contains('AdScope')) { $Snapshot['AdScope'] } else { $null } }
             elseif ($Snapshot.PSObject.Properties['AdScope']) { $Snapshot.AdScope } else { $null }
  if ($adScope) {
    $scopeColumns = @('SnapshotId','TenantKey','Dimension','Scope','ScopeKind','F1Users','F3Users','E3Users','E5Users','CopilotUsers','LicensedUsers','RecoveryCandidateUsers','EvidenceStatus')
    foreach ($dimension in @('Domain','Country')) {
      $scopeRows = @(foreach ($item in @(if ($adScope.Available) { if ($dimension -eq 'Domain') { $adScope.ByDomain } else { $adScope.ByCountry } })) {
        [pscustomobject][ordered]@{
          SnapshotId=$Snapshot.SnapshotId; TenantKey=$Snapshot.TenantKey; Dimension=$dimension; Scope=$item.Scope; ScopeKind=$item.ScopeKind
          F1Users=$item.F1; F3Users=$item.F3; E3Users=$item.E3; E5Users=$item.E5; CopilotUsers=$item.Copilot
          LicensedUsers=$item.LicensedUsers; RecoveryCandidateUsers=$item.RecoveryCandidates
          EvidenceStatus=if ($adScope.Provisional -or $provisional) { 'Provisional' } else { 'Qualified' }
        }
      })
      $fileName = if ($dimension -eq 'Domain') { 'M365_Licenses_ReportByDomain.csv' } else { 'M365_Licenses_ReportByCountry.csv' }
      $specs.Add(@{ Name=$fileName; Columns=$scopeColumns; Rows=$scopeRows })
    }
  }
  $publishedPaths = [System.Collections.Generic.List[string]]::new()
  foreach ($spec in $specs) {
    $path = Get-LicensesPublicationPath -Path (Join-Path $Folder $spec.Name)
    $pending = "$path.$($Snapshot.SnapshotId).pending"
    try {
      $lines = if (@($spec.Rows).Count -gt 0) { @($spec.Rows | Select-Object -Property $spec.Columns | ConvertTo-Csv -NoTypeInformation) }
               else { @(($spec.Columns -join ',')) }
      $bytes = [Text.UTF8Encoding]::new($false).GetBytes(($lines -join "`r`n") + "`r`n")
      $stream = [IO.File]::Open($pending, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
      try { $stream.Write($bytes, 0, $bytes.Length); $stream.Flush($true) } finally { $stream.Dispose() }
      [IO.File]::Move($pending, $path, $true)
      $readBack = @(Import-Csv -LiteralPath $path -ErrorAction Stop)
      if ($readBack.Count -ne @($spec.Rows).Count -or @($readBack | Where-Object { $_.SnapshotId -cne $Snapshot.SnapshotId }).Count -gt 0) {
        throw "Published license report CSV does not match its snapshot: $($spec.Name)"
      }
      $publishedPaths.Add($path)
    }
    finally { if (Test-Path -LiteralPath $pending -PathType Leaf) { Remove-Item -LiteralPath $pending -Force -ErrorAction SilentlyContinue } }
  }
  # Registration and upload belong to the caller so the receipt records the files before any copy.
  return $publishedPaths.ToArray()
}

function Get-LicensesStandalonePlan2Stock {
  param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$TenantRows, [Parameter(Mandatory)][string]$CollectedAtUtc)
  $rows = @($TenantRows | Where-Object { ([string]$_.TenantSkuPartNumber).Trim() -ieq 'EXCHANGEENTERPRISE' })
  if ($rows.Count -ne 1) { return $null }
  $row = $rows[0]; $enabled = 0L; $consumed = 0L
  $status = [string](Get-LicensesOptionalProperty $row 'CapabilityStatus')
  $id = [string](Get-LicensesOptionalProperty $row 'Id')
  if (-not $id.Trim() -or $status -ne 'Enabled' -or
      -not [long]::TryParse([string]$row.TenantPrepaidEnabled, [ref]$enabled) -or
      -not [long]::TryParse([string]$row.TenantConsumedUnits, [ref]$consumed) -or
      $enabled -lt 0 -or $consumed -lt 0 -or $enabled -lt $consumed) { return $null }
  return [ordered]@{ SkuId=$id; Enabled=$enabled; Consumed=$consumed; Available=($enabled-$consumed); CollectedAtUtc=$CollectedAtUtc }
}

function Get-LicensesEquivalentPlan2Stock {
  param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$TenantRows,
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$CatalogRows,
        [Parameter(Mandatory)][string]$TenantKey)
  $catalog = @{}
  foreach ($row in $CatalogRows) {
    if ([string]$row.TenantKey -cne $TenantKey) { throw 'Service plan catalog contains another tenant.' }
    $id=([string]$row.SkuId).Trim().ToLowerInvariant(); $name=([string]$row.PlanName).Trim().ToUpperInvariant()
    if (-not $id -or -not $name) { throw 'Service plan catalog has an incomplete SKU or plan identity.' }
    if (-not $catalog.ContainsKey($id)) { $catalog[$id]=@{} }
    $catalog[$id][$name]=$true
  }
  $seen=@{}; $rows=[Collections.Generic.List[object]]::new(); $unknown=0
  foreach ($sku in $TenantRows) {
    $id=([string](Get-LicensesOptionalProperty $sku 'Id')).Trim().ToLowerInvariant()
    $part=([string]$sku.TenantSkuPartNumber).Trim()
    if (-not $id -or $seen.ContainsKey($id)) { throw 'Tenant SKU identity is missing or duplicated.' }
    $seen[$id]=$true
    if ($part -ieq 'EXCHANGEENTERPRISE') { continue }
    if (-not $catalog.ContainsKey($id)) { $unknown++; continue }
    if (-not $catalog[$id].ContainsKey('EXCHANGE_S_ENTERPRISE')) { continue }
    $enabled=0L; $consumed=0L
    if ([string](Get-LicensesOptionalProperty $sku 'CapabilityStatus') -ne 'Enabled' -or
        -not [long]::TryParse([string]$sku.TenantPrepaidEnabled,[ref]$enabled) -or
        -not [long]::TryParse([string]$sku.TenantConsumedUnits,[ref]$consumed) -or
        $enabled -lt 0 -or $consumed -lt 0 -or $consumed -gt $enabled) { $unknown++; continue }
    $rows.Add([ordered]@{SkuId=$id;SkuPartNumber=$part;Enabled=$enabled;Consumed=$consumed;Available=($enabled-$consumed)})
  }
  return [ordered]@{Rows=@($rows.ToArray());UnknownSkuCount=$unknown}
}

function Get-LicensesSharedMigrationEvidence {
  param([Parameter(Mandatory)][string]$Folder, [Parameter(Mandatory)][string]$TenantKey, [string]$EvidenceScriptPath='')
  # A missing, stale, or unqualified prepared batch is not zero demand.
  $root=Join-Path (Split-Path -Parent ([IO.Path]::GetFullPath($Folder))) 'DATA-POWERBI'
  if (-not (Test-Path -LiteralPath (Join-Path $root 'current.json.txt') -PathType Leaf)) { return $null }
  $base=$PSScriptRoot; $producer=$EvidenceScriptPath
  while (-not $producer -and $base) {
    $candidate=Join-Path $base 'SmartWorkplaceIntelligence\scripts\shared_mailbox_license_evidence.py'
    if (Test-Path -LiteralPath $candidate -PathType Leaf) { $producer=$candidate; break }
    $parent=Split-Path -Parent $base
    if (-not $parent -or $parent -eq $base) { break }
    $base=$parent
  }
  $python=Get-Command python -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
  if (-not $producer -or -not $python) { return $null }
  try {
    $output=@(& $python.Source -B $producer --root $root --tenant $TenantKey 2>&1)
    if ($LASTEXITCODE -ne 0 -or $output.Count -ne 1) {
      $detail=(@($output | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ }) -join ' | ')
      if ($detail.Length -gt 500) { $detail=$detail.Substring(0,500)+'...' }
      if (-not $detail) { $detail='no output' }
      throw ('Prepared mailbox evidence failed qualification (exit code {0}): {1}' -f $LASTEXITCODE,$detail)
    }
    $jsonText=[string]$output[0]
    $evidence=($jsonText | ConvertFrom-Json -ErrorAction Stop)
    # ConvertFrom-Json can coerce ISO timestamps to local DateTime and lose the offset.
    $jsonDocument=[Text.Json.JsonDocument]::Parse($jsonText)
    try { $createdText=$jsonDocument.RootElement.GetProperty('BatchCreatedUtc').GetString(); $exceptionDate=$jsonDocument.RootElement.GetProperty('ExceptionSnapshotDate').GetString() } finally { $jsonDocument.Dispose() }
    $evidence.BatchCreatedUtc=$createdText
    $evidence.ExceptionSnapshotDate=$exceptionDate
    if ([string]$evidence.BatchId -notmatch '^\d{8}T\d{9}Z-[0-9a-f]{8}$' -or -not $evidence.Counts) { throw 'Prepared mailbox evidence has an invalid result.' }
    $created=[datetimeoffset]::MinValue
    if (-not [datetimeoffset]::TryParse([string]$evidence.BatchCreatedUtc,[ref]$created) -or $created -gt [datetimeoffset]::UtcNow.AddMinutes(5) -or $created -lt [datetimeoffset]::UtcNow.AddDays(-7)) { throw 'Prepared mailbox batch is stale or has an invalid timestamp.' }
    foreach($name in @('Required','AssignedCoverage','ToComplete','CoverageReview','Excluded','IdentityOrRegisterReview','SizeReview','Under50','E3ToPlan2Review','E3Under50Review','F3Under50Review')) {
      $p=$evidence.Counts.PSObject.Properties[$name]; if(-not $p -or $p.Value -isnot [long] -and $p.Value -isnot [int] -or [long]$p.Value -lt 0) { throw 'Prepared mailbox evidence has an invalid count.' }
    }
    if ([long]$evidence.Counts.Required -ne ([long]$evidence.Counts.AssignedCoverage + [long]$evidence.Counts.ToComplete + [long]$evidence.Counts.CoverageReview)) { throw 'Prepared mailbox coverage counts do not reconcile.' }
    return $evidence
  } catch { WriteLog -Message ('Prepared shared mailbox migration evidence is unavailable or unqualified. Reason: {0}' -f $_.Exception.Message) 'WARNING'; return $null }
}

function Get-LicensesSharedConversionBatch {
  param(
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)][string]$TenantKey,
    [datetime]$AsOfUtc = [datetime]::UtcNow,
    [int]$MaxAgeDays = 7
  )
  # SWI owns the user mailbox to shared mailbox classification: read it from the latest prepared
  # batch, never recompute it here. The licensing run precedes the Prepared build, so this batch
  # is normally the previous day's one; the caller revalidates it against this run's sources.
  $result = [pscustomobject]@{ Ready=$false; Reason=''; BatchId=''; BatchCreatedUtc=''; ReferenceUtc=''; NotCandidate=0L; Rows=@() }
  $evidenceName = 'MailboxSharedConversionEvidence.csv'
  $qualificationName = 'DirectoryCleanupSourceQualification.csv'
  $required = @('TenantKey','Mailbox GUID','Primary SMTP Address','Owner Entra Object ID','AD Domain','Country','Mailbox Size GB',
    'Active Delegate Count','Delegate Count','Owner Last Sign-In','Days Since Owner Sign-In','Owner Licenses','Conversion State','Decision Reason','Secondary Reasons')
  try {
    $root = Join-Path (Split-Path -Parent ([IO.Path]::GetFullPath($Folder))) 'DATA-POWERBI'
    $pointerPath = Join-Path $root 'current.json.txt'
    if (-not (Test-Path -LiteralPath $pointerPath -PathType Leaf)) { throw 'no prepared batch pointer' }
    $pointerHash = (Get-FileHash -LiteralPath $pointerPath -Algorithm SHA256).Hash
    $pointer = [IO.File]::ReadAllText($pointerPath) | ConvertFrom-Json -ErrorAction Stop
    $batchId = [string]$pointer.BatchId
    if ([string]$pointer.SchemaVersion -ne '1' -or [string]$pointer.TenantKey -cne $TenantKey -or $batchId -notmatch '^\d{8}T\d{9}Z-[0-9a-f]{8}$') {
      throw 'prepared batch pointer identity is invalid'
    }
    $batchFolder = Join-Path (Join-Path $root 'batches') $batchId
    $manifestPath = Join-Path $batchFolder 'batch.json.txt'
    if (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) { throw 'prepared batch manifest is missing' }
    $manifestHash = (Get-FileHash -LiteralPath $manifestPath -Algorithm SHA256).Hash
    if ($manifestHash -cne ([string]$pointer.ManifestSHA256).ToUpperInvariant()) { throw 'prepared batch manifest does not match its pointer' }
    $manifestText = [IO.File]::ReadAllText($manifestPath)
    $manifest = $manifestText | ConvertFrom-Json -ErrorAction Stop
    if ([string]$manifest.BatchId -cne $batchId -or [string]$manifest.TenantKey -cne $TenantKey) { throw 'prepared batch identity mismatch' }
    # ConvertFrom-Json can coerce ISO timestamps to local DateTime and lose the offset.
    $document = [Text.Json.JsonDocument]::Parse($manifestText)
    try { $createdText = $document.RootElement.GetProperty('CreatedUtc').GetString() } finally { $document.Dispose() }
    $created = [datetimeoffset]::MinValue
    if (-not [datetimeoffset]::TryParse([string]$createdText, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$created) -or
        $created.UtcDateTime -gt $AsOfUtc.AddMinutes(5) -or $created.UtcDateTime -lt $AsOfUtc.AddDays(-$MaxAgeDays)) {
      throw "prepared batch is older than $MaxAgeDays days or has an invalid creation time"
    }
    $records = @{}
    foreach ($name in @($evidenceName, $qualificationName)) {
      $entries = @(@($manifest.Files) | Where-Object { [string]$_.File -ceq $name })
      if ($entries.Count -ne 1) { throw "prepared batch does not publish $name" }
      $sha = [string]$entries[0].SHA256
      $rowsValue = $entries[0].Rows
      if ($sha -notmatch '^[0-9a-fA-F]{64}$' -or ($rowsValue -isnot [long] -and $rowsValue -isnot [int]) -or [long]$rowsValue -lt 0) { throw "prepared file record is invalid: $name" }
      $path = Join-Path $batchFolder $name
      if (-not (Test-Path -LiteralPath $path -PathType Leaf) -or (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -cne $sha.ToUpperInvariant()) {
        throw "prepared file differs from its batch manifest: $name"
      }
      $records[$name] = [pscustomobject]@{ Path=$path; SHA256=$sha.ToUpperInvariant(); Rows=[long]$rowsValue }
    }
    $qualification = @(Import-Csv -LiteralPath $records[$qualificationName].Path -ErrorAction Stop)
    if ($qualification.Count -ne $records[$qualificationName].Rows) { throw 'prepared qualification row count mismatch' }
    if (@($qualification | Where-Object { [string]$_.TenantKey -cne $TenantKey }).Count) { throw 'prepared qualification contains another tenant' }
    $conversionRow = @($qualification | Where-Object { [string]$_.Source -ceq 'Shared mailbox conversion (EXO user mailboxes)' })
    if ($conversionRow.Count -ne 1 -or [string]$conversionRow[0].Status -cne 'Observed') { throw 'shared mailbox conversion is not observed in the prepared batch' }
    $header = @(((Get-Content -LiteralPath $records[$evidenceName].Path -TotalCount 1 -ErrorAction Stop).TrimStart([char]0xFEFF).Replace('"','')).Split(','))
    foreach ($column in $required) { if ($column -notin $header) { throw "prepared conversion evidence is missing column: $column" } }
    $rows = [Collections.Generic.List[object]]::new()
    $seen = @{}
    $count = 0L
    $notCandidate = 0L
    foreach ($row in (Import-Csv -LiteralPath $records[$evidenceName].Path -ErrorAction Stop)) {
      $count++
      if ([string]$row.TenantKey -cne $TenantKey) { throw 'prepared conversion evidence contains another tenant' }
      $guid = ([string]$row.'Mailbox GUID').Trim().ToLowerInvariant()
      if (-not $guid -or $seen.ContainsKey($guid)) { throw 'prepared conversion evidence has a missing or duplicate mailbox GUID' }
      $seen[$guid] = $true
      $state = [string]$row.'Conversion State'
      if ($state -ceq 'Not candidate') { $notCandidate++; continue }
      if ($state -cnotin @('Strong candidate','Review')) { throw "prepared conversion evidence has an unknown state: $state" }
      $owner = ([string]$row.'Owner Entra Object ID').Trim().ToLowerInvariant()
      if ($state -ceq 'Strong candidate' -and -not $owner) { throw 'a Strong candidate has no owner Entra object ID' }
      $domain = ([string]$row.'AD Domain').Trim().ToLowerInvariant()
      $rows.Add([pscustomobject][ordered]@{
        State = $state; MailboxGuid = $guid; PrimarySmtpAddress = [string]$row.'Primary SMTP Address'; UserId = $owner
        Domain = $(if ($domain -ceq 'unknown') { '' } else { $domain }); Country = [string]$row.Country
        DecisionReason = [string]$row.'Decision Reason'; SecondaryReasons = [string]$row.'Secondary Reasons'
        ActiveDelegates = [string]$row.'Active Delegate Count'; Delegates = [string]$row.'Delegate Count'; MailboxSizeGB = [string]$row.'Mailbox Size GB'
        OwnerLastSignInUtc = [string]$row.'Owner Last Sign-In'; DaysSinceOwnerSignIn = [string]$row.'Days Since Owner Sign-In'; BatchLicenses = [string]$row.'Owner Licenses'
      })
    }
    if ($count -ne $records[$evidenceName].Rows) { throw 'prepared conversion evidence row count mismatch' }
    foreach ($record in $records.Values) {
      if ((Get-FileHash -LiteralPath $record.Path -Algorithm SHA256).Hash -cne $record.SHA256) { throw 'prepared file changed during read' }
    }
    if ((Get-FileHash -LiteralPath $manifestPath -Algorithm SHA256).Hash -cne $manifestHash -or (Get-FileHash -LiteralPath $pointerPath -Algorithm SHA256).Hash -cne $pointerHash) {
      throw 'prepared batch pointer or manifest changed during read'
    }
    $result.BatchId = $batchId
    $result.BatchCreatedUtc = $created.UtcDateTime.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
    $result.ReferenceUtc = [string]$conversionRow[0].'Reference UTC'
    $result.NotCandidate = $notCandidate
    $result.Rows = $rows.ToArray()
    $result.Ready = $true
  }
  catch {
    $result.Reason = $_.Exception.Message
    WriteLog -Message ("Prepared shared mailbox conversion evidence is unavailable or unqualified: {0}" -f $result.Reason) 'WARNING'
  }
  return $result
}

function ConvertTo-LicensesSignInUtc {
  param([AllowNull()]$Value)
  $text = ([string]$Value).Trim()
  if (-not $text) { return $null }
  $parsed = [datetimeoffset]::MinValue
  if ([datetimeoffset]::TryParse($text, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsed)) { return $parsed.UtcDateTime }
  return $null
}

function Get-LicensesSharedConversionDetails {
  param(
    [Parameter(Mandatory)]$Batch,
    [Parameter(Mandatory)]$ActiveSource,
    [Parameter(Mandatory)][string]$ExpectedTenantKey,
    [Parameter(Mandatory)][System.Collections.IDictionary]$AllSkusByUser,
    [Parameter(Mandatory)][System.Collections.IDictionary]$TargetSuitesByUser,
    [AllowEmptyCollection()][object[]]$RecoveryDetails = @(),
    [AllowNull()][hashtable]$ReadCache
  )
  # The classification comes from the prepared batch; licenses and the owner sign-in come from this run.
  $result = [pscustomobject]@{ Available=$false; Reason=''; BatchId=[string]$Batch.BatchId; BatchCreatedUtc=[string]$Batch.BatchCreatedUtc
    ReferenceUtc=[string]$Batch.ReferenceUtc; NotCandidate=$null; Rows=@() }
  if (-not $Batch.Ready) { $result.Reason = "prepared batch: $([string]$Batch.Reason)"; return $result }
  if (-not $ActiveSource.Ready) { $result.Reason = "Entra users source: $([string]$ActiveSource.Reason)"; return $result }
  try {
    $owners = @{}
    foreach ($row in @($Batch.Rows)) { if ($row.UserId) { $owners[[string]$row.UserId] = $true } }
    $accounts = @{}
    $duplicates = @{}
    foreach ($row in (Import-LicensesSourceCsvCached -Source $ActiveSource -Cache $ReadCache)) {
      if ([string]$row.TenantKey -ine $ExpectedTenantKey) { throw 'another tenant is present in the Entra users source' }
      $id = ([string]$row.'Object Id').Trim().ToLowerInvariant()
      if (-not $id -or -not $owners.ContainsKey($id)) { continue }
      if ($accounts.ContainsKey($id)) { $duplicates[$id] = $true; continue }
      $accounts[$id] = $row
    }
    $recoveryByUser = @{}
    foreach ($item in @($RecoveryDetails)) {
      $id = ([string]$item.UserId).Trim().ToLowerInvariant()
      if (-not $id) { continue }
      if (-not $recoveryByUser.ContainsKey($id)) { $recoveryByUser[$id] = [Collections.Generic.List[string]]::new() }
      $recoveryByUser[$id].Add(([string]$item.License).Replace('Microsoft 365 ',''))
    }
    $rows = foreach ($row in @($Batch.Rows)) {
      $id = [string]$row.UserId
      $check = 'Confirmed'
      if ($row.State -ceq 'Strong candidate') {
        if (-not $accounts.ContainsKey($id) -or $duplicates.ContainsKey($id)) { $check = 'Owner not found in the current Entra export' }
        else {
          $account = $accounts[$id]
          $latest = $null
          foreach ($name in @('LastSignInDateTimeIso8601','LastNonInteractiveSignInDateTimeIso8601','LastSuccessfulSignInDateTimeIso8601','LastSuccessfulSignInDateTime')) {
            $value = ConvertTo-LicensesSignInUtc (Get-LicensesOptionalProperty $account $name)
            if ($null -ne $value -and ($null -eq $latest -or $value -gt $latest)) { $latest = $value }
          }
          $batchLatest = ConvertTo-LicensesSignInUtc $row.OwnerLastSignInUtc
          # One minute absorbs the second rounding between the two exports.
          if ($null -ne $latest -and ($null -eq $batchLatest -or $latest -gt $batchLatest.AddMinutes(1))) { $check = 'Owner signed in after the prepared batch' }
        }
      }
      $skus = if ($id -and $AllSkusByUser.Contains($id)) { @($AllSkusByUser[$id].Keys | Sort-Object) } else { @() }
      $suites = if ($id -and $TargetSuitesByUser.Contains($id)) { @($TargetSuitesByUser[$id].Keys | Sort-Object | ForEach-Object { ([string]$_).Replace('Microsoft 365 ','') }) } else { @() }
      $recovery = if ($id -and $recoveryByUser.ContainsKey($id)) { @($recoveryByUser[$id] | Sort-Object -Unique) } else { @() }
      [pscustomobject][ordered]@{
        State = [string]$row.State; SameDayCheck = $check; MailboxGuid = [string]$row.MailboxGuid; PrimarySmtpAddress = [string]$row.PrimarySmtpAddress
        UserId = $id; Domain = [string]$row.Domain; Country = [string]$row.Country
        Licenses = ($skus -join '; '); TargetSuites = ($suites -join '; '); RecoveryLicenses = ($recovery -join '; ')
        DecisionReason = [string]$row.DecisionReason; SecondaryReasons = [string]$row.SecondaryReasons
        ActiveDelegates = [string]$row.ActiveDelegates; Delegates = [string]$row.Delegates; MailboxSizeGB = [string]$row.MailboxSizeGB
        DaysSinceOwnerSignIn = [string]$row.DaysSinceOwnerSignIn
      }
    }
    $result.Rows = @($rows)
    $result.NotCandidate = [long]$Batch.NotCandidate
    $result.Available = $true
  }
  catch { $result.Reason = $_.Exception.Message; $result.Rows = @() }
  return $result
}

function Get-LicensesSharedConversionCounts {
  param([AllowEmptyCollection()][object[]]$Rows = @())
  # Pure function of the published rows, so the tenant and every AD domain view reconcile by construction.
  $suiteNames = @('F1','F3','E3','E5')
  $counts = [ordered]@{ Strong=0L; StrongChanged=0L; StrongConfirmed=0L; StrongLicensed=0L; StrongTargetSuite=0L; StrongOtherSkusOnly=0L; StrongInRecovery=0L
    Review=0L; ReviewLicensed=0L; ReviewTargetSuite=0L; StrongSuites=[ordered]@{}; ReviewSuites=[ordered]@{}; ReviewReasons=@() }
  foreach ($name in $suiteNames) { $counts.StrongSuites[$name] = 0L; $counts.ReviewSuites[$name] = 0L }
  $reasons = @{}
  foreach ($row in @($Rows)) {
    $suites = @(([string]$row.TargetSuites).Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $licensed = [bool]([string]$row.Licenses).Trim()
    if ([string]$row.State -ceq 'Strong candidate') {
      $counts.Strong++
      if ([string]$row.SameDayCheck -cne 'Confirmed') { $counts.StrongChanged++; continue }
      $counts.StrongConfirmed++
      if (-not $licensed) { continue }
      $counts.StrongLicensed++
      if ($suites.Count) { $counts.StrongTargetSuite++ } else { $counts.StrongOtherSkusOnly++ }
      if (([string]$row.RecoveryLicenses).Trim()) { $counts.StrongInRecovery++ }
      foreach ($suite in $suites) { if ($counts.StrongSuites.Contains($suite)) { $counts.StrongSuites[$suite]++ } }
    }
    elseif ([string]$row.State -ceq 'Review') {
      $counts.Review++
      $reason = ([string]$row.DecisionReason).Trim()
      if ($reason) { $reasons[$reason] = 1L + $(if ($reasons.ContainsKey($reason)) { $reasons[$reason] } else { 0L }) }
      if (-not $licensed) { continue }
      $counts.ReviewLicensed++
      if ($suites.Count) { $counts.ReviewTargetSuite++ }
      foreach ($suite in $suites) { if ($counts.ReviewSuites.Contains($suite)) { $counts.ReviewSuites[$suite]++ } }
    }
  }
  $counts.ReviewReasons = @($reasons.GetEnumerator() | Sort-Object @{ Expression={ $_.Value }; Descending=$true }, @{ Expression={ $_.Key } } |
    Select-Object -First 3 | ForEach-Object { [pscustomobject]@{ Reason=[string]$_.Key; Count=[long]$_.Value } })
  return [pscustomobject]$counts
}

function Publish-LicensesReportSnapshot {
  param(
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)][string]$TenantKey,
    [Parameter(Mandatory)][string]$CollectedAtUtc,
    [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$SummaryRows,
    [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$AdditionalRows,
    [AllowNull()]$Usage,
    [AllowNull()]$AssignmentIssues,
    [AllowNull()]$ReceiptRun
  )
  $snapshotId = [guid]::NewGuid().ToString('N')
  $convertCounts = {
    param($Metric, [string]$Product)
    if (-not ($Metric -and $Metric.Available)) { return $null }
    $counts = [ordered]@{}
    foreach ($key in @('Assigned','Disabled','DisabledUnknown','AdEntraInactive','AdEntraUnknown',
                       'MailboxInactive','MailboxUnknown','M365Inactive','M365Unknown',
                       'LocalAppsInactive','LocalAppsUnknown','Multiple','MultipleUnknown',
                       'MultipleAll','MultipleAllUnknown','SharedLicensed','SharedUnder50',
                       'SharedEligible','SharedUnknown','SharedE3Plan2Review','RecoveryCandidates','RecoveryUnknown',
                       'RecoveryPrimaryPc','RecoveryPrimaryPcUnknown')) {
      $counts[$key] = if (($key -like 'LocalApps*' -and $Product -notin @('Microsoft 365 E3','Microsoft 365 E5')) -or
                          ($key -like 'Shared*' -and -not $Usage.SharedSourceReady) -or
                          ($key -like 'RecoveryPrimaryPc*' -and -not $Usage.IntuneSourceReady)) {
        $null
      } else { [long]$Metric.Counts[$key] }
    }
    return $counts
  }
  $metricByProduct = @{}
  if ($Usage) { foreach ($metric in @($Usage.Rows)) { $metricByProduct[[string]$metric.Product] = $metric } }
  $products = foreach ($row in $SummaryRows) {
    $metric = if ($metricByProduct.ContainsKey([string]$row.Product)) { $metricByProduct[[string]$row.Product] } else { $null }
    $counts = & $convertCounts $metric ([string]$row.Product)
    [ordered]@{
      Product = [string]$row.Product
      Enabled = [long]$row.Enabled
      Consumed = [long]$row.Consumed
      Subscribed = [bool]$row.Subscribed
      UsageAvailable = [bool]($metric -and $metric.Available)
      Counts = $counts
    }
  }
  $otherProducts = foreach ($row in $AdditionalRows) {
    [ordered]@{ Product=[string]$row.Product; Enabled=[long]$row.Enabled; Consumed=[long]$row.Consumed; Subscribed=[bool]$row.Subscribed }
  }
  $sources = [System.Collections.Generic.List[object]]::new()
  # This run's tenant CSV: its staged copy while the run is staged, never the previous run's DATA-LAST file.
  $tenantPath = Get-LicensesPublicationPath -Path (Join-Path $Folder 'M365_Licenses_Tenant.csv')
  if (-not (Test-Path -LiteralPath $tenantPath -PathType Leaf)) { throw 'Tenant license CSV is missing before report snapshot publication.' }
  $tenantHashBefore = (Get-FileHash -LiteralPath $tenantPath -Algorithm SHA256).Hash
  $tenantSource = Read-LicensesTenantSnapshot -Path $tenantPath -ExpectedTenantKey $TenantKey
  # A missing or ambiguous SKU is not evidence of zero stock. Count only the
  # active standalone SKU; other suites are deliberately not added here.
  $plan2Stock = Get-LicensesStandalonePlan2Stock -TenantRows $tenantSource.Rows -CollectedAtUtc $tenantSource.CollectedAtUtc
  $sharedMigration=Get-LicensesSharedMigrationEvidence -Folder $Folder -TenantKey $TenantKey
  $equivalentStock=$null; $planCatalogSource=$null
  try {
    $currentProof=if($ReceiptRun){[pscustomobject]@{RunId=[string]$ReceiptRun.RunId;Hashes=$ReceiptRun.Hashes}}else{$null}
    $planCatalogSource=Get-LicensesCsvSource -Folder $Folder -FileName 'M365_Licenses_ServicePlans_Catalog.csv' -Columns @('TenantKey','SkuId','PlanName') -AsOfUtc ([datetimeoffset]::Parse($CollectedAtUtc).UtcDateTime) -CollectorManifestName 'SmartInventory_SmartM365-Licences-Inventory.current.json.txt' -RequireFileReceipt -CurrentRunPublication $currentProof
    if ($planCatalogSource.Ready) {
      $equivalentStock=Get-LicensesEquivalentPlan2Stock -TenantRows $tenantSource.Rows -CatalogRows @(Import-LicensesSourceCsv -Source $planCatalogSource) -TenantKey $TenantKey
    }
  } catch { WriteLog -Message ("Equivalent Plan 2 stock not qualified: {0}" -f $_.Exception.Message) 'WARNING'; $equivalentStock=$null }
  foreach ($pair in @(
      @{ Sent=$SummaryRows; Published=@(Get-LicensesFocusedSummaryRows -TenantRows $tenantSource.Rows) },
      @{ Sent=$AdditionalRows; Published=@(Get-LicensesAdditionalOverviewRows -TenantRows $tenantSource.Rows) })) {
    for ($i=0; $i -lt $pair.Sent.Count; $i++) {
      if ([string]$pair.Sent[$i].Product -ne [string]$pair.Published[$i].Product -or
          [long]$pair.Sent[$i].Enabled -ne [long]$pair.Published[$i].Enabled -or
          [long]$pair.Sent[$i].Consumed -ne [long]$pair.Published[$i].Consumed -or
          [bool]$pair.Sent[$i].Subscribed -ne [bool]$pair.Published[$i].Subscribed) {
        throw 'Mail capacity differs from the published tenant license CSV; report snapshot was not published.'
      }
    }
  }
  if ((Get-FileHash -LiteralPath $tenantPath -Algorithm SHA256).Hash -cne $tenantHashBefore) {
    throw 'Tenant license CSV changed during report snapshot preparation.'
  }
  $sources.Add([ordered]@{ Name='M365_Licenses_Tenant.csv'; Ready=$true; Provisional=$false; Date=$tenantSource.CollectedAtUtc; Reason=''; SHA256=$tenantHashBefore })
  $seenSources = @{}
  $reportSources = [System.Collections.Generic.List[object]]::new()
  if ($Usage) { foreach ($source in @($Usage.Sources)) { $reportSources.Add($source) } }
  if ($AssignmentIssues) { foreach ($source in @($AssignmentIssues.Sources)) { $reportSources.Add($source) } }
  if ($planCatalogSource) { $reportSources.Add($planCatalogSource) }
  foreach ($source in $reportSources) {
      if ($seenSources.ContainsKey([string]$source.Name)) { continue }
      $seenSources[[string]$source.Name] = $true
      $hash = ''
      if ($source.Ready) {
        if (-not (Test-Path -LiteralPath $source.Path -PathType Leaf)) { throw "Qualified source disappeared before snapshot publication: $($source.Name)" }
        if ($source.ModifiedUtc -and (Get-Item -LiteralPath $source.Path -ErrorAction Stop).LastWriteTimeUtc -ne $source.ModifiedUtc) {
          throw "Qualified source changed during license report preparation: $($source.Name)"
        }
        $hash = (Get-FileHash -LiteralPath $source.Path -Algorithm SHA256).Hash
        if ($source.PSObject.Properties['SHA256'] -and $source.SHA256 -and $hash -cne [string]$source.SHA256) {
          throw "Qualified source bytes changed during license report preparation: $($source.Name)"
        }
        if ($source.PSObject.Properties['ReceiptPath'] -and $source.ReceiptPath) {
          Assert-SmartM365SourcePublication -ReceiptPath $source.ReceiptPath -Proof $source.Proof
          if ((Get-FileHash -LiteralPath $source.ReceiptPath -Algorithm SHA256).Hash -cne [string]$source.ReceiptHash) {
            throw "Qualified source receipt changed during license report preparation: $($source.Name)"
          }
        }
      }
      $sourceMetadata = [ordered]@{ Name=[string]$source.Name; Ready=[bool]$source.Ready; Provisional=([bool]$source.Forced -or ($source.PSObject.Properties['PartialScopeAccepted'] -and $source.PartialScopeAccepted)); Date=[string]$source.Date; Reason=[string]$source.Reason; SHA256=$hash }
      if ($source.PSObject.Properties['PartialScopeAccepted'] -and $source.PartialScopeAccepted) { $sourceMetadata.DomainCoverage = $source.DomainCoverage }
      $sources.Add($sourceMetadata)
  }
  $convertGap = {
    param($MailboxGap)
    if (-not $MailboxGap) { return $null }
    $gap = [ordered]@{}
    foreach ($name in @('UserMailboxes','NoUserMailbox')) {
      $item = $MailboxGap.$name
      if (-not $item -or -not $item.Available) {
        $gap[$name] = [ordered]@{ Available=$false; Reason=if ($item) { [string]$item.Reason } else { 'source unavailable' } }
        continue
      }
      $values = [ordered]@{ Available=$true; Reason='' }
      foreach ($key in @('Total','Universe','OtherSkus','NoSkus','Unknown','Guests','MemberEnabled','MemberDisabled','EntraEnabled','EntraDisabled','EntraStateUnknown')) {
        $property = $item.PSObject.Properties[$key]
        if ($property) { $values[$key] = [long]$property.Value }
      }
      if ($name -eq 'UserMailboxes') {
        $values.EntraStateAvailable = [bool]$item.EntraStateAvailable
        if (-not $item.EntraStateAvailable) {
          foreach ($key in @('EntraEnabled','EntraDisabled','EntraStateUnknown')) { $values[$key] = $null }
        }
      }
      $gap[$name] = $values
    }
    return $gap
  }
  $convertAdGap = {
    param($AdGapActivity)
    if (-not $AdGapActivity) { return $null }
    $ad = $AdGapActivity
    $adGap = [ordered]@{ Available=[bool]$ad.Available; Provisional=[bool]$ad.Provisional; Reason=[string]$ad.Reason }
    if ($ad.Available) {
      foreach ($key in @('Members','AdObserved','NoObservedMatch','Ambiguous','AdEnabledRecent','AdEnabledInactive','AdEnabledNoDate','AdDisabled','AdEnabledUnknown')) {
        $adGap[$key] = if ($null -eq $ad.$key) { $null } else { [long]$ad.$key }
      }
      $adGap.UnmatchedScopeUnknown = [long]$ad.UnmatchedScopeUnknown
    }
    return $adGap
  }
  $gap = if ($Usage) { & $convertGap $Usage.MailboxGap } else { $null }
  $adGap = if ($Usage) { & $convertAdGap $Usage.AdGapActivity } else { $null }
  $recovery = @(if ($Usage) { $Usage.RecoveryDetails })
  $downgrade = @(if ($Usage) { $Usage.DowngradeDetails })
  $assignment = if ($AssignmentIssues) { $AssignmentIssues } else { [pscustomobject]@{ Available=$false; Reason='assignment issues not analyzed'; Counts=@{}; Rows=@() } }
  foreach ($product in $products) {
    if ($product.UsageAvailable -and @($recovery | Where-Object License -eq $product.Product).Count -ne $product.Counts.RecoveryCandidates) {
      throw "Recovery detail does not reconcile with $($product.Product)."
    }
  }
  if ($Usage -and $Usage.DowngradeReview -and $Usage.DowngradeReview.Available -and
      $downgrade.Count -ne [long]$Usage.DowngradeReview.Candidates) { throw 'Downgrade detail does not reconcile with its KPI.' }
  # Additive in schema 2: AD domain and country views; their failure never withholds the tenant report.
  $adScopeDocument = $null
  $usageScope = if ($Usage -and $Usage.PSObject.Properties['AdScope']) { $Usage.AdScope } else { $null }
  if ($usageScope) {
    $adScopeDocument = [ordered]@{ Available=$false; Provisional=[bool]$usageScope.Provisional; Reason=[string]$usageScope.Reason; ByDomain=@(); ByCountry=@(); Users=@(); Domains=@() }
    if ($usageScope.Available) {
      try {
        $referenced = @{}
        foreach ($item in @($recovery) + @($downgrade) + @($assignment.Rows)) {
          $key = ([string]$item.UserId).Trim().ToLowerInvariant()
          if ($key) { $referenced[$key] = $true }
        }
        # Only users that appear in this report are published with their scope, never the whole directory.
        $scopeOf = @{}
        $users = @(foreach ($userId in @($referenced.Keys | Sort-Object)) {
          $scope = Get-LicensesUserScope -AdScopes $usageScope -UserId $userId
          $scopeOf[$userId] = [string]$scope.Domain
          [ordered]@{ UserId=$userId; Status=[string]$scope.Status; Domain=[string]$scope.Domain; Country=[string]$scope.Country }
        })
        $domainDocuments = @(foreach ($domainScope in @($usageScope.Domains)) {
          $domain = [string]$domainScope.Domain
          $domainMetrics = @{}
          foreach ($metric in @($domainScope.Rows)) { $domainMetrics[[string]$metric.Product] = $metric }
          $domainProducts = @(foreach ($row in $SummaryRows) {
            $metric = if ($domainMetrics.ContainsKey([string]$row.Product)) { $domainMetrics[[string]$row.Product] } else { $null }
            $counts = & $convertCounts $metric ([string]$row.Product)
            if ($counts) {
              $actual = @($recovery | Where-Object { $_.License -eq $row.Product -and $scopeOf[([string]$_.UserId).ToLowerInvariant()] -ceq $domain }).Count
              if ($actual -ne [long]$counts.RecoveryCandidates) { throw "Recovery detail does not reconcile with $($row.Product) in AD domain $domain." }
            }
            [ordered]@{ Product=[string]$row.Product; UsageAvailable=[bool]($metric -and $metric.Available); Counts=$counts }
          })
          $review = $domainScope.DowngradeReview
          if ($review -and $review.Available -and
              @($downgrade | Where-Object { $scopeOf[([string]$_.UserId).ToLowerInvariant()] -ceq $domain }).Count -ne [long]$review.Candidates) {
            throw "Downgrade detail does not reconcile with its KPI in AD domain $domain."
          }
          $assignmentCounts = $null
          if ($assignment.Available) {
            $assignmentCounts = [ordered]@{}
            foreach ($product in @($SummaryRows | ForEach-Object { [string]$_.Product })) {
              $domainRows = @($assignment.Rows | Where-Object { $_.Product -eq $product -and $scopeOf[([string]$_.UserId).ToLowerInvariant()] -ceq $domain })
              $assignmentCounts[$product] = [ordered]@{
                CapacityWait = @($domainRows | Where-Object Category -eq 'Capacity wait' | Select-Object -ExpandProperty UserId -Unique).Count
                OtherErrors = @($domainRows | Where-Object Category -eq 'Licensing error' | Select-Object -ExpandProperty UserId -Unique).Count
              }
            }
          }
          [ordered]@{ Domain=$domain; Products=$domainProducts; E3ToF3Review=$review; MailboxGap=(& $convertGap $domainScope.MailboxGap)
            AdGapActivity=(& $convertAdGap $domainScope.AdGapActivity); AssignmentCounts=$assignmentCounts }
        })
        $adScopeDocument.ByDomain = @($usageScope.ByDomain)
        $adScopeDocument.ByCountry = @($usageScope.ByCountry)
        $adScopeDocument.Users = $users
        $adScopeDocument.Domains = $domainDocuments
        $adScopeDocument.Available = $true
      }
      catch {
        $adScopeDocument = [ordered]@{ Available=$false; Provisional=[bool]$usageScope.Provisional; Reason=$_.Exception.Message; ByDomain=@(); ByCountry=@(); Users=@(); Domains=@() }
        WriteLog -Message ("License views by AD domain and country not published: {0}" -f $_.Exception.Message) 'WARNING'
      }
    }
  }
  $snapshot = [ordered]@{
    SchemaVersion = 2
    LogicVersion = '1.44'
    SnapshotId = $snapshotId
    TenantKey = $TenantKey
    GeneratedAtUtc = [datetimeoffset]::UtcNow.ToString('o')
    LicenseCollectedAtUtc = $CollectedAtUtc
    TenantFileCollectedAtUtc = $tenantSource.CollectedAtUtc
    ExchangePlan2StandaloneStock = $plan2Stock
    ExchangePlan2EquivalentStock = $equivalentStock
    SharedMailboxMigrationEvidence = $sharedMigration
    # Additive in schema 2: prepared conversion classification revalidated with this run's licenses and sign-ins.
    SharedConversion = if ($Usage -and $Usage.PSObject.Properties['SharedConversion']) { $Usage.SharedConversion } else { $null }
    Products = @($products)
    OtherProducts = @($otherProducts)
    E3ToF3Review = if ($Usage -and $Usage.DowngradeReview) { $Usage.DowngradeReview } else { $null }
    MailboxGap = $gap
    AdGapActivity = $adGap
    RecoveryCandidates = $recovery
    DowngradeCandidates = $downgrade
    AssignmentIssues = [ordered]@{ Available=[bool]$assignment.Available; Reason=[string]$assignment.Reason
      Counts=if ($assignment.Available) { $assignment.Counts } else { $null }; Rows=@($assignment.Rows) }
    Sources = $sources.ToArray()
    # Additive in schema 2: lets the email render from the published snapshot without recomputation.
    Rendering = [ordered]@{
      UsageAvailable = [bool]$Usage
      SharedSourceReady = [bool]($Usage -and $Usage.SharedSourceReady)
      IntuneSourceReady = [bool]($Usage -and $Usage.IntuneSourceReady)
      AdSourceForced = [bool]($Usage -and $Usage.AdSourceForced)
      EntraStateReason = if ($Usage -and $Usage.MailboxGap -and $Usage.MailboxGap.UserMailboxes) { [string]$Usage.MailboxGap.UserMailboxes.EntraStateReason } else { '' }
      UsageSources = @(if ($Usage) {
        foreach ($source in @($Usage.Sources)) {
          [ordered]@{ Name=[string]$source.Name; Ready=[bool]$source.Ready; Forced=[bool]$source.Forced
            PartialScopeAccepted=[bool]($source.PSObject.Properties['PartialScopeAccepted'] -and $source.PartialScopeAccepted)
            Date=[string]$source.Date; Provenance=[string]$source.Provenance; Reason=[string]$source.Reason }
        }
      })
    }
  }
  # Additive in schema 2: the licensing receipt run that proves this report's licensing inputs.
  if ($ReceiptRun) { $snapshot.ReceiptRun = [ordered]@{ Producer=[string]$ReceiptRun.Producer; RunId=[string]$ReceiptRun.RunId; StartedAtUtc=[string]$ReceiptRun.StartedAtUtc } }
  if ($adScopeDocument) { $snapshot.AdScope = $adScopeDocument }
  # Promoted with the report CSVs and the receipt when the run is staged.
  $path = Get-LicensesPublicationPath -Path (Join-Path $Folder 'M365_Licenses_ReportSnapshot.json.txt') -Artifact
  $bytes = [Text.UTF8Encoding]::new($false).GetBytes(($snapshot | ConvertTo-Json -Depth 16 -Compress))
  $document = [Text.Encoding]::UTF8.GetString($bytes) | ConvertFrom-Json -ErrorAction Stop
  if ([string]$document.SnapshotId -ne $snapshotId -or [string]$document.TenantKey -ne $TenantKey -or
      @($document.Products).Count -ne 4 -or @($document.OtherProducts).Count -ne 3) {
    throw 'License report snapshot failed its identity or product validation.'
  }
  $pending = "$path.$snapshotId.pending"
  try {
    $stream = [IO.File]::Open($pending, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
    try { $stream.Write($bytes, 0, $bytes.Length); $stream.Flush($true) } finally { $stream.Dispose() }
    $expectedHash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
    if ((Get-FileHash -LiteralPath $pending -Algorithm SHA256).Hash -ne $expectedHash) { throw 'Staged license report snapshot hash differs.' }
    [IO.File]::Move($pending, $path, $true)
    if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $expectedHash) { throw 'Published license report snapshot hash differs.' }
  }
  finally { if (Test-Path -LiteralPath $pending -PathType Leaf) { Remove-Item -LiteralPath $pending -Force -ErrorAction SilentlyContinue } }
  $csvPaths = @(Publish-LicensesReportCsv -Folder $Folder -Snapshot $snapshot -SnapshotSha256 $(if ($ReceiptRun) { $expectedHash } else { '' }))
  return [pscustomobject]@{ Id=$snapshotId; Path=$path; Data=$snapshot; CsvPaths=$csvPaths }
}

function Write-LicensesDailyMailState {
  param(
    [Parameter(Mandatory)][System.IO.FileStream]$Stream,
    [Parameter(Mandatory)][AllowEmptyCollection()][byte[]]$Bytes
  )
  $Stream.SetLength(0)
  $Stream.Position = 0
  $Stream.Write($Bytes, 0, $Bytes.Length)
  $Stream.Flush($true)
}

function Enter-LicensesDailyMailGate {
  param(
    [Parameter(Mandatory)][string]$Path,
    [Parameter(Mandatory)][string]$TenantKey,
    [switch]$Force,
    [datetimeoffset]$NowUtc = [datetimeoffset]::UtcNow,
    # Weekly: at most once per Monday-to-Sunday week, due from WeekDay; a missed day is caught up later in the week.
    [ValidateSet('Daily','Weekly')][string]$Frequency = 'Daily',
    [DayOfWeek]$WeekDay = [DayOfWeek]::Monday,
    # Manual email-only runs do not wait for WeekDay; the once-per-week limit still applies.
    [switch]$IgnoreWeekDay
  )
  if (-not (Test-Path -LiteralPath (Split-Path -Path $Path -Parent) -PathType Container)) {
    throw "License summary mail state folder does not exist: $Path"
  }
  $timeZone = try { [TimeZoneInfo]::FindSystemTimeZoneById('Romance Standard Time') }
              catch { [TimeZoneInfo]::FindSystemTimeZoneById('Europe/Paris') }
  $localDate = [TimeZoneInfo]::ConvertTime($NowUtc, $timeZone).Date
  $day = $localDate.ToString('yyyy-MM-dd')
  $mondayIndex = { param([DayOfWeek]$Value) ([int]$Value + 6) % 7 }
  $weekStart = $localDate.AddDays(-(& $mondayIndex $localDate.DayOfWeek))
  if ($Frequency -eq 'Weekly' -and -not $Force -and -not $IgnoreWeekDay -and (& $mondayIndex $localDate.DayOfWeek) -lt (& $mondayIndex $WeekDay)) {
    return [pscustomobject]@{ Skip=$true; Reason=("weekly email is due from {0}, today is {1}" -f $WeekDay, $localDate.DayOfWeek); Stream=$null; Day=$day; PreviousBytes=$null }
  }
  $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
  try {
    if ($stream.Length -gt 16384) { throw "License summary mail state is unexpectedly large: $Path" }
    $previous = [byte[]]::new([int]$stream.Length)
    if ($previous.Length -gt 0) {
      $stream.Position = 0
      $read = 0
      while ($read -lt $previous.Length) {
        $count = $stream.Read($previous, $read, $previous.Length - $read)
        if ($count -eq 0) { throw "License summary mail state could not be read: $Path" }
        $read += $count
      }
      try {
        $state = [Text.Encoding]::UTF8.GetString($previous) | ConvertFrom-Json -AsHashtable -ErrorAction Stop
        if ($state -isnot [System.Collections.IDictionary] -or
            -not $state.Contains('TenantKey') -or -not $state.Contains('LocalDate') -or
            [string]$state.Status -notin @('Sent','Pending','Queued') -or
            [string]$state.LocalDate -notmatch '^\d{4}-\d{2}-\d{2}$') {
          throw 'Invalid license summary mail state structure.'
        }
      }
      catch {
        if (-not $Force) { throw "License summary mail state is unreadable; use -ForceLicenseSummaryEmail after checking delivery: $Path" }
        $state = $null
      }
      if ($state -and [string]$state.TenantKey -ne $TenantKey) {
        throw "License summary mail state belongs to another tenant: $Path"
      }
      $stateDay = if ($state) { [string]$state.LocalDate } else { '' }
      $samePeriod = if ($Frequency -eq 'Weekly' -and $stateDay) {
        $stateDate = [datetime]::ParseExact($stateDay, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
        $stateDate.AddDays(-(& $mondayIndex $stateDate.DayOfWeek)) -eq $weekStart
      } else { $stateDay -eq $day }
      if ($state -and $samePeriod -and -not $Force) {
        $period = if ($Frequency -eq 'Weekly') { "this week ($stateDay)" } else { $day }
        $reason = if ([string]$state.Status -eq 'Sent') { "already sent on $period" }
                  elseif ([string]$state.Status -eq 'Queued') { "already queued on $period for scheduled delivery by the orchestrator report mail queue" }
                  elseif ([string]$state.Status -eq 'Pending') { "delivery is pending or uncertain on $period" }
                  else { throw "License summary mail state has an unknown status: $Path" }
        $stream.Dispose()
        return [pscustomobject]@{ Skip=$true; Reason=$reason; Stream=$null; Day=$day; PreviousBytes=$previous }
      }
    }
    $pending = [ordered]@{ TenantKey=$TenantKey; LocalDate=$day; Status='Pending'; LastAttemptUtc=$NowUtc.ToString('o') }
    $bytes = [Text.UTF8Encoding]::new($false).GetBytes(($pending | ConvertTo-Json -Compress))
    Write-LicensesDailyMailState -Stream $stream -Bytes $bytes
    return [pscustomobject]@{ Skip=$false; Reason=''; Stream=$stream; Day=$day; PreviousBytes=$previous }
  }
  catch {
    $stream.Dispose()
    throw
  }
}

function Get-LicensesOptionalProperty {
  param([AllowNull()]$InputObject, [Parameter(Mandatory)][string]$Name)
  if ($null -eq $InputObject) { return $null }
  $property = $InputObject.PSObject.Properties[$Name]
  if ($property) { return $property.Value }
  return $null
}

function Get-LicensesDecisionSettings {
  param([AllowNull()]$Config, [Parameter(Mandatory)][string]$ExclusionsPath)
  # Exclusions are versioned with the script so repository updates always reach the servers;
  # the local JSON can only add exclusions, never remove a versioned one.
  if (-not (Test-Path -LiteralPath $ExclusionsPath -PathType Leaf)) { throw "License decision exclusions are missing: $ExclusionsPath" }
  try { $document = [IO.File]::ReadAllText($ExclusionsPath) | ConvertFrom-Json -ErrorAction Stop }
  catch { throw "License decision exclusions are not valid JSON: $($_.Exception.Message)" }
  if (-not [string]$document.Version -or @($document.Exclusions).Count -eq 0) { throw 'License decision exclusions need a Version and at least one exclusion.' }
  $excluded = @{}
  foreach ($item in @($document.Exclusions)) {
    $sku = ([string]$item.SkuPartNumber).Trim()
    if (-not $sku -or -not ([string]$item.Reason).Trim()) { throw 'Each versioned license exclusion needs SkuPartNumber and Reason.' }
    $excluded[$sku.ToUpperInvariant()] = [string]$item.Reason
  }
  foreach ($item in @((Get-ScriptLocalConfigValue -Config $Config -Name 'LicenseDecisionAdditionalExcludedSkus' -DefaultValue @()))) {
    if ($null -eq $item) { continue }
    $sku = ([string]$item.SkuPartNumber).Trim()
    if (-not $sku -or -not ([string]$item.Reason).Trim()) { throw 'LicenseDecisionAdditionalExcludedSkus entries need SkuPartNumber and Reason.' }
    if (-not $excluded.ContainsKey($sku.ToUpperInvariant())) { $excluded[$sku.ToUpperInvariant()] = 'Local: {0}' -f [string]$item.Reason }
  }
  $settings = [pscustomobject]@{
    CopilotInactivityDays = [int](Get-ScriptLocalConfigValue -Config $Config -Name 'LicenseDecisionCopilotInactivityDays' -DefaultValue 60)
    CopilotAssignmentGraceDays = [int](Get-ScriptLocalConfigValue -Config $Config -Name 'LicenseDecisionCopilotAssignmentGraceDays' -DefaultValue 30)
    MailboxReviewSizeGB = [double](Get-ScriptLocalConfigValue -Config $Config -Name 'LicenseDecisionMailboxReviewSizeGB' -DefaultValue 50)
    ExcludedSkus = $excluded
  }
  if ($settings.CopilotInactivityDays -lt 1 -or $settings.CopilotAssignmentGraceDays -lt 0 -or $settings.MailboxReviewSizeGB -le 0) {
    throw 'License decision settings must be positive (inactivity days, grace days, mailbox review size).'
  }
  return $settings
}

function Read-LicensesDependencyRules {
  param([Parameter(Mandatory)][string]$Path)
  if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "License dependency rules are missing: $Path" }
  $document = [IO.File]::ReadAllText($Path) | ConvertFrom-Json -ErrorAction Stop
  $rules = [System.Collections.Generic.List[object]]::new()
  foreach ($dependency in @($document.Dependencies)) {
    $dependents = @($dependency.Dependent | ForEach-Object { ([string]$_).Trim().ToUpperInvariant() } | Where-Object { $_ })
    $qualifying = @($dependency.QualifyingAnyOf | ForEach-Object { ([string]$_).Trim().ToUpperInvariant() } | Where-Object { $_ })
    if ($dependents.Count -eq 0 -or $qualifying.Count -eq 0 -or -not [string]$dependency.Source -or -not [string]$dependency.SourceDate) {
      throw 'Each license dependency needs Dependent, QualifyingAnyOf, Source and SourceDate.'
    }
    $rules.Add([pscustomobject]@{ Dependents=$dependents; Qualifying=$qualifying; Source=[string]$dependency.Source; SourceDate=[string]$dependency.SourceDate })
  }
  return $rules.ToArray()
}

function Get-LicensesAccountState {
  param([AllowNull()]$ActiveRow, [Parameter(Mandatory)]$AdSource, [System.Collections.IDictionary]$AdByImmutable, [System.Collections.IDictionary]$AdByUpn, [System.Collections.IDictionary]$DuplicateAdUpns)
  # Entra and AD together; a disagreement is a review, never a removal.
  if ($null -eq $ActiveRow) { return [pscustomobject]@{ State='Unknown'; Reason='Account not found in the Entra active users export'; Entra='N/D'; Ad='N/D' } }
  $entra = ([string]$ActiveRow.AccountEnabled).Trim().ToLowerInvariant()
  if ($entra -notin @('true','false')) { return [pscustomobject]@{ State='Unknown'; Reason='Entra account state is not measured'; Entra='N/D'; Ad='N/D' } }
  $immutable = ([string]$ActiveRow.OnPremisesImmutableId).Trim().ToLowerInvariant()
  if (-not $immutable) {
    $state = if ($entra -eq 'false') { 'Disabled' } else { 'Enabled' }
    return [pscustomobject]@{ State=$state; Reason='Cloud-only account'; Entra=$entra; Ad='Not synchronized' }
  }
  if (-not $AdSource.Ready) {
    if ($entra -eq 'true') { return [pscustomobject]@{ State='Enabled'; Reason=''; Entra=$entra; Ad='N/D' } }
    return [pscustomobject]@{ State='Review'; Reason='Entra disabled; AD state is not measured'; Entra=$entra; Ad='N/D' }
  }
  $upn = ([string]$ActiveRow.'User principal name').Trim().ToLowerInvariant()
  $adRow = $null
  if ($AdByImmutable.Contains($immutable)) { $adRow = $AdByImmutable[$immutable] }
  elseif ($upn -and $AdByUpn.Contains($upn) -and -not $DuplicateAdUpns.Contains($upn)) { $adRow = $AdByUpn[$upn] }
  if ($null -eq $adRow) {
    if ($entra -eq 'true') { return [pscustomobject]@{ State='Enabled'; Reason=''; Entra=$entra; Ad='Not found' } }
    $why = if ($AdSource.PartialScopeAccepted) { 'Entra disabled; AD account not found in the collected domains' } else { 'Entra disabled; synchronized AD account not found' }
    return [pscustomobject]@{ State='Review'; Reason=$why; Entra=$entra; Ad='Not found' }
  }
  $ad = ([string]$adRow.Enabled).Trim().ToLowerInvariant()
  if ($ad -notin @('true','false')) { return [pscustomobject]@{ State='Review'; Reason='AD account state is not measured'; Entra=$entra; Ad='N/D' } }
  if ($entra -eq 'false' -and $ad -eq 'false') { return [pscustomobject]@{ State='Disabled'; Reason='Disabled in Entra and AD'; Entra=$entra; Ad=$ad } }
  if ($entra -eq 'true' -and $ad -eq 'true') { return [pscustomobject]@{ State='Enabled'; Reason=''; Entra=$entra; Ad=$ad } }
  $conflict = if ($entra -eq 'false') { 'Entra disabled but AD enabled' } else { 'AD disabled but Entra enabled' }
  return [pscustomobject]@{ State='Review'; Reason="Directory state conflict: $conflict"; Entra=$entra; Ad=$ad }
}

function Get-LicensesMailboxGuard {
  param([AllowNull()]$Mailbox, [bool]$SourceReady, [double]$ReviewSizeGB)
  # Same retention checks as the suite recovery: size, archive, litigation and retention holds; unknown fails closed.
  if (-not $SourceReady) { return [pscustomobject]@{ Status='Unknown'; Reason='EXO mailbox source is not qualified' } }
  if ($null -eq $Mailbox) { return [pscustomobject]@{ Status='Unknown'; Reason='No observed EXO mailbox for the account' } }
  if (([string]$Mailbox.NativeIdentityStatus).Trim() -ne 'Observed') { return [pscustomobject]@{ Status='Unknown'; Reason='EXO mailbox identity is not observed' } }
  $size = ConvertTo-LicensesMailboxSizeGb $Mailbox.TotalItemSizeGB
  $archive = ([string]$Mailbox.ArchiveStatus).Trim().ToLowerInvariant()
  $litigation = ([string]$Mailbox.LitigationHoldEnabled).Trim().ToLowerInvariant()
  $retention = ([string]$Mailbox.RetentionHoldEnabled).Trim().ToLowerInvariant()
  if ($null -eq $size -or $archive -notin @('none','disabled','false','active','enabled','true') -or
      $litigation -notin @('true','false') -or $retention -notin @('true','false')) {
    return [pscustomobject]@{ Status='Unknown'; Reason='Mailbox size, archive or hold state is not measured' }
  }
  $blocked = @()
  if ($size -gt $ReviewSizeGB) { $blocked += ('mailbox above {0} GB' -f $ReviewSizeGB) }
  if ($archive -in @('active','enabled','true')) { $blocked += 'archive active' }
  if ($litigation -eq 'true') { $blocked += 'litigation hold' }
  if ($retention -eq 'true') { $blocked += 'retention hold' }
  if ($blocked.Count -gt 0) { return [pscustomobject]@{ Status='Blocked'; Reason=('Mailbox retention: ' + ($blocked -join ', ')) } }
  return [pscustomobject]@{ Status='Clear'; Reason='' }
}

function Get-LicensesCopilotUsageState {
  param([Parameter(Mandatory)]$Source, [datetime]$AsOfUtc, [int]$MinimumPeriodDays = 60)
  # Not measured, never zero: absent, stale, short-period or anonymized reports produce no candidate.
  $state = [pscustomobject]@{ Measured=$false; Reason=''; Rows=@{}; WindowEnd=$null }
  if (-not $Source.Ready) { $state.Reason = "Copilot usage report not qualified: $($Source.Reason)"; return $state }
  try {
    $rows = @(Import-LicensesSourceCsv -Source $Source)
    if ($rows.Count -eq 0) { $state.Reason = 'Copilot usage report is empty'; return $state }
    $refresh = $null; $index = @{}
    foreach ($row in $rows) {
      $period = ([string]$row.ReportPeriod).Trim()
      if ($period -notmatch '^D(\d+)$' -or [int]$Matches[1] -lt $MinimumPeriodDays) { $state.Reason = 'Copilot usage report period is shorter than the inactivity window'; return $state }
      $date = ConvertTo-LicensesActivityDate $row.ReportRefreshDate
      if ($null -eq $date) { $state.Reason = 'Copilot usage report refresh date is missing'; return $state }
      if ($null -eq $refresh) { $refresh = $date } elseif ($refresh -ne $date) { $state.Reason = 'Copilot usage report has mixed refresh dates'; return $state }
      $upn = ([string]$row.UserPrincipalName).Trim().ToLowerInvariant()
      if ($upn -notmatch '^[^@\s]+@[^@\s]+$') { $state.Reason = 'Copilot usage report user names are concealed (report anonymization)'; return $state }
      if ($index.ContainsKey($upn)) { $state.Reason = 'Copilot usage report has duplicate user rows'; return $state }
      $index[$upn] = $row
    }
    if ($refresh -lt $AsOfUtc.Date.AddDays(-14)) { $state.Reason = 'Copilot usage report refresh date is older than 14 days'; return $state }
    $state.Measured = $true; $state.Rows = $index; $state.WindowEnd = $refresh
  }
  catch { $state.Reason = "Copilot usage report unreadable: $($_.Exception.Message)" }
  return $state
}

function Get-LicensesCopilotActivity {
  param([Parameter(Mandatory)]$Row)
  # Only licensed Microsoft 365 Copilot app activity justifies the license; chat, Edge and agents do not.
  $licensed = $null; $chat = $null
  foreach ($column in @('Microsoft365CopilotLastActivityDate','TeamsCopilotLastActivityDate','WordCopilotLastActivityDate','ExcelCopilotLastActivityDate','PowerPointCopilotLastActivityDate','OutlookCopilotLastActivityDate','OneNoteCopilotLastActivityDate','LoopCopilotLastActivityDate')) {
    $date = ConvertTo-LicensesActivityDate $Row.$column
    if ($date -and (-not $licensed -or $date -gt $licensed)) { $licensed = $date }
  }
  foreach ($column in @('CopilotChatLastActivityDate','CopilotChatWorkLastActivityDate','CopilotChatWebLastActivityDate','EdgeLastActivityDate','CopilotAgentLastActivityDate')) {
    $date = ConvertTo-LicensesActivityDate $Row.$column
    if ($date -and (-not $chat -or $date -gt $chat)) { $chat = $date }
  }
  return [pscustomobject]@{ Licensed=$licensed; Chat=$chat }
}

function Get-LicensesSkuDecisions {
  param(
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)][string]$TenantKey,
    [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$TenantRows,
    [AllowNull()]$CurrentRunPublication,
    [AllowEmptyCollection()][object[]]$RecoveryDetails = @(),
    [AllowEmptyCollection()][object[]]$DowngradeDetails = @(),
    [Parameter(Mandatory)]$Settings,
    [Parameter(Mandatory)][object[]]$DependencyRules,
    [datetime]$AsOfUtc = [datetime]::UtcNow
  )
  $licensesReceipt = 'SmartInventory_SmartM365-Licences-Inventory.current.json.txt'
  $sources = [System.Collections.Generic.List[object]]::new()
  $usersSource = Get-LicensesCsvSource -Folder $Folder -FileName 'M365_Licenses_Users.csv' -Columns @('TenantKey','UserId','SkuId','SkuPartNumber','Source','GroupsAssigningSku') -AsOfUtc $AsOfUtc -CollectorManifestName $licensesReceipt -RequireFileReceipt -CurrentRunPublication $CurrentRunPublication
  $pathsSource = Get-LicensesCsvSource -Folder $Folder -FileName 'M365_Licenses_AssignmentPaths.csv' -Columns @('TenantKey','UserId','SkuId','AssignmentRoute','LastUpdatedDateTime') -AsOfUtc $AsOfUtc -CollectorManifestName $licensesReceipt -RequireFileReceipt -CurrentRunPublication $CurrentRunPublication
  $catalogSource = Get-LicensesCsvSource -Folder $Folder -FileName 'M365_Licenses_ServicePlans_Catalog.csv' -Columns @('TenantKey','SkuId','PlanName') -AsOfUtc $AsOfUtc -CollectorManifestName $licensesReceipt -RequireFileReceipt -CurrentRunPublication $CurrentRunPublication
  foreach ($source in @($usersSource,$pathsSource,$catalogSource)) {
    $sources.Add($source)
    if (-not $source.Ready) { throw "License decision source not qualified: $($source.Name): $($source.Reason)" }
  }
  $activeSource = Get-LicensesCsvSource -Folder $Folder -FileName 'M365_Users_Active.csv' -Columns @('TenantKey','Object Id','User principal name','AccountEnabled','OnPremisesImmutableId') -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-ActiveUsers-Inventory.current.json.txt'
  $adSource = Get-LicensesCsvSource -Folder $Folder -FileName 'AD_Users_AllDomains.csv' -Columns @('TenantKey','ImmutableId_AD','UserPrincipalName','Enabled') -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-ActiveDirectory-Inventory.current.json.txt' -AllowQualifiedPartialAdScope
  $exoSource = Get-LicensesCsvSource -Folder $Folder -FileName 'Exchange_EXO_Mailboxes_AllDomains.csv' -Columns @('TenantKey','ExternalDirectoryObjectId','RecipientTypeDetails','NativeIdentityStatus','TotalItemSizeGB','ArchiveStatus','LitigationHoldEnabled','RetentionHoldEnabled') -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-EXO-Mailboxes-Inventory.current.json.txt'
  $copilotSource = Get-LicensesCsvSource -Folder $Folder -FileName 'M365_Copilot_UserUsage.csv' -Columns @('TenantKey','ReportPeriod','ReportRefreshDate','UserPrincipalName','Microsoft365CopilotLastActivityDate','CopilotChatLastActivityDate') -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-CopilotUsage-Inventory.current.json.txt'
  $phoneSource = Get-LicensesCsvSource -Folder $Folder -FileName 'M365_Teams_PhoneAssignments.csv' -Columns @('TenantKey','AssignedPstnTargetId','TargetType') -AsOfUtc $AsOfUtc -CollectorManifestName 'SmartInventory_SmartM365-TeamsPhonePstnUsage-Inventory.current.json.txt'
  foreach ($source in @($activeSource,$adSource,$exoSource,$copilotSource,$phoneSource)) { $sources.Add($source) }
  if (-not $activeSource.Ready) { throw "License decision source not qualified: M365_Users_Active.csv: $($activeSource.Reason)" }

  $skuById = @{}
  foreach ($row in $TenantRows) {
    $id = ([string]$row.Id).Trim().ToLowerInvariant()
    if (-not $id) { throw 'Tenant SKU ID is missing.' }
    $skuById[$id] = $row
  }
  $plansBySku = @{}
  foreach ($row in (Import-LicensesSourceCsv -Source $catalogSource)) {
    if ([string]$row.TenantKey -cne $TenantKey) { throw 'another tenant is present in the service-plan catalog' }
    $id = ([string]$row.SkuId).Trim().ToLowerInvariant()
    if (-not $plansBySku.ContainsKey($id)) { $plansBySku[$id] = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase) }
    [void]$plansBySku[$id].Add(([string]$row.PlanName).Trim())
  }
  # Mailbox and archive plans grant a mailbox; EXCHANGE_S_FOUNDATION only supports other workloads.
  $exchangePlans = @('EXCHANGE_S_ENTERPRISE','EXCHANGE_S_STANDARD','EXCHANGE_S_DESKLESS','EXCHANGE_S_ESSENTIALS','EXCHANGE_S_ARCHIVE_ADDON','EXCHANGE_S_ARCHIVE')
  $hasPlan = { param($skuId, [string[]]$names) $set = $plansBySku[$skuId]; if (-not $set) { return $false }; foreach ($name in $names) { if ($set.Contains($name)) { return $true } }; return $false }

  $assignments = @{}
  $userIdentity = @{}
  foreach ($row in (Import-LicensesSourceCsv -Source $usersSource)) {
    if ([string]$row.TenantKey -cne $TenantKey) { throw 'another tenant is present in license assignments' }
    $userId = ([string]$row.UserId).Trim().ToLowerInvariant(); $skuId = ([string]$row.SkuId).Trim().ToLowerInvariant()
    if (-not $userId -or -not $skuId) { throw 'a license assignment has no UserId or SkuId' }
    $key = "$userId|$skuId"
    if (-not $assignments.ContainsKey($key)) {
      $assignments[$key] = [pscustomobject]@{ UserId=$userId; SkuId=$skuId; SkuPartNumber=([string]$row.SkuPartNumber).Trim(); Route=([string]$row.Source).Trim(); Groups=([string]$row.GroupsAssigningSku).Trim() }
    }
    if (-not $userIdentity.ContainsKey($userId)) {
      $userIdentity[$userId] = [pscustomobject]@{ UserPrincipalName=[string]$row.'User principal name'; DisplayName=[string]$row.'Display name' }
    }
  }
  $pathDates = @{}
  foreach ($row in (Import-LicensesSourceCsv -Source $pathsSource)) {
    if ([string]$row.TenantKey -cne $TenantKey) { throw 'another tenant is present in license assignment paths' }
    $key = '{0}|{1}' -f ([string]$row.UserId).Trim().ToLowerInvariant(), ([string]$row.SkuId).Trim().ToLowerInvariant()
    if (-not $pathDates.ContainsKey($key)) { $pathDates[$key] = [System.Collections.Generic.List[object]]::new() }
    $parsed = [datetimeoffset]::MinValue
    $text = ([string]$row.LastUpdatedDateTime).Trim()
    $pathDates[$key].Add($(if ($text -and [datetimeoffset]::TryParse($text, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsed)) { $parsed.UtcDateTime } else { $null }))
  }
  $skusByUser = @{}
  foreach ($assignment in $assignments.Values) {
    if (-not $skusByUser.ContainsKey($assignment.UserId)) { $skusByUser[$assignment.UserId] = [System.Collections.Generic.List[object]]::new() }
    $skusByUser[$assignment.UserId].Add($assignment)
  }
  $wanted = @{}; foreach ($userId in $skusByUser.Keys) { $wanted[$userId] = $true }
  $active = Read-LicensesIndexedSource -Source $activeSource -ExpectedTenantKey $TenantKey -KeyColumn 'Object Id' -WantedKeys $wanted -AsOfUtc $AsOfUtc
  if (-not $active.Ready) { throw "License decision source not qualified: M365_Users_Active.csv: $($active.Source.Reason)" }
  $wantedUpns = @{}; $wantedImmutable = @{}
  foreach ($row in $active.Rows.Values) {
    $upn = ([string]$row.'User principal name').Trim().ToLowerInvariant(); if ($upn) { $wantedUpns[$upn] = $true }
    $immutable = ([string]$row.OnPremisesImmutableId).Trim().ToLowerInvariant(); if ($immutable) { $wantedImmutable[$immutable] = $true }
  }
  $adByImmutable = @{}; $adByUpn = @{}; $duplicateAdUpns = @{}
  if ($adSource.Ready) {
    try {
      foreach ($row in (Import-LicensesSourceCsv -Source $adSource)) {
        if ([string]$row.TenantKey -cne $TenantKey) { throw 'another tenant is present in AD users' }
        if ($adSource.PartialScopeAccepted -and ([string]$row.DomainName).Trim() -notin @($adSource.DomainCoverage.CollectedDomains)) { throw 'AD CSV row is outside the qualified collected domains.' }
        $immutable = ([string]$row.ImmutableId_AD).Trim().ToLowerInvariant(); $upn = ([string]$row.UserPrincipalName).Trim().ToLowerInvariant()
        if ($immutable -and $wantedImmutable.ContainsKey($immutable)) {
          if ($adByImmutable.ContainsKey($immutable)) { throw 'duplicate AD immutable ID' }
          $adByImmutable[$immutable] = $row
        }
        if ($upn -and $wantedUpns.ContainsKey($upn)) { if ($adByUpn.ContainsKey($upn)) { $duplicateAdUpns[$upn] = $true } else { $adByUpn[$upn] = $row } }
      }
    }
    catch { $adSource.Ready = $false; $adSource.Reason = $_.Exception.Message; $adByImmutable = @{}; $adByUpn = @{}; $duplicateAdUpns = @{} }
  }
  $mailboxes = Read-LicensesIndexedSource -Source $exoSource -ExpectedTenantKey $TenantKey -KeyColumn 'ExternalDirectoryObjectId' -WantedKeys $wanted -AsOfUtc $AsOfUtc
  $resourceTargets = @{}
  if ($phoneSource.Ready) {
    try {
      foreach ($row in (Import-LicensesSourceCsv -Source $phoneSource)) {
        if ([string]$row.TenantKey -cne $TenantKey) { throw 'another tenant is present in phone assignments' }
        if (([string]$row.TargetType) -match '(?i)resource') { $resourceTargets[([string]$row.AssignedPstnTargetId).Trim().ToLowerInvariant()] = $true }
      }
    }
    catch { $phoneSource.Ready = $false; $phoneSource.Reason = $_.Exception.Message; $resourceTargets = @{} }
  }
  $copilotState = Get-LicensesCopilotUsageState -Source $copilotSource -AsOfUtc $AsOfUtc -MinimumPeriodDays $Settings.CopilotInactivityDays

  # Suite candidates already counted in ReportCandidates are referenced, never recounted.
  $referenced = @{}
  foreach ($detail in $RecoveryDetails) { $referenced[('{0}|{1}' -f ([string]$detail.UserId).ToLowerInvariant(), [string]$detail.License)] = 'ReportCandidates:Recovery' }
  foreach ($detail in $DowngradeDetails) { $key = '{0}|Microsoft 365 E3' -f ([string]$detail.UserId).ToLowerInvariant(); if (-not $referenced.ContainsKey($key)) { $referenced[$key] = 'ReportCandidates:E3 to F3 review' } }

  $copilotParts = @('MICROSOFT_365_COPILOT','M365_COPILOT')
  $rows = [System.Collections.Generic.List[object]]::new()
  $stateByUser = @{}
  $copilotUnmeasured = 0; $copilotGrace = 0
  foreach ($userId in $skusByUser.Keys) {
    $activeRow = if ($active.Rows.ContainsKey($userId) -and -not $active.Duplicates.ContainsKey($userId)) { $active.Rows[$userId] } else { $null }
    $state = Get-LicensesAccountState -ActiveRow $activeRow -AdSource $adSource -AdByImmutable $adByImmutable -AdByUpn $adByUpn -DuplicateAdUpns $duplicateAdUpns
    $stateByUser[$userId] = $state
    $identity = $userIdentity[$userId]
    $mailbox = if ($mailboxes.Ready -and $mailboxes.Rows.ContainsKey($userId) -and -not $mailboxes.Duplicates.ContainsKey($userId)) { $mailboxes.Rows[$userId] } else { $null }
    $recipient = if ($mailbox) { ([string]$mailbox.RecipientTypeDetails).Trim() } else { '' }
    $resourceReason = if ($recipient -in @('RoomMailbox','EquipmentMailbox','SchedulingMailbox')) { "Resource account ($recipient, sign-in blocked by design)" }
      elseif ($resourceTargets.ContainsKey($userId)) { 'Resource account (Teams Phone resource account, sign-in blocked by design)' }
      elseif (@(foreach ($owned in $skusByUser[$userId]) { if (& $hasPlan $owned.SkuId @('MCOEV_VIRTUALUSER')) { $owned } }).Count -gt 0) { 'Resource account (Teams Phone resource account license, sign-in blocked by design)' }
      else { '' }
    foreach ($assignment in $skusByUser[$userId]) {
      $part = $assignment.SkuPartNumber.ToUpperInvariant()
      $suiteKey = "$userId|$(Get-LicensesSuiteProduct -SkuId $assignment.SkuId -SkuPartNumber $assignment.SkuPartNumber)"
      if ($Settings.ExcludedSkus.ContainsKey($part)) { continue }
      $tenantSku = $skuById[$assignment.SkuId]
      $base = [ordered]@{
        CandidateType=''; Recommendation=''; Reason=''; SkuId=$assignment.SkuId; SkuPartNumber=$assignment.SkuPartNumber
        SkuDisplayName=$(if ($tenantSku) { [string](Get-LicensesOptionalProperty $tenantSku 'TenantSkuDisplayName') } else { '' })
        UserId=$userId; UserPrincipalName=$(if ($activeRow) { [string]$activeRow.'User principal name' } elseif ($identity) { $identity.UserPrincipalName } else { '' })
        DisplayName=$(if ($identity) { $identity.DisplayName } else { '' })
        EntraAccountEnabled=$state.Entra; AdAccountEnabled=$state.Ad; AccountState=$state.State
        AssignmentRoutes=$assignment.Route; AssignedByGroupNames=$assignment.Groups
        AssignmentLastUpdatedDateTime=''; LastLicensedActivityDate=''; LastChatActivityDate=''; ActivityWindowEnd=''
        MailboxGuard='Not applicable'; ResourceAccount=$(if ($resourceReason) { 'Yes' } else { 'No' }); DependencyStatus='Not applicable'; DependentSkus=''; CountedIn=''
      }
      $dates = @(if ($pathDates.ContainsKey("$userId|$($assignment.SkuId)")) { $pathDates["$userId|$($assignment.SkuId)"] })
      $knownDates = @($dates | Where-Object { $null -ne $_ })
      if ($knownDates.Count -gt 0) { $base.AssignmentLastUpdatedDateTime = (@($knownDates | Sort-Object -Descending)[0]).ToString('o') }
      if ($state.State -in @('Disabled','Review')) {
        $base.CandidateType = 'Disabled account'
        $reasons = [System.Collections.Generic.List[string]]::new()
        $recommendation = 'Recommended'
        if ($state.State -eq 'Review') { $recommendation = 'Review'; $reasons.Add($state.Reason) } else { $reasons.Add($state.Reason) }
        if ($resourceReason) { $recommendation = 'Review'; $reasons.Add($resourceReason) }
        if (& $hasPlan $assignment.SkuId $exchangePlans) {
          $guard = Get-LicensesMailboxGuard -Mailbox $mailbox -SourceReady $mailboxes.Ready -ReviewSizeGB $Settings.MailboxReviewSizeGB
          $base.MailboxGuard = if ($guard.Status -eq 'Clear') { 'Clear' } else { "$($guard.Status): $($guard.Reason)" }
          if ($guard.Status -eq 'Blocked') { $recommendation = 'Blocked by dependency'; $reasons.Add($guard.Reason) }
          elseif ($guard.Status -eq 'Unknown' -and $recommendation -ne 'Blocked by dependency') { $recommendation = 'Review'; $reasons.Add($guard.Reason) }
        }
        $countedIn = $referenced[$suiteKey]
        if ($countedIn) { $base.CountedIn = $countedIn; $recommendation = 'Referenced'; $reasons.Insert(0, "Counted in $countedIn") }
        $base.Recommendation = $recommendation; $base.Reason = ($reasons | Where-Object { $_ }) -join '; '
        $rows.Add([pscustomobject]$base)
        continue
      }
      $countedIn = $referenced[$suiteKey]
      if ($state.State -eq 'Enabled' -and $countedIn) {
        $base.CandidateType = 'Report candidate'; $base.Recommendation = 'Referenced'; $base.CountedIn = $countedIn; $base.Reason = "Counted in $countedIn"
        $rows.Add([pscustomobject]$base)
        continue
      }
      if ($state.State -ne 'Enabled' -or $part -notin $copilotParts) { continue }
      if (-not $copilotState.Measured) { $copilotUnmeasured++; continue }
      $upn = ([string]$base.UserPrincipalName).Trim().ToLowerInvariant()
      if (-not $upn -or -not $copilotState.Rows.ContainsKey($upn)) { $copilotUnmeasured++; continue }
      $activity = Get-LicensesCopilotActivity -Row $copilotState.Rows[$upn]
      $windowEnd = $copilotState.WindowEnd; $cutoff = $windowEnd.AddDays(-$Settings.CopilotInactivityDays)
      $base.ActivityWindowEnd = $windowEnd.ToString('yyyy-MM-dd')
      $base.LastLicensedActivityDate = if ($activity.Licensed) { $activity.Licensed.ToString('yyyy-MM-dd') } else { '' }
      $base.LastChatActivityDate = if ($activity.Chat) { $activity.Chat.ToString('yyyy-MM-dd') } else { '' }
      if ($activity.Licensed -and $activity.Licensed -ge $cutoff) { continue }
      $recommendation = 'Recommended'
      $reasons = [System.Collections.Generic.List[string]]::new()
      if ($knownDates.Count -eq 0 -or $knownDates.Count -ne $dates.Count) { $recommendation = 'Review'; $reasons.Add('Assignment date unknown') }
      else {
        # LastUpdatedDateTime is a lower bound of the assignment age; a recent update only delays the candidate.
        $latest = @($knownDates | Sort-Object -Descending)[0]
        if (($AsOfUtc - $latest).TotalDays -lt $Settings.CopilotAssignmentGraceDays) { $copilotGrace++; continue }
      }
      if ($activity.Chat -and $activity.Chat -ge $cutoff) { $recommendation = 'Review'; $reasons.Insert(0, 'Copilot Chat only') }
      else { $reasons.Insert(0, ('No Microsoft 365 Copilot activity in {0} days' -f $Settings.CopilotInactivityDays)) }
      $base.CandidateType = 'Copilot without activity'; $base.Recommendation = $recommendation; $base.Reason = $reasons -join '; '
      $rows.Add([pscustomobject]$base)
    }
  }

  # Dependency guard: a qualifying license is not removable while a dependent license on the same user would keep no qualifying license.
  $byUserSku = @{}
  $removableByUser = @{}
  foreach ($row in $rows) {
    $byUserSku["$($row.UserId)|$($row.SkuPartNumber.ToUpperInvariant())"] = $row
    if ($row.Recommendation -in @('Recommended','Referenced')) {
      if (-not $removableByUser.ContainsKey($row.UserId)) { $removableByUser[$row.UserId] = [System.Collections.Generic.List[string]]::new() }
      $removableByUser[$row.UserId].Add($row.SkuPartNumber.ToUpperInvariant())
    }
  }
  foreach ($row in $rows) {
    if ($row.Recommendation -notin @('Recommended','Referenced')) { continue }
    $part = $row.SkuPartNumber.ToUpperInvariant()
    $owned = @(foreach ($assignment in $skusByUser[$row.UserId]) { $assignment.SkuPartNumber.ToUpperInvariant() })
    $removable = @($removableByUser[$row.UserId])
    $blockedBy = [System.Collections.Generic.List[string]]::new(); $together = [System.Collections.Generic.List[string]]::new()
    foreach ($rule in $DependencyRules) {
      if ($part -notin $rule.Qualifying) { continue }
      # An E3 to F3 review keeps F3, which still qualifies when the rule lists it.
      if ($row.CountedIn -eq 'ReportCandidates:E3 to F3 review' -and 'SPE_F1' -in $rule.Qualifying) { continue }
      foreach ($dependent in @($owned | Where-Object { $_ -in $rule.Dependents })) {
        $remaining = @($owned | Where-Object { $_ -in $rule.Qualifying -and $_ -notin $removable })
        if ($remaining.Count -gt 0) { continue }
        $dependentRow = $byUserSku["$($row.UserId)|$dependent"]
        if ($dependentRow -and $dependentRow.Recommendation -in @('Recommended','Referenced')) { $together.Add($dependent) } else { $blockedBy.Add($dependent) }
      }
    }
    if ($blockedBy.Count -gt 0) {
      $row.DependencyStatus = 'Blocked by dependency'; $row.DependentSkus = (@($blockedBy | Sort-Object -Unique) -join ';')
      if ($row.Recommendation -eq 'Recommended') { $row.Recommendation = 'Blocked by dependency' }
      $row.Reason = (@($row.Reason, ('Dependent license keeps this license required: {0}' -f $row.DependentSkus)) | Where-Object { $_ }) -join '; '
    }
    elseif ($together.Count -gt 0) { $row.DependencyStatus = 'Dependents removed together'; $row.DependentSkus = (@($together | Sort-Object -Unique) -join ';') }
    else { $row.DependencyStatus = 'Clear' }
  }

  $dynamicsPattern = '^(DYN365_|DYNAMICS_365|D365_)'
  # One pass per collection: per-SKU counters instead of filtering every collection for every SKU.
  $tally = @{}
  foreach ($id in $skuById.Keys) { $tally[$id] = @{ Users=@{}; Disabled=0; Enabled=0; Recommended=0; Review=0; Blocked=0; Referenced=0 } }
  foreach ($assignment in $assignments.Values) {
    if (-not $tally.ContainsKey($assignment.SkuId)) { continue }
    $counter = $tally[$assignment.SkuId]; $counter.Users[$assignment.UserId] = $true
    $userState = $stateByUser[$assignment.UserId].State
    if ($userState -eq 'Disabled') { $counter.Disabled++ } elseif ($userState -eq 'Enabled') { $counter.Enabled++ }
  }
  foreach ($row in $rows) {
    if (-not $tally.ContainsKey($row.SkuId)) { continue }
    switch ($row.Recommendation) { 'Recommended' { $tally[$row.SkuId].Recommended++ } 'Review' { $tally[$row.SkuId].Review++ } 'Blocked by dependency' { $tally[$row.SkuId].Blocked++ } 'Referenced' { $tally[$row.SkuId].Referenced++ } }
  }
  $capacity = foreach ($id in ($skuById.Keys | Sort-Object)) {
    $tenantSku = $skuById[$id]; $part = ([string]$tenantSku.TenantSkuPartNumber).Trim(); $upper = $part.ToUpperInvariant()
    $counter = $tally[$id]
    $usage = 'Not applicable'; $usageReason = 'No usage criterion for this license'
    if ($upper -in $copilotParts) {
      if ($copilotState.Measured) { $usage = 'Measured'; $usageReason = ('Licensed Microsoft 365 Copilot activity, window ending {0}' -f $copilotState.WindowEnd.ToString('yyyy-MM-dd')) }
      else { $usage = 'Not measured'; $usageReason = $copilotState.Reason }
    }
    elseif ($upper -match $dynamicsPattern) { $usage = 'Not measured'; $usageReason = 'No Dynamics 365 product telemetry; active users are a signal only' }
    $enabled = [long]$tenantSku.TenantPrepaidEnabled; $consumed = [long]$tenantSku.TenantConsumedUnits
    [pscustomobject][ordered]@{
      SkuId=$id; SkuPartNumber=$part; SkuDisplayName=[string](Get-LicensesOptionalProperty $tenantSku 'TenantSkuDisplayName')
      ReportProduct=$(if ($suite = Get-LicensesSuiteProduct -SkuId $id -SkuPartNumber $part) { $suite } else { Get-LicensesOtherProduct -SkuPartNumber $part })
      Excluded=[bool]$Settings.ExcludedSkus.ContainsKey($upper); ExclusionReason=$(if ($Settings.ExcludedSkus.ContainsKey($upper)) { $Settings.ExcludedSkus[$upper] } else { '' })
      EnabledUnits=$enabled; WarningUnits=(Get-LicensesOptionalProperty $tenantSku 'TenantPrepaidWarning'); SuspendedUnits=(Get-LicensesOptionalProperty $tenantSku 'TenantPrepaidSuspended'); LockedOutUnits=(Get-LicensesOptionalProperty $tenantSku 'TenantPrepaidLockedOut')
      ConsumedUnits=$consumed; AvailableUnits=($enabled - $consumed)
      AssignedUsers=$counter.Users.Count
      DisabledAccountUsers=$counter.Disabled
      ActiveUsersUsageNotMeasured=$(if ($usage -eq 'Not measured') { $counter.Enabled } else { 0 })
      RecommendedCandidates=$counter.Recommended; ReviewCandidates=$counter.Review
      BlockedCandidates=$counter.Blocked; ReferencedCandidates=$counter.Referenced
      CopilotGraceUsers=$(if ($upper -in $copilotParts) { $copilotGrace } else { 0 })
      UsageEvidence=$usage; UsageEvidenceReason=$usageReason
    }
  }
  $excludedRows = @($rows | Where-Object { $Settings.ExcludedSkus.ContainsKey($_.SkuPartNumber.ToUpperInvariant()) }).Count
  if ($excludedRows -ne 0) { throw 'Excluded SKUs must not produce candidates.' }
  return [pscustomobject]@{ Candidates=$rows.ToArray(); Capacity=@($capacity); Sources=$sources.ToArray(); CopilotMeasured=$copilotState.Measured; CopilotReason=$copilotState.Reason }
}

function Publish-LicensesSkuReportCsv {
  param([Parameter(Mandatory)][string]$Folder, [Parameter(Mandatory)][string]$SnapshotId, [Parameter(Mandatory)][string]$TenantKey, [Parameter(Mandatory)][string]$ReceiptRunId, [Parameter(Mandatory)]$Decisions)
  $candidateColumns = @('SnapshotId','TenantKey','ReceiptRunId','CandidateType','Recommendation','Reason','SkuId','SkuPartNumber','SkuDisplayName','UserId','UserPrincipalName','DisplayName','EntraAccountEnabled','AdAccountEnabled','AccountState','AssignmentRoutes','AssignedByGroupNames','AssignmentLastUpdatedDateTime','LastLicensedActivityDate','LastChatActivityDate','ActivityWindowEnd','MailboxGuard','ResourceAccount','DependencyStatus','DependentSkus','CountedIn')
  $capacityColumns = @('SnapshotId','TenantKey','ReceiptRunId','SkuId','SkuPartNumber','SkuDisplayName','ReportProduct','Excluded','ExclusionReason','EnabledUnits','WarningUnits','SuspendedUnits','LockedOutUnits','ConsumedUnits','AvailableUnits','AssignedUsers','DisabledAccountUsers','ActiveUsersUsageNotMeasured','RecommendedCandidates','ReviewCandidates','BlockedCandidates','ReferencedCandidates','CopilotGraceUsers','UsageEvidence','UsageEvidenceReason')
  $identity = [ordered]@{ SnapshotId=$SnapshotId; TenantKey=$TenantKey; ReceiptRunId=$ReceiptRunId }
  $paths = [System.Collections.Generic.List[string]]::new()
  foreach ($spec in @(
      @{ Name='M365_Licenses_ReportSkuCandidates.csv'; Columns=$candidateColumns; Rows=@($Decisions.Candidates) },
      @{ Name='M365_Licenses_ReportSkuCapacity.csv'; Columns=$capacityColumns; Rows=@($Decisions.Capacity) })) {
    $rows = @(foreach ($row in $spec.Rows) { $values = [ordered]@{} + $identity; foreach ($property in $row.PSObject.Properties) { $values[$property.Name] = $property.Value }; [pscustomobject]$values })
    $path = Get-LicensesPublicationPath -Path (Join-Path $Folder $spec.Name)
    $pending = "$path.$SnapshotId.pending"
    try {
      $lines = if ($rows.Count -gt 0) { @($rows | Select-Object -Property $spec.Columns | ConvertTo-Csv -NoTypeInformation) } else { @(($spec.Columns | ForEach-Object { '"{0}"' -f $_ }) -join ',') }
      $bytes = [Text.UTF8Encoding]::new($false).GetBytes(($lines -join "`r`n") + "`r`n")
      $stream = [IO.File]::Open($pending, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
      try { $stream.Write($bytes, 0, $bytes.Length); $stream.Flush($true) } finally { $stream.Dispose() }
      [IO.File]::Move($pending, $path, $true)
      $readBack = @(Import-Csv -LiteralPath $path -ErrorAction Stop)
      if ($readBack.Count -ne $rows.Count -or @($readBack | Where-Object { $_.SnapshotId -cne $SnapshotId -or $_.ReceiptRunId -cne $ReceiptRunId }).Count -gt 0) {
        throw "Published license SKU decision CSV does not match its snapshot: $($spec.Name)"
      }
      $paths.Add($path)
    }
    finally { if (Test-Path -LiteralPath $pending -PathType Leaf) { Remove-Item -LiteralPath $pending -Force -ErrorAction SilentlyContinue } }
  }
  return $paths.ToArray()
}

function Publish-LicensesRunReport {
  param(
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)][string]$TenantKey,
    [Parameter(Mandatory)][string]$CollectedAtUtc,
    [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$TenantRows,
    [switch]$ForceAdCsvAnalysis,
    [string]$DependencyRulesPath,
    [string]$ExclusionsPath
  )
  $result = [pscustomobject]@{ Published=$false; UploadSatisfied=$false; SnapshotId=''; ReceiptRunId=''; Reason='' }
  $snapshot = $null
  $skuDecisionPaths = @()
  try {
    # Licensing files are proven by the active receipt's own publication hashes; the receipt completes after the report.
    $publication = Get-SmartM365CurrentSourcePublication
    if (-not $publication -or $publication.Producer -cne 'SmartM365-Licences-Inventory.ps1' -or
        [IO.Path]::GetFullPath($Folder).TrimEnd([char[]]'\/') -ine $publication.SourceRoot) {
      throw 'No active licensing source receipt for this folder; the report cannot be qualified by the current run.'
    }
    $result.ReceiptRunId = [string]$publication.RunId
    $proof = [pscustomobject]@{ RunId=[string]$publication.RunId; Hashes=$publication.Hashes }
    $summaryRows = @(Get-LicensesFocusedSummaryRows -TenantRows $TenantRows)
    $additionalRows = @(Get-LicensesAdditionalOverviewRows -TenantRows $TenantRows)
    $snapshotTime = [datetimeoffset]::Parse($CollectedAtUtc, [Globalization.CultureInfo]::InvariantCulture)
    $usage = $null
    try {
      $usage = Get-LicensesFocusedUsageRows -CsvFolderPath $Folder -ExpectedTenantKey $TenantKey -LicenseSnapshotUtc $snapshotTime -ForceAdCsvAnalysis:$ForceAdCsvAnalysis -CurrentRunPublication $proof
    }
    catch { WriteLog -Message ("Focused license usage metrics unavailable: {0}" -f $_.Exception.Message) 'WARNING' }
    $assignmentIssues = $null
    try {
      $assignmentIssues = Get-LicensesAssignmentIssues -Folder $Folder -TenantKey $TenantKey -TenantRows $TenantRows -LicenseSnapshotUtc $snapshotTime -CurrentRunPublication $proof
    }
    catch { WriteLog -Message ("License assignment issues unavailable: {0}" -f $_.Exception.Message) 'WARNING' }
    $snapshot = Publish-LicensesReportSnapshot -Folder $Folder -TenantKey $TenantKey -CollectedAtUtc $CollectedAtUtc -SummaryRows $summaryRows -AdditionalRows $additionalRows -Usage $usage -AssignmentIssues $assignmentIssues -ReceiptRun $publication
    foreach ($csvPath in @($snapshot.CsvPaths)) { Register-SmartM365SourceCsv -Path $csvPath }
    $result.SnapshotId = [string]$snapshot.Id
    $result.Published = $true
    WriteLog -Message ("License report snapshot {0} published; its CSV files are optional outputs of the licensing receipt." -f $snapshot.Id) 'INFO'
    # SKU decisions are additive: their failure never withdraws the published report.
    try {
      if (-not $ExclusionsPath) { $ExclusionsPath = Join-Path $PSScriptRoot 'SmartM365-LicenseExclusions.json.txt' }
      $settings = Get-LicensesDecisionSettings -Config $ScriptLocalConfig -ExclusionsPath $ExclusionsPath
      if (-not $DependencyRulesPath) { $DependencyRulesPath = Join-Path $PSScriptRoot 'SmartM365-LicenseDependencies.json.txt' }
      $rules = Read-LicensesDependencyRules -Path $DependencyRulesPath
      $decisions = Get-LicensesSkuDecisions -Folder $Folder -TenantKey $TenantKey -TenantRows $TenantRows -CurrentRunPublication $proof -RecoveryDetails @(if ($usage) { $usage.RecoveryDetails }) -DowngradeDetails @(if ($usage) { $usage.DowngradeDetails }) -Settings $settings -DependencyRules $rules
      $skuDecisionPaths = @(Publish-LicensesSkuReportCsv -Folder $Folder -SnapshotId $result.SnapshotId -TenantKey $TenantKey -ReceiptRunId $result.ReceiptRunId -Decisions $decisions)
      foreach ($csvPath in $skuDecisionPaths) { Register-SmartM365SourceCsv -Path $csvPath }
      if (-not $decisions.CopilotMeasured) { WriteLog -Message ("Copilot usage not measured: {0}. No Copilot candidate is produced." -f $decisions.CopilotReason) 'INFO' }
      WriteLog -Message ("License SKU decisions published with snapshot {0}: {1} candidate row(s), {2} SKU capacity row(s)." -f $result.SnapshotId, @($decisions.Candidates).Count, @($decisions.Capacity).Count) 'INFO'
    }
    catch {
      $skuDecisionPaths = @()
      $note = 'License SKU decisions not published in this run: M365_Licenses_ReportSkuCandidates.csv and M365_Licenses_ReportSkuCapacity.csv in DATA-LAST belong to an earlier run and are not recorded by this receipt. Reason: {0}' -f $_.Exception.Message
      WriteLog -Message ("{0} The license report is not affected." -f $note) 'WARNING'
      try { Add-SmartM365SourceRunNote -Message $note } catch { WriteLog -Message ("License SKU decision note could not be added to the run state: {0}" -f $_.Exception.Message) 'WARNING' }
    }
  }
  catch {
    $result.Reason = $_.Exception.Message
    $note = 'License report not republished in this run: M365_Licenses_ReportSnapshot.json.txt and M365_Licenses_Report*.csv in DATA-LAST belong to an earlier run and are not recorded by this receipt. Reason: {0}' -f $result.Reason
    WriteLog -Message ("{0} The licensing receipt is not affected; the summary email will not be sent." -f $note) 'WARNING'
    try { Add-SmartM365SourceRunNote -Message $note } catch { WriteLog -Message ("License report note could not be added to the run state: {0}" -f $_.Exception.Message) 'WARNING' }
    return $result
  }
  $reportPaths = @(@($snapshot.Path) + @($snapshot.CsvPaths) | ForEach-Object { Join-Path $Folder ([IO.Path]::GetFileName([string]$_)) })
  $skuPaths = @($skuDecisionPaths | ForEach-Object { Join-Path $Folder ([IO.Path]::GetFileName([string]$_)) })
  if ([string]$snapshot.Path -cne $reportPaths[0]) {
    # Staged: these copies reach DATA-LAST with the receipt; upload them after the completion.
    $result | Add-Member -NotePropertyName UploadDeferred -NotePropertyValue $true
    $result | Add-Member -NotePropertyName ReportPaths -NotePropertyValue $reportPaths
    $result | Add-Member -NotePropertyName SkuPaths -NotePropertyValue $skuPaths
    return $result
  }
  return (Invoke-LicensesReportUpload -Result $result -ReportPaths $reportPaths -SkuPaths $skuPaths)
}

function Invoke-LicensesReportUpload {
  param([Parameter(Mandatory)]$Result,[AllowEmptyCollection()][string[]]$ReportPaths=@(),[AllowEmptyCollection()][string[]]$SkuPaths=@())
  $uploadSetting = Get-Variable -Name EnableSharePointUpload -Scope Global -ErrorAction SilentlyContinue
  if (-not ($uploadSetting -and [bool]$uploadSetting.Value)) { $Result.UploadSatisfied = $true; return $Result }
  $collectorPolicy=Get-Variable SmartM365CollectorUploadPolicies -Scope Global -ValueOnly -ErrorAction SilentlyContinue
  if ($collectorPolicy -and -not (Test-SmartM365CollectorUploadEnabled -Category DataLast -Policies $collectorPolicy -RunEnabled $true)) { $Result.UploadSatisfied = $true; return $Result }
  $result = $Result
  try {
    foreach ($path in $ReportPaths) {
      if (-not (Invoke-SmartM365SharePointCsvUpload -LocalFilePath $path)) { throw ("License report file was not uploaded to SharePoint: {0}" -f [IO.Path]::GetFileName($path)) }
    }
    $result.UploadSatisfied = $true
  }
  catch {
    $result.Reason = $_.Exception.Message
    $note = 'License report {0} is recorded by this receipt but was not uploaded to SharePoint. Reason: {1}' -f $result.SnapshotId, $result.Reason
    WriteLog -Message ("{0} The summary email will not be sent." -f $note) 'WARNING'
    try { Add-SmartM365SourceRunNote -Message $note } catch { WriteLog -Message ("License report note could not be added to the run state: {0}" -f $_.Exception.Message) 'WARNING' }
  }
  foreach ($path in $SkuPaths) {
    try { $uploaded = Invoke-SmartM365SharePointCsvUpload -LocalFilePath $path } catch { $uploaded = $false }
    if (-not $uploaded) {
      $note = 'License SKU decision file {0} is recorded by this receipt but was not uploaded to SharePoint.' -f [IO.Path]::GetFileName($path)
      WriteLog -Message $note 'WARNING'
      try { Add-SmartM365SourceRunNote -Message $note } catch { WriteLog -Message ("License SKU decision note could not be added to the run state: {0}" -f $_.Exception.Message) 'WARNING' }
    }
  }
  return $result
}

function ConvertFrom-LicensesJsonElement {
  param([Parameter(Mandatory)][System.Text.Json.JsonElement]$Element)
  # System.Text.Json keeps ISO date strings as strings, unlike ConvertFrom-Json.
  switch ($Element.ValueKind) {
    'Object' {
      $properties = [ordered]@{}
      foreach ($property in $Element.EnumerateObject()) { $properties[$property.Name] = ConvertFrom-LicensesJsonElement -Element $property.Value }
      return [pscustomobject]$properties
    }
    'Array' {
      $items = [System.Collections.Generic.List[object]]::new()
      foreach ($item in $Element.EnumerateArray()) { $items.Add((ConvertFrom-LicensesJsonElement -Element $item)) }
      return ,$items.ToArray()
    }
    'String' { return $Element.GetString() }
    'Number' {
      $integer = 0L
      if ($Element.TryGetInt64([ref]$integer)) { return $integer }
      return $Element.GetDecimal()
    }
    'True' { return $true }
    'False' { return $false }
    default { return $null }
  }
}

function ConvertTo-LicensesCountTable {
  param([AllowNull()]$Value)
  $table = @{}
  if ($null -eq $Value) { return $table }
  foreach ($property in $Value.PSObject.Properties) { $table[$property.Name] = $property.Value }
  return $table
}

function Read-LicensesPublishedReport {
  param(
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)][string]$TenantKey
  )
  $receiptPath = Join-Path -Path $Folder -ChildPath 'SmartInventory_SmartM365-Licences-Inventory.current.json.txt'
  if (-not (Test-Path -LiteralPath $receiptPath -PathType Leaf)) { throw 'Licensing source receipt is missing; the published license report cannot be qualified.' }
  $receiptHash = (Get-FileHash -LiteralPath $receiptPath -Algorithm SHA256).Hash
  $receipt = [IO.File]::ReadAllText($receiptPath) | ConvertFrom-Json -ErrorAction Stop
  if ([string]$receipt.Status -cne 'Completed' -or [string]$receipt.TenantKey -cne $TenantKey -or
      [string]$receipt.Producer -cne 'SmartM365-Licences-Inventory.ps1') {
    throw 'Licensing source receipt is not a completed receipt of this tenant.'
  }
  Assert-SmartM365SourcePublication -ReceiptPath $receiptPath -Proof $receipt
  $snapshotPath = Join-Path -Path $Folder -ChildPath 'M365_Licenses_ReportSnapshot.json.txt'
  if (-not (Test-Path -LiteralPath $snapshotPath -PathType Leaf)) { throw 'Published license report snapshot is missing.' }
  $snapshotBytes = [IO.File]::ReadAllBytes($snapshotPath)
  $json = [System.Text.Json.JsonDocument]::Parse([System.ReadOnlyMemory[byte]]::new($snapshotBytes))
  try { $document = ConvertFrom-LicensesJsonElement -Element $json.RootElement }
  finally { $json.Dispose() }
  if ($document.SchemaVersion -ne 2 -or [string]$document.TenantKey -cne $TenantKey -or [string]$document.SnapshotId -notmatch '^[a-f0-9]{32}$' -or
      @($document.Products).Count -ne 4 -or @($document.OtherProducts).Count -ne 3 -or -not $document.PSObject.Properties['Rendering']) {
    throw 'Published license report snapshot identity or structure is not supported.'
  }
  if ($document.PSObject.Properties['ReceiptRun'] -and [string]$document.ReceiptRun.RunId -cne [string]$receipt.RunId) {
    throw 'Published license report snapshot belongs to another licensing receipt run.'
  }
  $hasAdScope = [bool]($document.PSObject.Properties['AdScope'] -and $null -ne $document.AdScope)
  $reportFiles = @('M365_Licenses_ReportSummary.csv','M365_Licenses_ReportCandidates.csv','M365_Licenses_ReportAssignmentIssues.csv','M365_Licenses_ReportGaps.csv','M365_Licenses_ReportSources.csv')
  # Snapshots published before the AD domain views have no AdScope and no scope CSV files.
  if ($hasAdScope) { $reportFiles += @('M365_Licenses_ReportByDomain.csv','M365_Licenses_ReportByCountry.csv') }
  foreach ($name in $reportFiles) {
    $records = @($receipt.Files | Where-Object { [string]$_.File -ceq $name })
    if ($records.Count -ne 1) { throw "License report CSV is not recorded by the current licensing receipt: $name" }
    $path = Join-Path -Path $Folder -ChildPath $name
    if (-not (Test-Path -LiteralPath $path -PathType Leaf) -or (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -cne [string]$records[0].SHA256) {
      throw "License report CSV differs from the current licensing receipt: $name"
    }
    foreach ($row in (Import-Csv -LiteralPath $path -ErrorAction Stop)) {
      if ([string]$row.TenantKey -cne $TenantKey -or [string]$row.SnapshotId -cne [string]$document.SnapshotId) { throw "License report CSV belongs to another snapshot: $name" }
    }
  }
  if ((Get-FileHash -LiteralPath $receiptPath -Algorithm SHA256).Hash -cne $receiptHash -or
      [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($snapshotBytes)) -cne (Get-FileHash -LiteralPath $snapshotPath -Algorithm SHA256).Hash) {
    throw 'Published license report changed while it was being read.'
  }

  $rendering = $document.Rendering
  $summaryRows = @(foreach ($product in @($document.Products)) {
    [pscustomobject]@{ Product=[string]$product.Product; Enabled=[long]$product.Enabled; Consumed=[long]$product.Consumed; Subscribed=[bool]$product.Subscribed }
  })
  $additionalRows = @(foreach ($product in @($document.OtherProducts)) {
    [pscustomobject]@{ Product=[string]$product.Product; Enabled=[long]$product.Enabled; Consumed=[long]$product.Consumed; Subscribed=[bool]$product.Subscribed }
  })
  $usage = $null
  if ($rendering.UsageAvailable) {
    $mailboxGap = $null
    if ($null -ne $document.MailboxGap) {
      $userMailboxes = $document.MailboxGap.UserMailboxes
      $userMailboxes | Add-Member -NotePropertyName EntraStateReason -NotePropertyValue ([string]$rendering.EntraStateReason) -Force
      $mailboxGap = [pscustomobject]@{ UserMailboxes=$userMailboxes; NoUserMailbox=$document.MailboxGap.NoUserMailbox }
    }
    $usage = [pscustomobject]@{
      Rows = @(foreach ($product in @($document.Products)) {
        [pscustomobject]@{ Product=[string]$product.Product; Counts=(ConvertTo-LicensesCountTable $product.Counts); Available=[bool]$product.UsageAvailable }
      })
      RecoveryDetails = @($document.RecoveryCandidates)
      DowngradeReview = $document.E3ToF3Review
      DowngradeDetails = @($document.DowngradeCandidates)
      Sources = @($rendering.UsageSources)
      SharedSourceReady = [bool]$rendering.SharedSourceReady
      IntuneSourceReady = [bool]$rendering.IntuneSourceReady
      AdSourceForced = [bool]$rendering.AdSourceForced
      MailboxGap = $mailboxGap
      AdGapActivity = $document.AdGapActivity
      SharedConversion = if ($document.PSObject.Properties['SharedConversion']) { $document.SharedConversion } else { $null }
    }
  }
  $issues = $document.AssignmentIssues
  $assignmentIssues = $null
  # 'assignment issues not analyzed' marks an absent analysis in the snapshot, not an unavailable source.
  if ($issues.Available -or [string]$issues.Reason -cne 'assignment issues not analyzed') {
    $counts = @{}
    if ($issues.Available) { foreach ($property in $issues.Counts.PSObject.Properties) { $counts[$property.Name] = ConvertTo-LicensesCountTable $property.Value } }
    $assignmentIssues = [pscustomobject]@{ Available=[bool]$issues.Available; Reason=[string]$issues.Reason; Counts=$counts; Rows=@($issues.Rows) }
  }
  # AD domain and country of the users listed in this report, for the workbook columns.
  $userScopes = $null
  if ($hasAdScope -and $document.AdScope.Available) {
    $userScopes = @{}
    foreach ($user in @($document.AdScope.Users)) { $userScopes[([string]$user.UserId).ToLowerInvariant()] = $user }
  }
  return [pscustomobject]@{
    SnapshotId = [string]$document.SnapshotId
    CollectedAtUtc = [string]$document.LicenseCollectedAtUtc
    TenantFileCollectedAtUtc = [string]$document.TenantFileCollectedAtUtc
    ExchangePlan2StandaloneStock = if ($document.PSObject.Properties['ExchangePlan2StandaloneStock']) { $document.ExchangePlan2StandaloneStock } else { $null }
    ExchangePlan2EquivalentStock = if ($document.PSObject.Properties['ExchangePlan2EquivalentStock']) { $document.ExchangePlan2EquivalentStock } else { $null }
    SharedMailboxMigrationEvidence = if ($document.PSObject.Properties['SharedMailboxMigrationEvidence']) { $document.SharedMailboxMigrationEvidence } else { $null }
    HasSharedPlan2Evidence = [bool]($document.PSObject.Properties['ExchangePlan2StandaloneStock'] -and @($document.Products | Where-Object { $_.Counts -and $_.Counts.PSObject.Properties['SharedE3Plan2Review'] }).Count -gt 0)
    SummaryRows = $summaryRows
    AdditionalRows = $additionalRows
    Usage = $usage
    AssignmentIssues = $assignmentIssues
    AdScope = if ($hasAdScope) { $document.AdScope } else { $null }
    ScopeDomain = ''
    UserScopes = $userScopes
  }
}

function Get-LicensesDomainPublishedReport {
  param([Parameter(Mandatory)]$Report, [Parameter(Mandatory)][string]$Domain)
  # Same shape as the tenant report, restricted to one AD domain; units stay tenant-wide subscription values.
  $key = $Domain.Trim().ToLowerInvariant()
  $scope = $Report.AdScope
  $result = [pscustomobject]@{ Available=$false; Reason=''; Report=$null }
  if (-not $scope) { $result.Reason = 'the published license report predates the AD domain views'; return $result }
  if (-not $scope.Available) { $result.Reason = "AD domain views are not available in this report: $([string]$scope.Reason)"; return $result }
  $domainScope = @($scope.Domains | Where-Object { ([string]$_.Domain) -ceq $key })
  if ($domainScope.Count -ne 1) { $result.Reason = "no licensed or mailbox user of AD domain $key was attributed in this report"; return $result }
  $domainScope = $domainScope[0]
  $inDomain = @{}
  foreach ($user in @($scope.Users)) { if ([string]$user.Status -ceq 'Matched' -and ([string]$user.Domain) -ceq $key) { $inDomain[[string]$user.UserId] = $true } }
  $isInDomain = { param($Item) $inDomain.ContainsKey(([string]$Item.UserId).Trim().ToLowerInvariant()) }
  $usage = $null
  if ($Report.Usage) {
    $mailboxGap = $null
    if ($null -ne $domainScope.MailboxGap) {
      $userMailboxes = $domainScope.MailboxGap.UserMailboxes
      $tenantReason = if ($Report.Usage.MailboxGap -and $Report.Usage.MailboxGap.UserMailboxes) { [string]$Report.Usage.MailboxGap.UserMailboxes.EntraStateReason } else { '' }
      $userMailboxes | Add-Member -NotePropertyName EntraStateReason -NotePropertyValue $tenantReason -Force
      $mailboxGap = [pscustomobject]@{ UserMailboxes=$userMailboxes; NoUserMailbox=$domainScope.MailboxGap.NoUserMailbox }
    }
    $usage = [pscustomobject]@{
      Rows = @(foreach ($product in @($domainScope.Products)) {
        [pscustomobject]@{ Product=[string]$product.Product; Counts=(ConvertTo-LicensesCountTable $product.Counts); Available=[bool]$product.UsageAvailable }
      })
      RecoveryDetails = @($Report.Usage.RecoveryDetails | Where-Object { & $isInDomain $_ })
      DowngradeReview = $domainScope.E3ToF3Review
      DowngradeDetails = @($Report.Usage.DowngradeDetails | Where-Object { & $isInDomain $_ })
      Sources = $Report.Usage.Sources
      SharedSourceReady = $Report.Usage.SharedSourceReady
      IntuneSourceReady = $Report.Usage.IntuneSourceReady
      AdSourceForced = $Report.Usage.AdSourceForced
      MailboxGap = $mailboxGap
      AdGapActivity = $domainScope.AdGapActivity
      # Tenant-wide evidence restricted to the AD domain of each mailbox owner (SWI AD join); Not candidate stays tenant-only.
      SharedConversion = if ($Report.Usage.PSObject.Properties['SharedConversion'] -and $Report.Usage.SharedConversion) {
        $tenantConversion = $Report.Usage.SharedConversion
        [pscustomobject]@{ Available=[bool]$tenantConversion.Available; Reason=[string]$tenantConversion.Reason; BatchId=[string]$tenantConversion.BatchId
          BatchCreatedUtc=[string]$tenantConversion.BatchCreatedUtc; ReferenceUtc=[string]$tenantConversion.ReferenceUtc; NotCandidate=$null
          Rows=@($tenantConversion.Rows | Where-Object { ([string]$_.Domain) -ceq $key }) }
      } else { $null }
    }
  }
  $assignmentIssues = $null
  if ($Report.AssignmentIssues) {
    $counts = @{}
    if ($Report.AssignmentIssues.Available -and $domainScope.AssignmentCounts) {
      foreach ($property in $domainScope.AssignmentCounts.PSObject.Properties) { $counts[$property.Name] = ConvertTo-LicensesCountTable $property.Value }
    }
    $assignmentIssues = [pscustomobject]@{
      Available = [bool]($Report.AssignmentIssues.Available -and $domainScope.AssignmentCounts)
      Reason = [string]$Report.AssignmentIssues.Reason
      Counts = $counts
      Rows = @($Report.AssignmentIssues.Rows | Where-Object { & $isInDomain $_ })
    }
  }
  $result.Report = [pscustomobject]@{
    SnapshotId = $Report.SnapshotId
    CollectedAtUtc = $Report.CollectedAtUtc
    TenantFileCollectedAtUtc = if ($Report.PSObject.Properties['TenantFileCollectedAtUtc']) { $Report.TenantFileCollectedAtUtc } else { '' }
    ExchangePlan2StandaloneStock = if ($Report.PSObject.Properties['ExchangePlan2StandaloneStock']) { $Report.ExchangePlan2StandaloneStock } else { $null }
    ExchangePlan2EquivalentStock = if ($Report.PSObject.Properties['ExchangePlan2EquivalentStock']) { $Report.ExchangePlan2EquivalentStock } else { $null }
    SummaryRows = $Report.SummaryRows
    AdditionalRows = $Report.AdditionalRows
    Usage = $usage
    AssignmentIssues = $assignmentIssues
    AdScope = $null
    ScopeDomain = $key
    ScopeProvisional = [bool]$scope.Provisional
    UserScopes = if ($Report.PSObject.Properties['UserScopes']) { $Report.UserScopes } else { $null }
  }
  $result.Available = $true
  return $result
}

function New-LicensesScopeTablesHtml {
  param(
    [AllowNull()]$AdScope,
    [Parameter(Mandatory)][string]$TableStyle,
    [Parameter(Mandatory)][string]$HeadStyle,
    [int]$MaxCountryRows = 20,
    [int]$AllCountriesUpTo = 25
  )
  # Tenant mail only: distinct users with an assigned license by AD domain and by AD country.
  if ($null -eq $AdScope) { return '' }
  $heading = '<h2 style="margin:22px 0 8px;font-size:16px;line-height:22px;color:#0f172a;">Licenses by AD domain and country</h2>'
  if (-not $AdScope.Available) {
    return $heading + ('<p style="margin:0 0 18px;font-size:11px;line-height:16px;color:#9a3412;">N/D: {0}</p>' -f [System.Net.WebUtility]::HtmlEncode([string]$AdScope.Reason))
  }
  $cell = 'padding:8px;border-bottom:1px solid #e2e8f0;font-size:12px;line-height:17px;color:#334155;vertical-align:top;'
  $lead = $cell + 'color:#0f172a;font-weight:700;'
  $muted = $cell + 'color:#64748b;font-style:italic;'
  $totalStyle = 'padding:8px;border-top:2px solid #cbd5e1;font-size:12px;line-height:17px;color:#0f172a;font-weight:700;'
  $metrics = @('F1','F3','E3','E5','Copilot','LicensedUsers','RecoveryCandidates')
  $renderRow = {
    param($Row, [string]$LeadStyle, [string]$ValueStyle)
    $values = foreach ($metric in $metrics) { '<td style="{0}">{1}</td>' -f $ValueStyle, [long]$Row.$metric }
    '<tr><td style="{0}">{1}</td>{2}</tr>' -f $LeadStyle, [System.Net.WebUtility]::HtmlEncode([string]$Row.Scope), ($values -join '')
  }
  $renderTable = {
    param([object[]]$Rows, [string]$ScopeHeader, [int]$MaxAttributed)
    $attributed = @($Rows | Where-Object { [string]$_.ScopeKind -ceq 'Attributed' })
    $shown = $attributed
    $html = [System.Collections.Generic.List[string]]::new()
    if ($MaxAttributed -gt 0 -and $attributed.Count -gt $AllCountriesUpTo) {
      $shown = @($attributed | Select-Object -First $MaxAttributed)
      $rest = @($attributed | Select-Object -Skip $MaxAttributed)
      $other = [ordered]@{ Scope=('Other countries ({0})' -f $rest.Count) }
      foreach ($metric in $metrics) { $sum = 0L; foreach ($item in $rest) { $sum += [long]$item.$metric }; $other[$metric] = $sum }
    }
    else { $other = $null }
    foreach ($row in $shown) { $html.Add((& $renderRow $row $lead $cell)) }
    if ($other) { $html.Add((& $renderRow ([pscustomobject]$other) $muted $muted)) }
    foreach ($row in @($Rows | Where-Object { [string]$_.ScopeKind -cne 'Attributed' })) { $html.Add((& $renderRow $row $muted $muted)) }
    $total = [ordered]@{ Scope='Total' }
    foreach ($metric in $metrics) { $sum = 0L; foreach ($item in $Rows) { $sum += [long]$item.$metric }; $total[$metric] = $sum }
    $html.Add((& $renderRow ([pscustomobject]$total) $totalStyle $totalStyle))
    $headers = foreach ($name in @($ScopeHeader,'F1','F3','E3','E5','Copilot','Licensed users','Recovery candidates')) { '<th style="{0}">{1}</th>' -f $HeadStyle, $name }
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="{0}"><thead><tr>{1}</tr></thead><tbody>{2}</tbody></table>' -f $TableStyle, ($headers -join ''), ($html -join "`n")
  }
  $subheading = '<h3 style="margin:12px 0 7px;font-size:14px;line-height:20px;color:#0f172a;">{0}</h3>'
  $provisional = if ($AdScope.Provisional) { ' The AD source is provisional: confirm AD inventory completeness before using these splits.' } else { '' }
  return ($heading +
    ($subheading -f 'Licenses by AD domain') + (& $renderTable @($AdScope.ByDomain) 'AD domain' 0) +
    ($subheading -f 'Licenses by country') + (& $renderTable @($AdScope.ByCountry) 'Country (AD)' $MaxCountryRows) +
    ('<p style="margin:7px 0 20px;font-size:11px;line-height:16px;color:#64748b;">Distinct users with an assigned license, attributed to their AD account by ImmutableId, then by unique UPN; country comes from that AD account. A user with several suites counts once in Licensed users; recovery candidates count distinct users. Subscription units are tenant-wide and are not split. Italic rows are users without a unique AD account or without an AD country.{0}</p>' -f $provisional))
}

function New-LicensesSummaryMailContent {
  param(
    [Parameter(Mandatory)]$PublishedReport,
    [switch]$Manual
  )
  # Renders the tenant report or one AD domain view of it (Get-LicensesDomainPublishedReport); it never recomputes.
  $publishedReport = $PublishedReport
  $summaryRows = @($publishedReport.SummaryRows)
  $additionalRows = @($publishedReport.AdditionalRows)
  $usage = $publishedReport.Usage
  $assignmentIssues = $publishedReport.AssignmentIssues
  $CollectedAtUtc = $publishedReport.CollectedAtUtc
  $reportSnapshot = [pscustomobject]@{ Id=$publishedReport.SnapshotId }
  $usageByProduct = @{}
  if ($usage) { foreach ($usageRow in $usage.Rows) { $usageByProduct[$usageRow.Product] = $usageRow } }
  $recoveryByProduct = @{}
  foreach ($name in @('Microsoft 365 E5','Microsoft 365 E3')) {
    $metric = if ($usageByProduct.ContainsKey($name)) { $usageByProduct[$name] } else { $null }
    $counts = if ($metric) { $metric.Counts } else { $null }
    $recoveryByProduct[$name] = Format-LicensesMetric -Counts $counts -ValueName 'RecoveryCandidates' -UnknownName 'RecoveryUnknown' -Available ($metric -and $metric.Available)
  }
  $topRecoveryE5 = $recoveryByProduct['Microsoft 365 E5']
  $topRecoveryE3 = $recoveryByProduct['Microsoft 365 E3']
  $f3F1Counts = @{ Assigned=0; RecoveryCandidates=0; RecoveryUnknown=0 }
  $f3F1Available = $true
  foreach ($name in @('Microsoft 365 F3','Microsoft 365 F1')) {
    if (-not $usageByProduct.ContainsKey($name) -or -not $usageByProduct[$name].Available) { $f3F1Available = $false; continue }
    foreach ($key in @('Assigned','RecoveryCandidates','RecoveryUnknown')) { $f3F1Counts[$key] += [long]$usageByProduct[$name].Counts[$key] }
  }
  $topRecoveryF3F1 = Format-LicensesMetric -Counts $f3F1Counts -ValueName 'RecoveryCandidates' -UnknownName 'RecoveryUnknown' -Available $f3F1Available
  $licenseAlerts = Get-LicensesAlertSummary -AssignmentIssues $assignmentIssues
  $suiteColors = @('#0f766e','#2563eb','#6d28d9','#475569')
  $suiteCards = for ($index=0; $index -lt $summaryRows.Count; $index++) {
    New-LicensesOverviewCardHtml -Row $summaryRows[$index] -Width 25 -Accent $suiteColors[$index]
  }
  $otherColors = @('#d97706','#7c3aed','#0284c7')
  $otherCards = for ($index=0; $index -lt $additionalRows.Count; $index++) {
    $width = if ($index -eq 2) { 34 } else { 33 }
    New-LicensesOverviewCardHtml -Row $additionalRows[$index] -Width $width -Accent $otherColors[$index]
  }
  $percentCulture = [Globalization.CultureInfo]::InvariantCulture
  $capacityRows = @()
  $assignmentRows = @()
  $recoveryRows = @()
  $activityRows = @()
  foreach ($row in $summaryRows) {
    $status = if ($row.Subscribed) { 'Subscribed' } else { 'Not subscribed' }
    $metrics = if ($usageByProduct.ContainsKey($row.Product)) { $usageByProduct[$row.Product] } else { $null }
    $counts = if ($metrics) { $metrics.Counts } else { $null }
    $assigned = if ($metrics -and $metrics.Available) { [string]$counts.Assigned } else { 'N/D' }
    $multiple = Format-LicensesMetric -Counts $counts -ValueName 'Multiple' -UnknownName 'MultipleUnknown' -Available ($metrics -and $metrics.Available)
    $multipleAll = Format-LicensesMetric -Counts $counts -ValueName 'MultipleAll' -UnknownName 'MultipleAllUnknown' -Available ($metrics -and $metrics.Available)
    $disabled = Format-LicensesMetric -Counts $counts -ValueName 'Disabled' -UnknownName 'DisabledUnknown' -Available ($metrics -and $metrics.Available)
    $adEntra = Format-LicensesMetric -Counts $counts -ValueName 'AdEntraInactive' -UnknownName 'AdEntraUnknown' -Available ($metrics -and $metrics.Available)
    $mailbox = Format-LicensesMetric -Counts $counts -ValueName 'MailboxInactive' -UnknownName 'MailboxUnknown' -Available ($metrics -and $metrics.Available)
    $m365 = Format-LicensesMetric -Counts $counts -ValueName 'M365Inactive' -UnknownName 'M365Unknown' -Available ($metrics -and $metrics.Available)
    $apps = if ($row.Product -in @('Microsoft 365 E3','Microsoft 365 E5')) {
      Format-LicensesMetric -Counts $counts -ValueName 'LocalAppsInactive' -UnknownName 'LocalAppsUnknown' -Available ($metrics -and $metrics.Available)
    } else { 'N/A' }
    $recovery = Format-LicensesMetric -Counts $counts -ValueName 'RecoveryCandidates' -UnknownName 'RecoveryUnknown' -Available ($metrics -and $metrics.Available)
    $recoveryPrimaryPc = Format-LicensesMetric -Counts $counts -ValueName 'RecoveryPrimaryPc' -UnknownName 'RecoveryPrimaryPcUnknown' -Available ($usage -and $usage.IntuneSourceReady -and $metrics -and $metrics.Available)
    $availableUnits = [long]$row.Enabled - [long]$row.Consumed
    $usedPercent = if ([long]$row.Enabled -gt 0) { (([decimal]$row.Consumed * 100 / [decimal]$row.Enabled).ToString('0.#', $percentCulture) + '%') } else { 'N/A' }
    $freePercent = if ([long]$row.Enabled -gt 0) { (([decimal]$availableUnits * 100 / [decimal]$row.Enabled).ToString('0.#', $percentCulture) + '%') } else { 'N/A' }
    $consumedCapacity = '{0} ({1})' -f $row.Consumed, $usedPercent
    $availableCapacity = '{0} ({1})' -f $availableUnits, $freePercent
    $license = [System.Net.WebUtility]::HtmlEncode($row.Product.Replace('Microsoft 365 ',''))
    $cell = 'padding:10px 8px;border-bottom:1px solid #e2e8f0;font-size:12px;line-height:17px;color:#334155;vertical-align:top;'
    $lead = 'padding:10px 8px;border-bottom:1px solid #e2e8f0;font-size:12px;line-height:17px;color:#0f172a;font-weight:700;vertical-align:top;'
    $capacityRows += '<tr><td style="{0}">{1}</td><td style="{2}">{3}</td><td style="{2}">{4}</td><td style="{2}">{5}</td><td style="{2}">{6}</td><td style="{2}">{7}</td></tr>' -f $lead,$license,$cell,$row.Enabled,$consumedCapacity,$availableCapacity,$assigned,$status
    $capacityWait = if ($assignmentIssues -and $assignmentIssues.Available) { [string]$assignmentIssues.Counts[$row.Product].CapacityWait } else { 'N/D' }
    $otherErrors = if ($assignmentIssues -and $assignmentIssues.Available) { [string]$assignmentIssues.Counts[$row.Product].OtherErrors } else { 'N/D' }
    $assignmentRows += '<tr><td style="{0}">{1}</td><td style="{2}">{3}</td><td style="{2}">{4}</td></tr>' -f $lead,$license,$cell,$capacityWait,$otherErrors
    $recoveryRows += '<tr><td style="{0}">{1}</td><td style="{2}font-weight:700;color:#0f766e;">{3}</td><td style="{2}">{4}</td><td style="{2}">{5}</td><td style="{2}">{6}</td><td style="{2}">{7}</td></tr>' -f $lead,$license,$cell,$recovery,$disabled,$m365,$recoveryPrimaryPc,$multiple
    $activityRows += '<tr><td style="{0}">{1}</td><td style="{2}">{3}</td><td style="{2}">{4}</td><td style="{2}">{5}</td><td style="{2}">{6}</td></tr>' -f $lead,$license,$cell,$adEntra,$mailbox,$apps,$multipleAll
  }
  $sharedRows = foreach ($row in $summaryRows) {
    $metrics = if ($usageByProduct.ContainsKey($row.Product)) { $usageByProduct[$row.Product] } else { $null }
    $sharedReady = ($usage -and $usage.SharedSourceReady -and $metrics -and $metrics.Available)
    $licensed = if ($sharedReady) { [string]$metrics.Counts.SharedLicensed } else { 'N/D' }
    $under50 = if ($sharedReady) { [string]$metrics.Counts.SharedUnder50 } else { 'N/D' }
    $eligible = if ($sharedReady) { [string]$metrics.Counts.SharedEligible } else { 'N/D' }
    $unknown = if ($sharedReady) { [string]$metrics.Counts.SharedUnknown } else { 'N/D' }
    '<tr><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;font-weight:700;">{0}</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">{1}</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">{2}</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;font-weight:700;color:#0f766e;">{3}</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">{4}</td></tr>' -f `
       [System.Net.WebUtility]::HtmlEncode($row.Product.Replace('Microsoft 365 ','')), $licensed, $under50, $eligible, $unknown
  }
  $sharedE3 = if ($usageByProduct.ContainsKey('Microsoft 365 E3')) { $usageByProduct['Microsoft 365 E3'] } else { $null }
  $sharedE3Plan2Review = if ($usage -and $usage.SharedSourceReady -and $sharedE3 -and $sharedE3.Available -and
      $sharedE3.Counts.ContainsKey('SharedE3Plan2Review') -and $null -ne $sharedE3.Counts['SharedE3Plan2Review']) {
    [string]$sharedE3.Counts['SharedE3Plan2Review']
  } else { 'N/D' }
  $plan2Stock = if ($publishedReport.PSObject.Properties['ExchangePlan2StandaloneStock']) { $publishedReport.ExchangePlan2StandaloneStock } else { $null }
  $plan2Available = if ($plan2Stock -and $null -ne $plan2Stock.Available) { [string]$plan2Stock.Available } else { 'N/D' }
  $plan2Enabled = if ($plan2Stock -and $null -ne $plan2Stock.Enabled) { [string]$plan2Stock.Enabled } else { 'N/D' }
  $plan2Consumed = if ($plan2Stock -and $null -ne $plan2Stock.Consumed) { [string]$plan2Stock.Consumed } else { 'N/D' }
  $plan2Date = if ($plan2Stock) { [System.Net.WebUtility]::HtmlEncode([string]$plan2Stock.CollectedAtUtc) } elseif ($publishedReport.PSObject.Properties['TenantFileCollectedAtUtc'] -and $publishedReport.TenantFileCollectedAtUtc) { [System.Net.WebUtility]::HtmlEncode([string]$publishedReport.TenantFileCollectedAtUtc) } else { 'N/D' }
  $equivalentStock=if($publishedReport.PSObject.Properties['ExchangePlan2EquivalentStock']){$publishedReport.ExchangePlan2EquivalentStock}else{$null}
  $equivalentText=if($null -eq $equivalentStock){'N/D - service plan catalog not qualified'}else{
    $parts=@(foreach($sku in @($equivalentStock.Rows)) { '{0}: {1} available ({2} enabled, {3} consumed)' -f [System.Net.WebUtility]::HtmlEncode([string]$sku.SkuPartNumber),[long]$sku.Available,[long]$sku.Enabled,[long]$sku.Consumed })
    $label=if($parts.Count){$parts -join '; '}else{'No qualified equivalent SKU observed'}
    if([long]$equivalentStock.UnknownSkuCount -gt 0){$label += ' | ' + [long]$equivalentStock.UnknownSkuCount + ' SKU(s) require qualification'}
    $label
  }
  $migration=if($publishedReport.PSObject.Properties['SharedMailboxMigrationEvidence']){$publishedReport.SharedMailboxMigrationEvidence}else{$null}
  $migrationText=if($null -eq $migration){'N/D - no qualified prepared migration batch'}else{
    $c=$migration.Counts
    'Known minimum: {0} required; {1} assigned coverage; {2} to complete; {3} coverage review. Excluded/retained: {4}; identity or register review: {5}; size review: {6}. Under 50 GB: {7}, including {8} E3 and {9} F3 assignments for review. E3 to Plan 2 review: {10}. Prepared batch {11}, created {12}; exception snapshot {13}.' -f `
      [long]$c.Required,[long]$c.AssignedCoverage,[long]$c.ToComplete,[long]$c.CoverageReview,[long]$c.Excluded,[long]$c.IdentityOrRegisterReview,[long]$c.SizeReview,[long]$c.Under50,[long]$c.E3Under50Review,[long]$c.F3Under50Review,[long]$c.E3ToPlan2Review,[System.Net.WebUtility]::HtmlEncode([string]$migration.BatchId),[System.Net.WebUtility]::HtmlEncode([string]$migration.BatchCreatedUtc),[System.Net.WebUtility]::HtmlEncode([string]$migration.ExceptionSnapshotDate)
  }
  $gap05 = if ($usage -and $usage.MailboxGap) { $usage.MailboxGap.UserMailboxes } else { $null }
  $gap06 = if ($usage -and $usage.MailboxGap) { $usage.MailboxGap.NoUserMailbox } else { $null }
  $gap05Total = if ($gap05 -and $gap05.Available) { [string]$gap05.Total } else { 'N/D' }
  $gap05Universe = if ($gap05 -and $gap05.Available) { [string]$gap05.Universe } else { 'N/D' }
  $gap05Percent = if ($gap05 -and $gap05.Available -and $gap05.Universe -gt 0) { (([decimal]$gap05.Total * 100 / [decimal]$gap05.Universe).ToString('0.#', $percentCulture) + '%') } elseif ($gap05 -and $gap05.Available) { 'N/A' } else { 'N/D' }
  $gap05Other = if ($gap05 -and $gap05.Available) { [string]$gap05.OtherSkus } else { 'N/D' }
  $gap05None = if ($gap05 -and $gap05.Available) { [string]$gap05.NoSkus } else { 'N/D' }
  $gap05Unknown = if ($gap05 -and $gap05.Available) { [string]$gap05.Unknown } else { 'N/D' }
  $gap05EntraReady = ($gap05 -and $gap05.Available -and $gap05.EntraStateAvailable)
  $gap05EntraEnabled = if ($gap05EntraReady) { [string]$gap05.EntraEnabled } else { 'N/D' }
  $gap05EntraDisabled = if ($gap05EntraReady) { [string]$gap05.EntraDisabled } else { 'N/D' }
  $gap05EntraUnknown = if ($gap05EntraReady) { [string]$gap05.EntraStateUnknown } else { 'N/D' }
  $gap06Total = if ($gap06 -and $gap06.Available) { [string]$gap06.Total } else { 'N/D' }
  $gap06Universe = if ($gap06 -and $gap06.Available) { [string]$gap06.Universe } else { 'N/D' }
  $gap06Percent = if ($gap06 -and $gap06.Available -and $gap06.Universe -gt 0) { (([decimal]$gap06.Total * 100 / [decimal]$gap06.Universe).ToString('0.#', $percentCulture) + '%') } elseif ($gap06 -and $gap06.Available) { 'N/A' } else { 'N/D' }
  $gap06Other = if ($gap06 -and $gap06.Available) { [string]$gap06.OtherSkus } else { 'N/D' }
  $gap06None = if ($gap06 -and $gap06.Available) { [string]$gap06.NoSkus } else { 'N/D' }
  $gap06Guests = if ($gap06 -and $gap06.Available) { [string]$gap06.Guests } else { 'N/D' }
  $gap06MemberEnabled = if ($gap06 -and $gap06.Available) { [string]$gap06.MemberEnabled } else { 'N/D' }
  $gap06MemberDisabled = if ($gap06 -and $gap06.Available) { [string]$gap06.MemberDisabled } else { 'N/D' }
  $gap06Unknown = if ($gap06 -and $gap06.Available) { [string]$gap06.Unknown } else { 'N/D' }
  $adGap = if ($usage) { $usage.AdGapActivity } else { $null }
  $adGapReady = ($adGap -and $adGap.Available)
  $adGapMembers = if ($adGapReady) { [string]$adGap.Members } else { 'N/D' }
  $adGapObserved = if ($adGapReady) { [string]$adGap.AdObserved } else { 'N/D' }
  $adGapNoMatch = if ($adGapReady -and $null -ne $adGap.NoObservedMatch) { [string]$adGap.NoObservedMatch } else { 'N/D' }
  $adGapAmbiguous = if ($adGapReady) { [string]$adGap.Ambiguous } else { 'N/D' }
  $adGapRecent = if ($adGapReady) { [string]$adGap.AdEnabledRecent } else { 'N/D' }
  $adGapInactive = if ($adGapReady) { [string]$adGap.AdEnabledInactive } else { 'N/D' }
  $adGapNoDate = if ($adGapReady) { [string]$adGap.AdEnabledNoDate } else { 'N/D' }
  $adGapDisabled = if ($adGapReady) { [string]$adGap.AdDisabled } else { 'N/D' }
  $adGapStateUnknown = if ($adGapReady) { [string]$adGap.AdEnabledUnknown } else { 'N/D' }
  $adGapStatus = if ($adGapReady -and $adGap.Provisional) { 'Provisional AD source' } elseif ($adGapReady) { 'Qualified AD source' } else { 'AD source N/D' }
  $conversion = if ($usage -and $usage.PSObject.Properties['SharedConversion']) { $usage.SharedConversion } else { $null }
  $conversionCell = 'padding:10px 8px;border-bottom:1px solid #e2e8f0;font-size:12px;line-height:17px;color:#334155;vertical-align:top;'
  $conversionHead = 'padding:9px 8px;background:#eaf1f8;border-bottom:2px solid #cbd5e1;text-align:left;font-size:11px;line-height:15px;color:#334155;vertical-align:bottom;'
  $conversionHtml = if (-not $conversion) {
    '<p style="margin:0 0 8px;font-size:12px;line-height:18px;color:#9a3412;">N/D - this report has no shared conversion evidence.</p>'
  } elseif (-not $conversion.Available) {
    '<p style="margin:0 0 8px;font-size:12px;line-height:18px;color:#9a3412;">N/D - {0}</p>' -f [System.Net.WebUtility]::HtmlEncode([string]$conversion.Reason)
  } else {
    $cc = Get-LicensesSharedConversionCounts -Rows @($conversion.Rows)
    $suiteRows = foreach ($suite in @('F1','F3','E3','E5')) {
      '<tr><td style="{0}font-weight:700;">{1}</td><td style="{0}font-weight:700;color:#0f766e;">{2}</td><td style="{0}">{3}</td></tr>' -f $conversionCell, $suite, [long]$cc.StrongSuites[$suite], [long]$cc.ReviewSuites[$suite]
    }
    $suiteRows += '<tr><td style="{0}font-weight:700;">Other SKUs only</td><td style="{0}">{1}</td><td style="{0}">{2}</td></tr>' -f $conversionCell, [long]$cc.StrongOtherSkusOnly, ([long]$cc.ReviewLicensed - [long]$cc.ReviewTargetSuite)
    $reasonText = if (@($cc.ReviewReasons).Count) { (@($cc.ReviewReasons | ForEach-Object { '{0} ({1})' -f [System.Net.WebUtility]::HtmlEncode([string]$_.Reason), [long]$_.Count })) -join '; ' } else { 'none' }
    $notCandidateText = if ($null -ne $conversion.NotCandidate) { ' Not candidate: {0}.' -f [long]$conversion.NotCandidate } else { '' }
    $kpi = { param($Value, $Label, $Accent, $Ink) '<td width="25%" style="width:25%;padding:6px;vertical-align:top;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;border-left:4px solid {2};"><tr><td style="padding:12px 10px;"><div style="font-size:22px;line-height:27px;font-weight:700;color:{3};">{0}</div><div style="font-size:12px;line-height:17px;color:#334155;">{1}</div></td></tr></table></td>' -f $Value, $Label, $Accent, $Ink }
    @(
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;background:#eff6f8;border:1px solid #cbdfe2;"><tr>'
      (& $kpi $cc.StrongConfirmed 'Strong candidates confirmed today' '#0f766e' '#0f766e')
      (& $kpi ('{0} <span style="font-size:13px;color:#64748b;">({1} in recovery)</span>' -f $cc.StrongLicensed, $cc.StrongInRecovery) 'Strong candidates still licensed' '#2563eb' '#1d4ed8')
      (& $kpi $cc.StrongChanged 'Changed since the prepared batch' '#d97706' '#b45309')
      (& $kpi $cc.Review 'Review (not counted as gain)' '#64748b' '#475569')
      '</tr></table>'
      ('<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="{0}margin-top:10px;"><thead><tr><th style="{1}">Owner license</th><th style="{1}">Strong candidates (confirmed)</th><th style="{1}">Review</th></tr></thead><tbody>{2}</tbody></table>' -f 'width:100%;border-collapse:collapse;table-layout:fixed;font-family:Segoe UI,Arial,sans-serif;font-size:12px;line-height:17px;color:#334155;', $conversionHead, ($suiteRows -join ''))
      ('<p style="margin:8px 0;font-size:12px;line-height:18px;color:#334155;">Licenses releasable after conversion: <strong>{0}</strong> Strong candidates hold at least one F1/F3/E3/E5 suite and {1} hold other SKUs only; {2} of the licensed Strong candidates are already counted in section 02 (disabled owner), so this gain overlaps recovery and must not be added to it. Review: {3} mailboxes, {4} licensed. Main review reasons: {5}.{6}</p>' -f $cc.StrongTargetSuite, $cc.StrongOtherSkusOnly, $cc.StrongInRecovery, $cc.Review, $cc.ReviewLicensed, $reasonText, $notCandidateText)
      ('<p style="margin:8px 0;font-size:11px;line-height:16px;color:#64748b;">Classification: prepared batch {0}, created {1} (reference {2}); it normally precedes this licensing run by one day. Licenses come from this run and each Strong candidate is rechecked against this run''s Entra export: an owner sign-in after the batch, or an owner no longer found, moves it to Changed since the prepared batch.</p>' -f [System.Net.WebUtility]::HtmlEncode([string]$conversion.BatchId), [System.Net.WebUtility]::HtmlEncode([string]$conversion.BatchCreatedUtc), [System.Net.WebUtility]::HtmlEncode([string]$conversion.ReferenceUtc))
    ) -join "`n"
  }
  $e3Review = if ($usage) { $usage.DowngradeReview } else { $null }
  $e3ReviewAssigned = if ($e3Review -and $e3Review.Available) { [string]$e3Review.Assigned } else { 'N/D' }
  $e3ReviewCandidates = if ($e3Review -and $e3Review.Available) { [string]$e3Review.Candidates } else { 'N/D' }
  $e3ReviewUnknown = if ($e3Review -and $e3Review.Available) { [string]$e3Review.Unknown } else { 'N/D' }
  $e3ReviewExcluded = if ($e3Review -and $e3Review.Available) { [string]$e3Review.Excluded } else { 'N/D' }
  $e3ReviewRecovery = if ($e3Review -and $e3Review.Available) { [string]$e3Review.RecoveryExcluded } else { 'N/D' }
  $gapNotes = @()
  foreach ($item in @(@{ Section='06'; Value=$gap05 }, @{ Section='07'; Value=$gap06 })) {
    if ($item.Value -and -not $item.Value.Available -and $item.Value.Reason) {
      $gapNotes += '<p style="margin:7px 0 0;font-size:11px;color:#9a3412;">Section {0} N/D: {1}</p>' -f `
        $item.Section, [System.Net.WebUtility]::HtmlEncode([string]$item.Value.Reason)
    }
  }
  if ($gap05 -and $gap05.Available -and -not $gap05.EntraStateAvailable -and $gap05.EntraStateReason) {
    $gapNotes += '<p style="margin:7px 0 0;font-size:11px;color:#9a3412;">Section 06 Entra state N/D: {0}</p>' -f `
      [System.Net.WebUtility]::HtmlEncode([string]$gap05.EntraStateReason)
  }
  if ($adGapReady -and $adGap.Provisional -and $adGap.Reason) {
    $gapNotes += '<p style="margin:7px 0 0;font-size:11px;color:#9a3412;">AD activity scope: {0}</p>' -f [System.Net.WebUtility]::HtmlEncode([string]$adGap.Reason)
  }
  $sourceRows = if ($usage) {
    foreach ($source in $usage.Sources) {
      $state = if ($source.Ready -and ($source.Forced -or ($source.PSObject.Properties['PartialScopeAccepted'] -and $source.PartialScopeAccepted))) { "PROVISIONAL ($($source.Date); $($source.Provenance))" }
               elseif ($source.Ready) { "Ready ($($source.Date); $($source.Provenance))" }
               else { "N/D ($($source.Reason))" }
      '<li>{0}: {1}</li>' -f [System.Net.WebUtility]::HtmlEncode($source.Name), [System.Net.WebUtility]::HtmlEncode($state)
    }
  } else { @('<li>Usage sources: N/D</li>') }
  $sourceNote = if ($Manual) { '<span style="color:#0f766e;font-weight:700;">Source: existing published CSV. No new inventory was run.</span>' } else { '<span style="color:#0f766e;font-weight:700;">Source: published inventory.</span>' }
  $adOverrideNote = if ($usage -and $usage.AdSourceForced) { '<div style="margin:0 0 16px;padding:11px 14px;background:#fff7ed;border-left:4px solid #d97706;font-size:12px;line-height:18px;color:#7c2d12;"><strong>Provisional AD/Entra indicator.</strong> The AD CSV was analyzed despite a rejected collector receipt. Confirm AD inventory completeness before using its inactivity counts for a license decision.</div>' } else { '' }
  $subject = 'Microsoft 365 license overview and recovery'
  $assignmentStatusNote = if ($assignmentIssues -and -not $assignmentIssues.Available -and $assignmentIssues.Reason) {
    '<p style="margin:5px 0 14px;font-size:11px;color:#b45309;">Assignment issues N/D: {0}</p>' -f [System.Net.WebUtility]::HtmlEncode([string]$assignmentIssues.Reason)
  } else { '' }
  $tableStyle = 'width:100%;border-collapse:collapse;table-layout:fixed;font-family:Segoe UI,Arial,sans-serif;font-size:12px;line-height:17px;color:#334155;'
  $headStyle = 'padding:9px 8px;background:#eaf1f8;border-bottom:2px solid #cbd5e1;text-align:left;font-size:11px;line-height:15px;color:#334155;vertical-align:bottom;'
  $scopeDomain = if ($publishedReport.PSObject.Properties['ScopeDomain']) { [string]$publishedReport.ScopeDomain } else { '' }
  $scopeLabel = ''
  $scopeNote = ''
  $scopeTables = ''
  $enabledHeader = 'Enabled units'
  $consumedHeader = 'Consumed (used %)'
  $availableHeader = 'Available (free %)'
  $assignedHeader = 'Assigned users'
  if ($scopeDomain) {
    $encodedDomain = [System.Net.WebUtility]::HtmlEncode($scopeDomain)
    $subject = '{0} - {1}' -f $subject, $scopeDomain
    $scopeLabel = ' &nbsp;&middot;&nbsp; AD domain {0}' -f $encodedDomain
    $provisionalText = if ($publishedReport.PSObject.Properties['ScopeProvisional'] -and $publishedReport.ScopeProvisional) { ' The AD source of this attribution is provisional.' } else { '' }
    $scopeNote = '<div style="margin:0 0 16px;padding:11px 14px;background:#eff6f8;border-left:4px solid #0f766e;font-size:12px;line-height:18px;color:#334155;"><strong>Scope: AD domain {0}.</strong> User counts, alerts, recovery, review and coverage sections count only accounts attributed to this AD domain (AD ImmutableId, then unique UPN). Enabled, consumed and available units are tenant-wide subscription values and are not split by domain.{1}</div>' -f $encodedDomain, $provisionalText
    $enabledHeader = 'Tenant enabled units'
    $consumedHeader = 'Tenant consumed (used %)'
    $availableHeader = 'Tenant available (free %)'
    $assignedHeader = 'Assigned users in domain'
  }
  elseif ($publishedReport.PSObject.Properties['AdScope']) {
    $scopeTables = New-LicensesScopeTablesHtml -AdScope $publishedReport.AdScope -TableStyle $tableStyle -HeadStyle $headStyle
  }
  $bodyHtml = @"
<div style="font-family:Segoe UI,Arial,sans-serif;color:#0f172a;max-width:700px;margin:0 auto;">
  <p style="margin:0 0 5px;font-size:11px;letter-spacing:1px;font-weight:700;color:#0f766e;">MICROSOFT 365 &middot; LICENSE SUMMARY</p>
  <h1 style="margin:0 0 8px;font-size:24px;line-height:30px;color:#0f172a;">License overview and recovery</h1>
  <p style="margin:0 0 18px;font-size:12px;line-height:18px;color:#64748b;">$([System.Net.WebUtility]::HtmlEncode([string]$OrgDomain))$scopeLabel &nbsp;&middot;&nbsp; Snapshot $([System.Net.WebUtility]::HtmlEncode($CollectedAtUtc)) UTC</p>
  $adOverrideNote
  $scopeNote
  <h2 style="margin:0 0 10px;font-size:18px;line-height:24px;color:#0f172a;">License overview</h2>
  <h3 style="margin:0 0 7px;font-size:14px;line-height:20px;color:#0f172a;">License alerts</h3>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;background:#fff7ed;border:1px solid #fed7aa;">
    <tr>
      <td width="50%" style="width:50%;padding:6px;vertical-align:top;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;border-left:4px solid #d97706;"><tr><td style="padding:12px 10px;"><div style="font-size:22px;line-height:27px;font-weight:700;color:#b45309;">$($licenseAlerts.AwaitingCapacity)</div><div style="font-size:12px;line-height:17px;color:#334155;">Awaiting capacity</div><div style="margin-top:5px;font-size:11px;line-height:16px;color:#64748b;">$($licenseAlerts.AwaitingBreakdown)</div></td></tr></table></td>
      <td width="50%" style="width:50%;padding:6px;vertical-align:top;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;border-left:4px solid #dc2626;"><tr><td style="padding:12px 10px;"><div style="font-size:22px;line-height:27px;font-weight:700;color:#b91c1c;">$($licenseAlerts.LicensingErrors)</div><div style="font-size:12px;line-height:17px;color:#334155;">Licensing errors</div><div style="margin-top:5px;font-size:11px;line-height:16px;color:#64748b;">$($licenseAlerts.ErrorsBreakdown)</div></td></tr></table></td>
    </tr>
  </table>
  <p style="margin:7px 0 18px;font-size:11px;line-height:16px;color:#64748b;">Each alert total counts distinct users across F1/F3/E3/E5; the suite breakdown may count a user more than once. Alerts come from the collected assignment snapshot and are separate from recovery candidates. N/D means the assignment sources could not be qualified.</p>
  <h2 style="margin:14px 0 10px;font-size:18px;line-height:24px;color:#0f172a;">License recovery overview</h2>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;background:#eff6f8;border:1px solid #cbdfe2;">
    <tr>
      <td width="25%" style="width:25%;padding:6px;vertical-align:top;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;border-left:4px solid #7c3aed;"><tr><td style="padding:12px 10px;"><div style="font-size:22px;line-height:27px;font-weight:700;color:#6d28d9;">$topRecoveryE5</div><div style="font-size:12px;line-height:17px;color:#334155;">Recovery candidates E5</div></td></tr></table></td>
      <td width="25%" style="width:25%;padding:6px;vertical-align:top;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;border-left:4px solid #2563eb;"><tr><td style="padding:12px 10px;"><div style="font-size:22px;line-height:27px;font-weight:700;color:#1d4ed8;">$topRecoveryE3</div><div style="font-size:12px;line-height:17px;color:#334155;">Recovery candidates E3</div></td></tr></table></td>
      <td width="25%" style="width:25%;padding:6px;vertical-align:top;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;border-left:4px solid #0f766e;"><tr><td style="padding:12px 10px;"><div style="font-size:22px;line-height:27px;font-weight:700;color:#0f766e;">$topRecoveryF3F1</div><div style="font-size:12px;line-height:17px;color:#334155;">Recovery candidates F3/F1</div></td></tr></table></td>
      <td width="25%" style="width:25%;padding:6px;vertical-align:top;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;border-left:4px solid #d97706;"><tr><td style="padding:12px 10px;"><div style="font-size:22px;line-height:27px;font-weight:700;color:#b45309;">$e3ReviewCandidates</div><div style="font-size:12px;line-height:17px;color:#334155;">E3 to F3 downgrade review</div></td></tr></table></td>
    </tr>
  </table>
  <p style="margin:8px 0 20px;font-size:11px;line-height:16px;color:#64748b;">Recovery cards count license assignments for each suite. F3/F1 adds both suite counts; a user with both may count twice. The E3 to F3 card counts separate manual review candidates, excludes users already in recovery and is not a recoverable license count. N/D indicates unqualified users. User mailboxes convertible to shared, and their licenses, are in section 08.</p>
  <p style="margin:0 0 5px;font-size:11px;line-height:16px;font-weight:700;color:#475569;">MICROSOFT 365 SUITES</p>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;background:#eff6f8;border:1px solid #cbdfe2;"><tr>$($suiteCards -join "`n")</tr></table>
  <p style="margin:14px 0 5px;font-size:11px;line-height:16px;font-weight:700;color:#475569;">COPILOT, DYNAMICS 365 AND POWER BI</p>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;background:#f8f5f1;border:1px solid #e5ddd2;"><tr>$($otherCards -join "`n")</tr></table>
  <p style="margin:7px 0 17px;font-size:11px;line-height:16px;color:#64748b;">Enabled and used counts come from the tenant subscription snapshot. Used means consumed license units, not measured app activity. Percent used = used / enabled; N/A means no enabled units. Dynamics 365 and Power BI add SKU units, not distinct users. Copilot covers Microsoft 365 Copilot; Dynamics 365 excludes sandbox, trial and preview SKUs; Power BI covers Pro and Premium Per User, excluding free Standard.</p>
  $scopeTables
  <h2 style="margin:0 0 8px;font-size:16px;line-height:22px;color:#0f172a;">01 &nbsp; License capacity</h2>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="$tableStyle"><thead><tr><th style="$headStyle">License</th><th style="$headStyle">$enabledHeader</th><th style="$headStyle">$consumedHeader</th><th style="$headStyle">$availableHeader</th><th style="$headStyle">$assignedHeader</th><th style="$headStyle">Status</th></tr></thead><tbody>$($capacityRows -join "`n")</tbody></table>
  <h3 style="margin:18px 0 7px;font-size:14px;line-height:20px;color:#0f172a;">License assignment issues</h3>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="$tableStyle"><thead><tr><th style="$headStyle">License</th><th style="$headStyle">Awaiting capacity</th><th style="$headStyle">Other licensing errors</th></tr></thead><tbody>$($assignmentRows -join "`n")</tbody></table>
  <p style="margin:6px 0 16px;font-size:11px;line-height:16px;color:#64748b;">Awaiting capacity counts distinct users with a CountViolation assignment path and no effective F1/F3/E3/E5 suite of the same product. Other errors include different Graph assignment failures and failed paths where another route already grants the suite. The Excel tabs Awaiting licenses and Licensing errors list the affected users, error codes and assigning groups. These counts reflect the collected Graph snapshot and can differ from the live admin center.</p>
  $assignmentStatusNote
  <h2 style="margin:22px 0 8px;font-size:16px;line-height:22px;color:#0f172a;">02 &nbsp; Recovery by license</h2>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="$tableStyle"><thead><tr><th style="$headStyle">License</th><th style="$headStyle">Recovery candidates</th><th style="$headStyle">Disabled users</th><th style="$headStyle">No M365 activity (90d)</th><th style="$headStyle">Candidates primary on Intune PC</th><th style="$headStyle">Multiple target suites</th></tr></thead><tbody>$($recoveryRows -join "`n")</tbody></table>
  <p style="margin:7px 0 0;font-size:11px;line-height:16px;color:#64748b;">The attached Excel workbook lists each qualified recovery candidate once per license, with the recovery reason, Intune primary-PC indicator, last AD logon date and last M365 activity date. Its Overview sheet reconciles with this table. Activity dates are sortable Excel dates; an empty date cell means no qualified date was observed. AD LastLogonDate is replicated and approximate. Dates are not populated for identified shared mailboxes.</p>
  <h2 style="margin:22px 0 8px;font-size:16px;line-height:22px;color:#0f172a;">03 &nbsp; E3 to F3 downgrade review</h2>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="$tableStyle"><thead><tr><th style="$headStyle">E3 assignments</th><th style="$headStyle">Review candidates</th><th style="$headStyle">N/D</th><th style="$headStyle">Excluded by checks</th><th style="$headStyle">Already in recovery</th></tr></thead><tbody><tr><td style="$cell">$e3ReviewAssigned</td><td style="$cell"><strong style="color:#0f766e;">$e3ReviewCandidates</strong></td><td style="$cell">$e3ReviewUnknown</td><td style="$cell">$e3ReviewExcluded</td><td style="$cell">$e3ReviewRecovery</td></tr></tbody></table>
  <p style="margin:7px 0 0;font-size:11px;line-height:16px;color:#64748b;">The attached Excel workbook has an E3 to F3 review tab listing every qualified review candidate and the values used by these checks. Review candidates are enabled E3 UserMailbox users with mailbox size below 2 GB, no active archive or hold, no Windows/Mac Apps use in the 180-day report, OneDrive storage below 2 GB, and no second F1/F3/E5 suite. Missing or unqualified data is N/D. This is a manual downgrade review, not a recoverable E3 license count: confirm frontline eligibility, required E3 features, device rights and the commercial contract before changing a license. Usage reports, including OneDrive, are used only when the completed UserActivity receipt lists them with the same hash.</p>
  <h2 style="margin:22px 0 8px;font-size:16px;line-height:22px;color:#0f172a;">04 &nbsp; Activity and overlap</h2>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="$tableStyle"><thead><tr><th style="$headStyle">License</th><th style="$headStyle">No AD or Entra activity (90d)</th><th style="$headStyle">No mailbox activity (90d)</th><th style="$headStyle">No local Apps use (180d)</th><th style="$headStyle">Multiple assigned SKUs</th></tr></thead><tbody>$($activityRows -join "`n")</tbody></table>
  <h2 style="margin:22px 0 8px;font-size:16px;line-height:22px;color:#0f172a;">05 &nbsp; Licensed shared mailboxes</h2>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="$tableStyle"><thead><tr><th style="$headStyle">License</th><th style="$headStyle">Shared mailboxes with target SKU</th><th style="$headStyle">Under 50 GB</th><th style="$headStyle">Removal candidates after archive and hold checks</th><th style="$headStyle">Not qualified</th></tr></thead><tbody>$($sharedRows -join "`n")</tbody></table>
  <p style="margin:8px 0;font-size:12px;line-height:18px;color:#334155;"><strong>E3 to Exchange Online Plan 2 review: $sharedE3Plan2Review</strong> existing EXO shared mailboxes with E3 and rounded size above 50 and below 100 GB. Review all other service, compliance, assignment and contract dependencies before any change. This is not a released license or a purchase quantity. Rounded boundary values require separate review; on-premises migration candidates are not included.</p>
  <p style="margin:8px 0;font-size:12px;line-height:18px;color:#334155;">Standalone Exchange Online Plan 2 tenant stock: <strong>$plan2Available available</strong> ($plan2Enabled enabled; $plan2Consumed consumed; license snapshot: $plan2Date). Equivalent SKU stock: $equivalentText. These tenant stocks are shared, not reserved, and include SKUs excluded from recovery recommendations. Missing or unqualified capacity is N/D.</p>
  <p style="margin:8px 0;font-size:12px;line-height:18px;color:#334155;"><strong>On-premises shared mailbox migration:</strong> $migrationText Counts exclude confirmed retained mailboxes; unresolved register, identity, service classification and size stay in review. E3/F3 recovery counts overlap and are review signals, not released stock. Coverage review is not included in to complete; stock is not subtracted.</p>
  <h2 style="margin:22px 0 8px;font-size:16px;line-height:22px;color:#0f172a;">06 &nbsp; User mailboxes without licence F1/F3/E3/E5</h2>
  <p style="margin:0 0 8px;padding:11px 13px;background:#eff6f8;border-left:4px solid #0f766e;font-size:12px;color:#334155;"><strong style="font-size:19px;color:#0f766e;">$gap05Total</strong> of $gap05Universe qualified EXO UserMailbox &nbsp;&middot;&nbsp; <strong>$gap05Percent</strong></p>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="$tableStyle"><thead><tr><th style="$headStyle">Entra enabled</th><th style="$headStyle">Entra disabled</th><th style="$headStyle">Entra state N/D</th><th style="$headStyle">With other SKUs</th><th style="$headStyle">With no assigned SKU</th><th style="$headStyle">Not qualified</th></tr></thead><tbody><tr><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap05EntraEnabled</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap05EntraDisabled</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap05EntraUnknown</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap05Other</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap05None</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap05Unknown</td></tr></tbody></table>
  <h2 style="margin:22px 0 8px;font-size:16px;line-height:22px;color:#0f172a;">07 &nbsp; Without User mailboxes + without licence F1/F3/E3/E5</h2>
  <p style="margin:0 0 8px;padding:11px 13px;background:#eff6f8;border-left:4px solid #2563eb;font-size:12px;color:#334155;"><strong style="font-size:19px;color:#1d4ed8;">$gap06Total</strong> of $gap06Universe qualified Entra accounts &nbsp;&middot;&nbsp; <strong>$gap06Percent</strong></p>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="$tableStyle"><thead><tr><th style="$headStyle">Member enabled</th><th style="$headStyle">Member disabled</th><th style="$headStyle">Guests</th><th style="$headStyle">With other SKUs</th><th style="$headStyle">With no assigned SKU</th><th style="$headStyle">Not qualified</th></tr></thead><tbody><tr><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap06MemberEnabled</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap06MemberDisabled</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap06Guests</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap06Other</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap06None</td><td style="padding:10px 8px;border-bottom:1px solid #e2e8f0;">$gap06Unknown</td></tr></tbody></table>
  <p style="margin:15px 0 6px;font-size:12px;font-weight:700;color:#334155;">AD accounts and activity among section 07 Members &nbsp;&middot;&nbsp; $adGapStatus</p>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="$tableStyle"><thead><tr><th style="$headStyle">Members</th><th style="$headStyle">AD accounts observed</th><th style="$headStyle">No AD match observed</th><th style="$headStyle">Ambiguous AD match</th></tr></thead><tbody><tr><td style="$cell">$adGapMembers</td><td style="$cell">$adGapObserved</td><td style="$cell">$adGapNoMatch</td><td style="$cell">$adGapAmbiguous</td></tr></tbody></table>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="$tableStyle"><thead><tr><th style="$headStyle">AD enabled, active in 90d</th><th style="$headStyle">AD enabled, inactive 90d</th><th style="$headStyle">AD enabled, no logon date</th><th style="$headStyle">AD disabled</th><th style="$headStyle">AD state N/D</th></tr></thead><tbody><tr><td style="$cell">$adGapRecent</td><td style="$cell">$adGapInactive</td><td style="$cell">$adGapNoDate</td><td style="$cell">$adGapDisabled</td><td style="$cell">$adGapStateUnknown</td></tr></tbody></table>
  <p style="margin:5px 0 0;font-size:11px;line-height:16px;color:#64748b;">AD activity uses the replicated LastLogonDate and is approximate. No AD match means no unique match in the available AD export, not proof that no AD account exists. AD and Entra enabled states are separate.</p>
  $($gapNotes -join "`n")
  <h2 style="margin:22px 0 8px;font-size:16px;line-height:22px;color:#0f172a;">08 &nbsp; User mailboxes convertible to shared</h2>
  <p style="margin:0 0 8px;font-size:12px;line-height:18px;color:#334155;">EXO user mailboxes used only through delegates while the owner no longer signs in. The owner Entra sign-in decides; EXO last logon only informs, because delegates and system processes update it. A shared mailbox needs no license up to 50 GB.</p>
  $conversionHtml
  <div style="margin:8px 0 0;padding:11px 14px;background:#fff7ed;border-left:4px solid #d97706;font-size:12px;line-height:18px;color:#7c2d12;"><strong>Human decision required.</strong> Organization retention policies and in-place holds are not assessed. Confirm with the delegates and the owner's manager, convert the mailbox to shared, block sign-in, and only then remove the license: an unlicensed user mailbox is deleted after its grace period and the delegates lose access. Direct use of the owner account (SMTP AUTH devices, POP, IMAP, mobile) stops working after conversion. The attached workbook lists the Strong candidates and the licensed Review mailboxes in its Shared conversion tab.</div>
  <div style="margin:22px 0 0;padding:14px 16px;background:#f8fafc;border-left:3px solid #94a3b8;font-size:11px;line-height:17px;color:#475569;">
    <strong style="color:#0f172a;">How to read this report</strong><br />
    Recovery candidates are distinct licensed users per product with a disabled non-shared account, no observed M365 activity in 90 days, or a qualifying shared mailbox under 50 GB. Disabled users and activity/overlap indicators exclude identified shared mailboxes; an unqualified mailbox type is N/D. M365 activity includes Exchange, OneDrive, SharePoint, Teams, Skype for Business and Yammer, plus qualified mailbox, email-action and Apps usage reports. Shared mailbox candidates exclude active archives and litigation or retention holds. The Intune PC column counts recovery candidates assigned as Primary User of a Windows device; this assignment does not prove recent PC use and does not change the recovery count. Having no primary Intune PC also does not prove that a license is unused. Review advanced compliance features, assignment path and the commercial contract before removing a license. Indicators overlap and must not be added together.<br /><br />
    F1 includes M365_F1 and M365_F1_COMM. Multiple assigned SKUs include add-ons, trials and free products. Multiple target suites count non-shared users assigned to at least two distinct F1/F3/E3/E5 suites; the two F1 SKU variants count as one suite. Neither count alone proves redundant seats. Local Apps usage applies only to E3/E5 and uses the available 180-day Windows/Mac report. Sections 06 and 07 count distinct EXO UserMailbox and Entra account IDs with none of the four target suites; other SKUs are allowed and shown separately. Section 06 percent uses qualified EXO UserMailbox as its denominator. Its Entra enabled, disabled and state N/D counts add up to the mailbox total when the Entra source is qualified; these are Entra account states, not AD states. Section 07 percent uses qualified Entra accounts after excluding identified shared, room and other technical mailbox accounts in EXO and Exchange on-premises; its Member enabled, Member disabled and Guest groups add up to the qualified total. On-premises mailboxes match by ObjectGUID/ImmutableId first, then by unique UPN; an unqualified on-premises source makes section 07 N/D. These are coverage indicators, not license recovery candidates. N/D means a source or identity cannot be qualified; sources older than 14 days are excluded.
  </div>
  <h2 style="margin:22px 0 8px;font-size:14px;line-height:20px;color:#334155;">Source freshness</h2>
  <ul style="margin:0;padding-left:18px;font-size:11px;line-height:18px;color:#64748b;">$($sourceRows -join "`n")</ul>
  <p style="margin:14px 0 0;font-size:11px;line-height:16px;color:#64748b;">$sourceNote</p>
</div>
"@
  $bodyRow = '<tr><td style="padding:18px 24px 22px 24px;font-size:13px;line-height:19px;color:#334155;">{0}</td></tr>' -f $bodyHtml
  $executionFooter = 'Host: {0} | Generated: {1} | Snapshot: {2}' -f [string]$env:COMPUTERNAME, (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'), $reportSnapshot.Id
  $mailBody = New-SmartM365EmailBody -Title $subject -Category 'SmartM365' -HostName '' -GeneratedAt '' -BodyHtml $bodyRow -Footer $executionFooter
  return [pscustomobject]@{ Subject=$subject; Body=$mailBody; SummaryRows=$summaryRows; Usage=$usage; AssignmentIssues=$assignmentIssues; CollectedAtUtc=$CollectedAtUtc; SnapshotId=$reportSnapshot.Id
    ScopeDomain=$scopeDomain; UserScopes=$(if ($publishedReport.PSObject.Properties['UserScopes']) { $publishedReport.UserScopes } else { $null }) }
}

function ConvertTo-LicensesMailSchedule {
  param([AllowNull()]$Frequency, [AllowNull()]$WeekDay, [Parameter(Mandatory)][string]$Source, [AllowNull()]$Default)
  # An empty value inherits the default schedule (the tenant one for a domain entry).
  $frequencyText = ([string]$Frequency).Trim()
  $weekDayText = ([string]$WeekDay).Trim()
  $resolvedFrequency = if ($frequencyText) { $frequencyText } elseif ($Default) { $Default.Frequency } else { 'Weekly' }
  if ($resolvedFrequency -notin @('Daily','Weekly')) { throw "$Source frequency must be Daily or Weekly: '$resolvedFrequency'." }
  $resolvedWeekDay = if ($weekDayText) {
    $parsed = [DayOfWeek]::Monday
    if ($weekDayText -match '^\d+$' -or -not [Enum]::TryParse([DayOfWeek], $weekDayText, $true, [ref]$parsed)) {
      throw "$Source week day must be an English day name such as Monday: '$weekDayText'."
    }
    $parsed
  } elseif ($Default) { $Default.WeekDay } else { [DayOfWeek]::Monday }
  return [pscustomobject]@{ Frequency=[string]$resolvedFrequency; WeekDay=[DayOfWeek]$resolvedWeekDay }
}

function Get-LicensesMailSchedule {
  param([AllowNull()]$Config)
  # Default (1.64): once a week, due from Monday. Daily keeps the former once-per-day limit.
  return ConvertTo-LicensesMailSchedule -Source 'LicenseSummaryEmailFrequency/LicenseSummaryEmailWeekDay' -Default $null `
    -Frequency (Get-ScriptLocalConfigValue -Config $Config -Name 'LicenseSummaryEmailFrequency' -DefaultValue '') `
    -WeekDay (Get-ScriptLocalConfigValue -Config $Config -Name 'LicenseSummaryEmailWeekDay' -DefaultValue '')
}

function Get-LicensesDomainMailSettings {
  param([AllowNull()]$Config, [switch]$UseReportMailCadence)
  # LicenseSummaryDomainMails: [{ Domain, To, Cc, Enabled, Frequency, WeekDay }]; Domain is the AD DomainName of the AD users export.
  # Frequency and WeekDay are optional and inherit the tenant schedule.
  $tenantSchedule = if ($UseReportMailCadence) { @{ Frequency='Daily'; WeekDay=[DayOfWeek]::Monday } } else { Get-LicensesMailSchedule -Config $Config }
  $entries = [System.Collections.Generic.List[object]]::new()
  $seen = @{}
  foreach ($item in @((Get-ScriptLocalConfigValue -Config $Config -Name 'LicenseSummaryDomainMails' -DefaultValue @()))) {
    if ($null -eq $item) { continue }
    $read = { param($Name) if ($item -is [System.Collections.IDictionary]) { $item[$Name] } else { Get-LicensesOptionalProperty $item $Name } }
    $domain = ([string](& $read 'Domain')).Trim().ToLowerInvariant()
    if ($domain -notmatch '^[a-z0-9](?:[a-z0-9-]*[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]*[a-z0-9])?)*$') {
      throw "LicenseSummaryDomainMails has an invalid AD domain: '$domain'."
    }
    if ($seen.ContainsKey($domain)) { throw "LicenseSummaryDomainMails lists AD domain $domain more than once." }
    $seen[$domain] = $true
    $enabled = & $read 'Enabled'
    if ($null -ne $enabled -and ([string]$enabled).Trim() -in @('False','false','0')) { continue }
    $to = ([string](& $read 'To')).Trim()
    if (-not $to) { throw "LicenseSummaryDomainMails entry $domain needs a To recipient." }
    $schedule = if ($UseReportMailCadence) { $tenantSchedule } else {
      ConvertTo-LicensesMailSchedule -Frequency (& $read 'Frequency') -WeekDay (& $read 'WeekDay') -Source "LicenseSummaryDomainMails entry $domain" -Default $tenantSchedule
    }
    $entries.Add([pscustomobject]@{ Domain=$domain; To=$to; Cc=([string](& $read 'Cc')).Trim(); Schedule=$schedule })
  }
  return $entries.ToArray()
}

function Get-LicensesDomainMailStatePath {
  param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Domain)
  # One daily send state per AD domain, next to the tenant state.
  $folder = Split-Path -Path $Path -Parent
  $name = Split-Path -Path $Path -Leaf
  $suffix = @('.json.txt','.json','.txt') | Where-Object { $name.EndsWith($_, [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
  $name = if ($suffix) { $name.Substring(0, $name.Length - $suffix.Length) + '.' + $Domain + $suffix } else { $name + '.' + $Domain }
  return (Join-Path -Path $folder -ChildPath $name)
}

function Send-LicensesSummaryMailScope {
  param(
    [Parameter(Mandatory)][scriptblock]$ReadReport,
    [Parameter(Mandatory)][AllowEmptyString()][string]$ExpectedTenantKey,
    [Parameter(Mandatory)][string]$MailStatePath,
    [AllowEmptyString()][string]$To,
    [AllowEmptyString()][string]$Cc,
    [AllowEmptyString()][string]$From,
    [string]$Domain = '',
    [switch]$Manual,
    [switch]$ForceLicenseSummaryEmail,
    [switch]$IsTest,
    [Parameter(Mandatory)]$Schedule,
    # Runs once, only when this mail passes its gate (the pause before the first domain mail).
    [scriptblock]$BeforeSend
  )
  $attachmentPath = $null
  $attachmentFolder = $null
  $mailGate = $null
  $sendStarted = $false
  $label = if ($Domain) { "License summary email for AD domain $Domain" } else { 'License summary email' }
  try {
    if ([string]::IsNullOrWhiteSpace($To) -or [string]::IsNullOrWhiteSpace($From)) {
      throw 'A report recipient (To) and sender (From) are required for the focused license summary email.'
    }
    if ([string]::IsNullOrWhiteSpace($ExpectedTenantKey)) { throw 'Tenant key is required for the license summary mail limit.' }
    $reportCadenceKey = ''
    if (-not ($Manual -or $ForceLicenseSummaryEmail -or $IsTest)) {
      $reportCadenceKey = if ($Domain) { "Licenses.Domain:$Domain" } else { 'Licenses.Tenant' }
    }
    $mailGate = Enter-LicensesDailyMailGate -Path $MailStatePath -TenantKey $ExpectedTenantKey -Force:$ForceLicenseSummaryEmail `
      -Frequency $Schedule.Frequency -WeekDay $Schedule.WeekDay -IgnoreWeekDay:$Manual
    if ($mailGate.Skip) {
      WriteLog -Message ("{0} skipped: {1} (Europe/Paris). Use -ForceLicenseSummaryEmail to send again." -f $label, $mailGate.Reason) 'INFO'
      return $false
    }
    if ($BeforeSend) { & $BeforeSend }

    # The email never recomputes: it renders the report already published and qualified by the receipt.
    $report = & $ReadReport
    if ($IsTest -and -not $report.HasSharedPlan2Evidence) { throw 'The published report predates the shared mailbox Plan 2 changes; no test mail was sent.' }
    # The tenant mail keeps the global Cc; a domain mail uses only its own recipients.
    $mailArgs = @{ From=$From; To=$To; MailPurpose='Report' }
    if ($Domain) { $mailArgs.Cc = $Cc }
    if ($IsTest) { $mailArgs.Cc = ''; $mailArgs.ExpectedSingleRecipient = $To }
    $scoped = if ($Domain) { Get-LicensesDomainPublishedReport -Report $report -Domain $Domain } else { $null }
    if ($scoped -and -not $scoped.Available) {
      # A configured domain without qualified data gets an explicit N/D notice, never an empty report.
      $mailArgs.Subject = 'Microsoft 365 license overview and recovery - {0} - N/D' -f $Domain
      $notice = '<tr><td style="padding:18px 24px 22px 24px;font-family:Segoe UI,Arial,sans-serif;font-size:13px;line-height:19px;color:#334155;"><p style="margin:0 0 8px;font-size:18px;line-height:24px;font-weight:700;color:#0f172a;">License report N/D for AD domain {0}</p><p style="margin:0;">{1}</p></td></tr>' -f `
        [System.Net.WebUtility]::HtmlEncode($Domain), [System.Net.WebUtility]::HtmlEncode([string]$scoped.Reason)
      $footer = 'Host: {0} | Generated: {1} | Snapshot: {2}' -f [string]$env:COMPUTERNAME, (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'), $report.SnapshotId
      $mailArgs.BodyHtml = New-SmartM365EmailBody -Title $mailArgs.Subject -Category 'SmartM365' -HostName '' -GeneratedAt '' -BodyHtml $notice -Footer $footer
    }
    else {
      if ($scoped) { $report = $scoped.Report }
      $content = New-LicensesSummaryMailContent -PublishedReport $report -Manual:$Manual
      # A readable attachment name in a private temporary folder: M365_Licenses_Recovery_<tenant or domain>_<date>.xlsx.
      $attachmentFolder = Join-Path ([System.IO.Path]::GetTempPath()) ('SmartM365-LicenseMail-' + [guid]::NewGuid().ToString('N'))
      [void](New-Item -ItemType Directory -Path $attachmentFolder -Force)
      $fileScope = $(if ($Domain) { $Domain } else { $ExpectedTenantKey }) -replace '[^A-Za-z0-9._-]', '_'
      $attachmentPath = Join-Path $attachmentFolder ('M365_Licenses_Recovery_{0}_{1}.xlsx' -f $fileScope, (Get-Date -Format 'yyyyMMdd'))
      # The workbook of a domain mail lists only that domain's users.
      [void](New-LicensesRecoveryWorkbook -Path $attachmentPath -SummaryRows $content.SummaryRows -Usage $content.Usage -AssignmentIssues $content.AssignmentIssues -CollectedAtUtc $content.CollectedAtUtc `
        -ScopeLabel ([string]$OrgDomain) -ScopeDomain ([string]$content.ScopeDomain) -SnapshotId ([string]$content.SnapshotId) -UserScopes $content.UserScopes)
      $mailArgs.Subject = $content.Subject
      if ($IsTest) { $mailArgs.Subject = '[TEST] ' + $mailArgs.Subject }
      $mailArgs.BodyHtml = $content.Body
      if ($IsTest) {
        $banner = '<div style="padding:12px;background:#fff4ce;color:#513b00;font-family:Segoe UI,Arial,sans-serif;">TEST PREVIEW: the E3 shared mailbox indicator and Plan 2 stock were recalculated in memory from verified files of the published licensing run. The snapshot and production send state were not changed. Migration evidence, when present, is from the prepared batch identified below.</div>'
        $mailArgs.BodyHtml = [regex]::Replace($mailArgs.BodyHtml, '(?i)(<body\b[^>]*>)', { param($m) $m.Value + $banner }, 1)
      }
      $mailArgs.Attachments = @($attachmentPath)
      $mailArgs.AllowAttachments = $true
      $mailArgs.SuppressAttachmentLinks = $true
    }
    if ($reportCadenceKey) { $mailArgs.ReportCadenceKey = $reportCadenceKey }
    $sendStarted = $true
    [void](Send-SmartM365Mail @mailArgs)
    if ($reportCadenceKey -and ((Get-Variable SmartM365LastMailDelivery -Scope Global -ValueOnly -ErrorAction SilentlyContinue) -in @('Skipped','Busy'))) {
      Write-LicensesDailyMailState -Stream $mailGate.Stream -Bytes $mailGate.PreviousBytes
      return $false
    }
    $sentState = [ordered]@{ TenantKey=$ExpectedTenantKey; LocalDate=$mailGate.Day; Status=$(if ((Get-Variable SmartM365LastMailDelivery -Scope Global -ErrorAction SilentlyContinue) -and $global:SmartM365LastMailDelivery -eq 'Queued') {'Queued'} else {'Sent'}); AcceptedAtUtc=[datetimeoffset]::UtcNow.ToString('o') }
    Write-LicensesDailyMailState -Stream $mailGate.Stream -Bytes ([Text.UTF8Encoding]::new($false).GetBytes(($sentState | ConvertTo-Json -Compress)))
    if ($Domain) { WriteLog -Message ("Microsoft 365 license overview and recovery email accepted for delivery for AD domain {0}." -f $Domain) 'INFO' }
    else { WriteLog -Message 'Microsoft 365 license overview and recovery email accepted for delivery with recovery candidate workbook.' 'INFO' }
    return $true
  }
  catch {
    if ($mailGate -and -not $mailGate.Skip -and -not $sendStarted) {
      try { Write-LicensesDailyMailState -Stream $mailGate.Stream -Bytes $mailGate.PreviousBytes }
      catch { WriteLog -Message ("License summary mail state could not be restored: {0}" -f $_.Exception.Message) 'WARNING' }
    }
    if ($Manual) { throw }
    $failure = if ($Domain) { "Focused license summary email for AD domain $Domain" } else { 'Focused license summary email' }
    WriteLog -Message ("{0} failed: {1}" -f $failure, $_.Exception.Message) 'WARNING'
  }
  finally {
    if ($mailGate -and $mailGate.Stream) { $mailGate.Stream.Dispose() }
    if ($attachmentPath -and (Test-Path -LiteralPath $attachmentPath -PathType Leaf)) {
      try { Remove-Item -LiteralPath $attachmentPath -Force -ErrorAction Stop } catch { Write-Warning "Temporary mail attachment cleanup failed: $($_.Exception.Message)" }
    }
    if ($attachmentFolder -and (Test-Path -LiteralPath $attachmentFolder -PathType Container)) {
      try { Remove-Item -LiteralPath $attachmentFolder -Recurse -Force -ErrorAction Stop } catch { Write-Warning "Temporary mail attachment folder cleanup failed: $($_.Exception.Message)" }
    }
  }
}

function Send-LicensesFocusedSummaryEmail {
  param(
    [Parameter(Mandatory)][string]$CsvFolderPath,
    [Parameter(Mandatory)][string]$ExpectedTenantKey,
    [Parameter(Mandatory)][string]$MailStatePath,
    [switch]$Manual,
    [switch]$ForceLicenseSummaryEmail,
    # Email-only mode: one AD domain, or All for every configured domain without the tenant mail.
    [string]$Domain = '',
    # Email-only mode without a domain: the tenant mail only. A full run sends the tenant mail and every domain.
    [switch]$TenantOnly,
    [string]$TestTo = ''
  )

  if (-not $Manual -and -not [bool](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'EnableLicenseSummaryEmail' -DefaultValue $true)) {
    WriteLog -Message 'Focused license summary email is disabled by configuration.' 'INFO'
    return $false
  }
  if (-not $Manual -and (Test-SmartM365MaxItemsMode)) {
    WriteLog -Message 'Focused license summary email skipped for a sampled inventory.' 'INFO'
    return $false
  }

  # One verified read of the published report serves the tenant mail and every domain mail.
  $reportCache = @{}
  $readReport = {
    if (-not $reportCache.ContainsKey('Report')) {
      $report = Read-LicensesPublishedReport -Folder $CsvFolderPath -TenantKey $ExpectedTenantKey
      if ($TestTo) {
        # Preview only: derive the new indicators from the exact same source bytes
        # as the receipt-qualified report, and never rewrite the published snapshot.
        $snapshotPath = Join-Path $CsvFolderPath 'M365_Licenses_ReportSnapshot.json.txt'
        $snapshotHash = (Get-FileHash -LiteralPath $snapshotPath -Algorithm SHA256).Hash
        $snapshot = Get-Content -LiteralPath $snapshotPath -Raw | ConvertFrom-Json
        if ([string]$snapshot.SnapshotId -cne [string]$report.SnapshotId) { throw 'Test snapshot changed during read.' }
        $verified = @{}
        foreach ($name in @('M365_Licenses_Tenant.csv','M365_Licenses_Users.csv','Exchange_EXO_Mailboxes_AllDomains.csv')) {
          $entry = @($snapshot.Sources | Where-Object { [string]$_.Name -ceq $name })
          $path = Join-Path $CsvFolderPath $name
          if ($entry.Count -ne 1 -or -not $entry[0].Ready -or -not $entry[0].SHA256 -or -not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Test source is not qualified: $name" }
          $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
          if ($hash -cne [string]$entry[0].SHA256) { throw "Test source differs from the published snapshot: $name" }
          $verified[$name] = $hash
        }
        $tenantData = Read-LicensesTenantSnapshot -Path (Join-Path $CsvFolderPath 'M365_Licenses_Tenant.csv') -ExpectedTenantKey $ExpectedTenantKey
        $previewUsage = Get-LicensesFocusedUsageRows -CsvFolderPath $CsvFolderPath -ExpectedTenantKey $ExpectedTenantKey -LicenseSnapshotUtc ([datetimeoffset]::Parse($report.CollectedAtUtc))
        $previewE3 = @($previewUsage.Rows | Where-Object Product -eq 'Microsoft 365 E3')
        $publishedE3 = @($report.Usage.Rows | Where-Object Product -eq 'Microsoft 365 E3')
        if (-not $previewUsage.SharedSourceReady -or $previewE3.Count -ne 1 -or -not $previewE3[0].Available -or $publishedE3.Count -ne 1 -or -not $publishedE3[0].Available) { throw 'E3 shared mailbox evidence is not qualified for test.' }
        foreach ($name in $verified.Keys) {
          if ((Get-FileHash -LiteralPath (Join-Path $CsvFolderPath $name) -Algorithm SHA256).Hash -cne $verified[$name]) { throw "Test source changed during calculation: $name" }
        }
        if ((Get-FileHash -LiteralPath $snapshotPath -Algorithm SHA256).Hash -cne $snapshotHash) { throw 'Test snapshot changed during calculation.' }
        $publishedE3[0].Counts['SharedE3Plan2Review'] = $previewE3[0].Counts['SharedE3Plan2Review']
        $report.ExchangePlan2StandaloneStock = Get-LicensesStandalonePlan2Stock -TenantRows $tenantData.Rows -CollectedAtUtc $tenantData.CollectedAtUtc
        $catalog=Get-LicensesCsvSource -Folder $CsvFolderPath -FileName 'M365_Licenses_ServicePlans_Catalog.csv' -Columns @('TenantKey','SkuId','PlanName') -AsOfUtc ([datetimeoffset]::Parse($report.CollectedAtUtc).UtcDateTime) -CollectorManifestName 'SmartInventory_SmartM365-Licences-Inventory.current.json.txt' -RequireFileReceipt
        $report.ExchangePlan2EquivalentStock=if($catalog.Ready){Get-LicensesEquivalentPlan2Stock -TenantRows $tenantData.Rows -CatalogRows @(Import-LicensesSourceCsv -Source $catalog) -TenantKey $ExpectedTenantKey}else{$null}
        $report.SharedMailboxMigrationEvidence=Get-LicensesSharedMigrationEvidence -Folder $CsvFolderPath -TenantKey $ExpectedTenantKey
        $report.TenantFileCollectedAtUtc = $tenantData.CollectedAtUtc
        $report.HasSharedPlan2Evidence = $true
      }
      $reportCache['Report'] = $report
    }
    return $reportCache['Report']
  }
  $from = [string](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'From' -DefaultValue '')
  $useReportMailCadence = -not ($Manual -or $ForceLicenseSummaryEmail) -and $null -ne (Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'ReportMailCadence' -DefaultValue $null)
  try {
    $tenantSchedule = if ($useReportMailCadence) { @{ Frequency='Daily'; WeekDay=[DayOfWeek]::Monday } } else { Get-LicensesMailSchedule -Config $ScriptLocalConfig }
  }
  catch {
    if ($Manual) { throw }
    WriteLog -Message ("Focused license summary email skipped: {0}" -f $_.Exception.Message) 'WARNING'
    return $false
  }
  $sent = $false
  if ($TestTo) {
    if (-not $Manual -or $Domain -or -not $TenantOnly -or $TestTo -notmatch '^[^\s,;<>@]+@[^\s,;<>@]+\.[^\s,;<>@]+$') { throw 'A test mail requires one explicit recipient and tenant-only manual mode.' }
    return Send-LicensesSummaryMailScope -ReadReport $readReport -ExpectedTenantKey $ExpectedTenantKey -MailStatePath $MailStatePath `
      -To $TestTo -From $from -Manual -ForceLicenseSummaryEmail -Schedule $tenantSchedule -IsTest
  }
  if (-not $Domain) {
    $sent = Send-LicensesSummaryMailScope -ReadReport $readReport -ExpectedTenantKey $ExpectedTenantKey -MailStatePath $MailStatePath `
      -To ([string](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'To' -DefaultValue '')) -From $from -Manual:$Manual -ForceLicenseSummaryEmail:$ForceLicenseSummaryEmail `
      -Schedule $tenantSchedule
  }
  if ($TenantOnly -and -not $Domain) { return $sent }
  try { $settings = @(Get-LicensesDomainMailSettings -Config $ScriptLocalConfig -UseReportMailCadence:$useReportMailCadence) }
  catch {
    if ($Manual) { throw }
    WriteLog -Message ("License summary emails by AD domain skipped: {0}" -f $_.Exception.Message) 'WARNING'
    return $sent
  }
  $allDomains = $Domain -and $Domain.Trim() -ieq 'All'
  if ($allDomains -and $settings.Count -eq 0) { throw 'LicenseSummaryDomainMails has no enabled AD domain.' }
  if ($Domain -and -not $allDomains) {
    $key = $Domain.Trim().ToLowerInvariant()
    $settings = @($settings | Where-Object { $_.Domain -ceq $key })
    if ($settings.Count -ne 1) { throw "AD domain $key is not an enabled entry of LicenseSummaryDomainMails." }
  }
  # The tenant email goes first; the domain emails follow after a pause so they arrive as a separate batch.
  # The pause runs only when the tenant email was sent and a domain email is actually due.
  $delay = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LicenseSummaryDomainMailDelaySeconds' -DefaultValue 30)
  if ($delay -lt 0 -or $delay -gt 600) { throw 'LicenseSummaryDomainMailDelaySeconds must be between 0 and 600.' }
  $pause = @{ Pending = ($sent -and -not $Domain -and $delay -gt 0) }
  $beforeDomainSend = {
    if ($pause.Pending) {
      $pause.Pending = $false
      WriteLog -Message ("Waiting {0} seconds after the tenant license email before the AD domain emails." -f $delay) 'INFO'
      Start-Sleep -Seconds $delay
    }
  }
  $failures = [System.Collections.Generic.List[string]]::new()
  foreach ($entry in $settings) {
    try {
      $domainSent = Send-LicensesSummaryMailScope -ReadReport $readReport -ExpectedTenantKey $ExpectedTenantKey `
        -MailStatePath (Get-LicensesDomainMailStatePath -Path $MailStatePath -Domain $entry.Domain) -To $entry.To -Cc $entry.Cc -From $from `
        -Domain $entry.Domain -Manual:$Manual -ForceLicenseSummaryEmail:$ForceLicenseSummaryEmail -Schedule $entry.Schedule -BeforeSend $beforeDomainSend
      if ($Domain) { $sent = $sent -or [bool]$domainSent }
    }
    catch { $failures.Add(('{0}: {1}' -f $entry.Domain, $_.Exception.Message)) }
  }
  # Reached only in manual mode: automatic runs log each domain failure and continue.
  if ($failures.Count -gt 0) { throw ("License summary email failed for AD domain(s): {0}" -f ($failures -join '; ')) }
  return $sent
}

function Read-LicensesTenantSnapshot {
  param(
    [Parameter(Mandatory)][string]$Path,
    [Parameter(Mandatory)][string]$ExpectedTenantKey
  )

  if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Published tenant license CSV not found: $Path" }
  $rows = @(Import-Csv -LiteralPath $Path -ErrorAction Stop)
  if ($rows.Count -eq 0) { throw "Published tenant license CSV has no data rows: $Path" }
  $requiredColumns = @('TenantKey','TenantSkuPartNumber','TenantPrepaidEnabled','TenantConsumedUnits','CollectedAtUtc')
  $columns = @($rows[0].PSObject.Properties.Name)
  foreach ($column in $requiredColumns) {
    if ($column -notin $columns) { throw "Published tenant license CSV is missing '$column': $Path" }
  }

  $collectedAtUtc = [string]$rows[0].CollectedAtUtc
  $parsedTimestamp = [datetimeoffset]::MinValue
  if ($collectedAtUtc -notmatch '(Z|[+-][0-9]{2}:[0-9]{2})$' -or
      -not [datetimeoffset]::TryParse($collectedAtUtc, [ref]$parsedTimestamp)) {
    throw "Published tenant license CSV has an invalid CollectedAtUtc: $Path"
  }
  foreach ($row in $rows) {
    if ([string]$row.TenantKey -ine $ExpectedTenantKey) {
      throw "Published tenant license CSV contains a row for another tenant: $Path"
    }
    if ([string]::IsNullOrWhiteSpace([string]$row.TenantSkuPartNumber)) {
      throw "Published tenant license CSV contains a row without a SKU part number: $Path"
    }
    if ([string]$row.CollectedAtUtc -cne $collectedAtUtc) {
      throw "Published tenant license CSV contains mixed collection timestamps: $Path"
    }
  }
  return [pscustomobject]@{ Rows = $rows; CollectedAtUtc = $parsedTimestamp.ToUniversalTime().ToString('o') }
}

function To-GuidOrNull {
  param($Value)
  try {
    if ($null -eq $Value) { return $null }
    if ($Value -is [Guid]) { return $Value }
    if ("$Value".Trim()) { return [Guid]$Value }
  } catch { return $null }
  return $null
}

# SKUs of the license details that the user's assignment states do not cover.
function Get-LicensesUncoveredSkuId {
  param([Parameter(Mandatory)]$User, [AllowNull()][object[]]$LicenseDetails)
  $assigned = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
  foreach ($state in @($User.LicenseAssignmentStates)) { if ($null -ne $state -and $state.SkuId) { [void]$assigned.Add([string]$state.SkuId) } }
  @(@($LicenseDetails) | Where-Object { $null -ne $_ -and $_.SkuId -and -not $assigned.Contains([string]$_.SkuId) } | ForEach-Object { [string]$_.SkuId } | Sort-Object -Unique)
}

# Assignment paths and service-plan states of one user come from one snapshot. When the license details
# (read user by user) list a SKU that the user list (read at the start of the run) did not assign, the
# license changed in between: the user and the license details are read again and used for both files.
# An assignment is never inferred from license details; a gap after the fresh read fails the user.
function Resolve-LicensesUserSnapshot {
  param(
    [Parameter(Mandatory)]$User,
    [AllowNull()][object[]]$LicenseDetails,
    [Parameter(Mandatory)][scriptblock]$ReadUser,
    [Parameter(Mandatory)][scriptblock]$ReadLicenseDetails
  )
  $uncovered = @(Get-LicensesUncoveredSkuId -User $User -LicenseDetails $LicenseDetails)
  if ($uncovered.Count -eq 0) { return [pscustomobject]@{ User = $User; LicenseDetails = @($LicenseDetails); Refreshed = $false; UncoveredSkuIds = @() } }
  $freshUser = & $ReadUser
  if ($null -eq $freshUser -or [string]$freshUser.Id -ne [string]$User.Id) { throw "License assignment re-read returned no record for user '$($User.Id)'." }
  $freshDetails = @(& $ReadLicenseDetails)
  $stillUncovered = @(Get-LicensesUncoveredSkuId -User $freshUser -LicenseDetails $freshDetails)
  if ($stillUncovered.Count -gt 0) {
    throw ("License details of user '{0}' list SKU(s) {1} without a license assignment state after a fresh read; no assignment is inferred." -f $User.Id, ($stillUncovered -join ','))
  }
  [pscustomobject]@{ User = $freshUser; LicenseDetails = $freshDetails; Refreshed = $true; UncoveredSkuIds = $uncovered }
}

# Same rule as the workplace preparation: every user/SKU pair of the service-plan states has an assignment path.
function Assert-LicensesPlanStateCoverage {
  param(
    [Parameter(Mandatory)][AllowEmptyCollection()][System.Collections.Generic.List[object]]$AssignmentPaths,
    [Parameter(Mandatory)][AllowEmptyCollection()][System.Collections.Generic.HashSet[string]]$PlanStatePairs
  )
  $pathPairs = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
  foreach ($row in $AssignmentPaths) { [void]$pathPairs.Add(('{0}|{1}' -f $row.UserId, $row.SkuId)) }
  $missing = @($PlanStatePairs | Where-Object { -not $pathPairs.Contains($_) } | Sort-Object)
  if ($missing.Count -gt 0) {
    throw ("License collection is inconsistent: {0} user/SKU pair(s) have service-plan states without a license assignment path (first: {1}). Current CSV publication is stopped." -f $missing.Count, (@($missing | Select-Object -First 3) -join ', '))
  }
}

function ConvertTo-LicensesAssignmentPathRows {
  param([Parameter(Mandatory)]$User, [datetimeoffset]$CollectedAtUtc = [datetimeoffset]::UtcNow)
  $userId = [string]$User.Id
  if ([string]::IsNullOrWhiteSpace($userId)) { throw 'License assignment user lacks an immutable Id.' }
  $seen = @{}
  foreach ($state in @($User.LicenseAssignmentStates)) {
    if ($null -eq $state) { continue }
    $skuId = [string]$state.SkuId
    if ([string]::IsNullOrWhiteSpace($skuId)) { throw "License assignment state lacks SkuId for user '$userId'." }
    $groupId = [string]$state.AssignedByGroup
    $row = [pscustomobject][ordered]@{
      UserId = $userId
      SkuId = $skuId
      AssignedByGroupId = $groupId
      AssignmentRoute = if ([string]::IsNullOrWhiteSpace($groupId)) { 'Direct' } else { 'Group' }
      AssignmentState = [string]$state.State
      AssignmentError = [string]$state.Error
      DisabledPlanIds = (@($state.DisabledPlans | Where-Object { $null -ne $_ } | Sort-Object -Unique) -join ';')
      LastUpdatedDateTime = if ($null -eq $state.LastUpdatedDateTime) { $null } else { ([datetimeoffset]$state.LastUpdatedDateTime).ToUniversalTime().ToString('o') }
      CollectedAtUtc = $CollectedAtUtc.ToUniversalTime().ToString('o')
    }
    $key = "$userId|$skuId|$groupId"
    $signature = $row | ConvertTo-Json -Compress
    if ($seen.ContainsKey($key)) {
      if ($seen[$key] -cne $signature) { throw "Conflicting license assignment states for '$key'." }
      continue
    }
    $seen[$key] = $signature
    $row
  }
}

function ConvertTo-LicensesTenantSkuEvidence {
  param([Parameter(Mandatory)]$Sku)
  function Read-EvidenceProperty {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    if ($Object -is [System.Collections.IDictionary]) { return $Object[$Name] }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property) { return $null }
    return $property.Value
  }
  [pscustomobject]@{
    PartNumber = $Sku.SkuPartNumber
    PrepaidEnabled = Read-EvidenceProperty $Sku.PrepaidUnits 'Enabled'
    PrepaidWarning = Read-EvidenceProperty $Sku.PrepaidUnits 'Warning'
    PrepaidSuspended = Read-EvidenceProperty $Sku.PrepaidUnits 'Suspended'
    PrepaidLockedOut = Read-EvidenceProperty $Sku.PrepaidUnits 'LockedOut'
    ConsumedUnits = $Sku.ConsumedUnits
    CapabilityStatus = $Sku.CapabilityStatus
    AppliesTo = $Sku.AppliesTo
    SubscriptionIds = (@($Sku.SubscriptionIds) -join ';')
  }
}

# Group cache + aggregator (for Groups CSV)
$groupNameCache = @{}
function Get-GroupNameCached {
  param([Parameter(Mandatory)][string]$GroupId)
  if (-not $GroupId) { return $null }
  if ($groupNameCache.ContainsKey($GroupId)) { return $groupNameCache[$GroupId] }
  try { $g = Invoke-GraphWithRetry { Get-MgGroup -GroupId $GroupId -Property "displayName" }; $name = $g.DisplayName }
  catch { $name = $GroupId }
  $groupNameCache[$GroupId] = $name
  return $name
}

$groupAgg = @{}
function Add-GroupAgg {
  param([string]$GroupId,[Guid]$SkuId,[string]$UserId)
  if (-not $GroupId -or -not $SkuId -or -not $UserId) { return }
  if (-not $groupAgg.ContainsKey($GroupId)) {
    $groupAgg[$GroupId] = @{
      DisplayName = $null
      SkuIds      = New-Object System.Collections.Generic.HashSet[System.Guid]
      UserIds     = New-Object System.Collections.Generic.HashSet[string]
    }
  }
  [void]$groupAgg[$GroupId].SkuIds.Add($SkuId)
  [void]$groupAgg[$GroupId].UserIds.Add($UserId)
  if (-not $groupAgg[$GroupId].DisplayName) { $groupAgg[$GroupId].DisplayName = Get-GroupNameCached -GroupId $GroupId }
}

function Get-ServicePlanStateCode {
  [CmdletBinding()]
  param(
    [Parameter(Mandatory)][bool]$IsEnabled,
    [AllowEmptyString()][string]$PlanStatus
  )

  $normalizedStatus = if ([string]::IsNullOrWhiteSpace($PlanStatus)) { "" } else { $PlanStatus.Trim() }
  if ($IsEnabled) {
    switch ($normalizedStatus) {
      "Success"             { return "A" }
      "PendingActivation"   { return "PA" }
      "PendingInput"        { return "PI" }
      "PendingProvisioning" { return "PP" }
      "Error"               { return "E" }
      default                { return ("EN:{0}" -f $normalizedStatus) }
    }
  }

  if ($normalizedStatus -eq "Disabled") {
    return "D"
  }
  return ("DIS:{0}" -f $normalizedStatus)
}

function ConvertFrom-ServicePlanStateCode {
  [CmdletBinding()]
  param([Parameter(Mandatory)][string]$StateCode)

  switch ($StateCode) {
    "A"  { return [pscustomobject]@{ IsEnabled = $true;  PlanStatus = "Success" } }
    "D"  { return [pscustomobject]@{ IsEnabled = $false; PlanStatus = "Disabled" } }
    "PA" { return [pscustomobject]@{ IsEnabled = $true;  PlanStatus = "PendingActivation" } }
    "PI" { return [pscustomobject]@{ IsEnabled = $true;  PlanStatus = "PendingInput" } }
    "PP" { return [pscustomobject]@{ IsEnabled = $true;  PlanStatus = "PendingProvisioning" } }
    "E"  { return [pscustomobject]@{ IsEnabled = $true;  PlanStatus = "Error" } }
  }

  if ($StateCode.StartsWith("EN:", [System.StringComparison]::Ordinal)) {
    return [pscustomobject]@{ IsEnabled = $true; PlanStatus = $StateCode.Substring(3) }
  }
  if ($StateCode.StartsWith("DIS:", [System.StringComparison]::Ordinal)) {
    return [pscustomobject]@{ IsEnabled = $false; PlanStatus = $StateCode.Substring(4) }
  }

  throw "Unsupported service-plan StateCode '$StateCode'."
}

function ConvertTo-LicensesCsvField {
  [CmdletBinding()]
  param([AllowNull()]$Value)

  $text = if ($null -eq $Value) { '' } else { [string]$Value }
  if ($text -match "`r|`n") {
    throw "Service-plan CSV field contains a line break, which is not supported by the disk-backed writer."
  }
  return ('"{0}"' -f $text.Replace('"', '""'))
}

function New-LicensesServicePlanStateWriter {
  [CmdletBinding()]
  [OutputType([System.IO.StreamWriter])]
  param([Parameter(Mandatory)][string]$Path)

  $folder = Split-Path -Path $Path -Parent
  if (-not [string]::IsNullOrWhiteSpace($folder) -and -not (Test-Path -LiteralPath $folder)) {
    New-Item -Path $folder -ItemType Directory -Force -ErrorAction Stop | Out-Null
  }
  if (Test-Path -LiteralPath $Path) {
    Remove-Item -LiteralPath $Path -Force -ErrorAction Stop
  }

  $writer = [System.IO.StreamWriter]::new($Path, $false, [System.Text.UTF8Encoding]::new($false))
  $writer.WriteLine('"TenantKey","UserId","SkuId","PlanId","StateCode"')
  return $writer
}

function Write-LicensesServicePlanStateRow {
  param(
    [Parameter(Mandatory)][System.IO.StreamWriter]$Writer,
    [Parameter(Mandatory)][string]$TenantKey,
    [Parameter(Mandatory)][string]$UserId,
    [Parameter(Mandatory)][string]$SkuId,
    [Parameter(Mandatory)][string]$PlanId,
    [Parameter(Mandatory)][string]$StateCode,
    [Parameter(Mandatory)][int64]$RowNumber
  )

  try {
    if (
      [string]::IsNullOrWhiteSpace($TenantKey) -or
      [string]::IsNullOrWhiteSpace($UserId) -or
      [string]::IsNullOrWhiteSpace($SkuId) -or
      [string]::IsNullOrWhiteSpace($PlanId) -or
      [string]::IsNullOrWhiteSpace($StateCode)
    ) {
      throw 'A critical compact service-plan field is empty.'
    }
    if (
      $TenantKey -match "`r|`n" -or
      $UserId -match "`r|`n" -or
      $SkuId -match "`r|`n" -or
      $PlanId -match "`r|`n" -or
      $StateCode -match "`r|`n"
    ) {
      throw 'A compact service-plan CSV field contains a line break.'
    }

    $Writer.WriteLine(
      ('"{0}","{1}","{2}","{3}","{4}"' -f
        $TenantKey.Replace('"', '""'),
        $UserId.Replace('"', '""'),
        $SkuId.Replace('"', '""'),
        $PlanId.Replace('"', '""'),
        $StateCode.Replace('"', '""'))
    )
    if (($RowNumber % 5000) -eq 0) { $Writer.Flush() }
  }
  catch {
    $exception = [System.IO.IOException]::new("Failed to write compact service-plan row ${RowNumber}: $($_.Exception.Message)", $_.Exception)
    $exception.Data['SmartM365FatalServicePlanStateWrite'] = $true
    throw $exception
  }
}

function Close-LicensesServicePlanStateWriter {
  [CmdletBinding()]
  param([AllowNull()][System.IO.StreamWriter]$Writer)

  if ($null -eq $Writer) { return }
  $Writer.Flush()
  $Writer.Dispose()
}

function Get-LicensesCsvDataRowCount {
  [CmdletBinding()]
  [OutputType([int64])]
  param([Parameter(Mandatory)][string]$Path)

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

function Assert-LicensesServicePlanStateCsvFile {
  [CmdletBinding()]
  param(
    [Parameter(Mandatory)][string]$Path,
    [Parameter(Mandatory)][int64]$ExpectedRows
  )

  if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
    throw "Compact service-plan CSV was not created: $Path"
  }
  $expectedHeader = '"TenantKey","UserId","SkuId","PlanId","StateCode"'
  $reader = [System.IO.StreamReader]::new($Path)
  try {
    $actualHeader = $reader.ReadLine()
  }
  finally {
    $reader.Dispose()
  }
  if ($actualHeader -cne $expectedHeader) {
    throw "Compact service-plan CSV header mismatch. Expected '$expectedHeader', got '$actualHeader'."
  }

  $validationStopwatch = [System.Diagnostics.Stopwatch]::StartNew()
  $actualRows = Get-LicensesCsvDataRowCount -Path $Path
  $validationStopwatch.Stop()
  if ($actualRows -ne $ExpectedRows) {
    throw "Compact service-plan CSV row count mismatch. Expected $ExpectedRows, got $actualRows."
  }
  WriteLog -Message ("Streaming file validation passed for 'M365_Licenses_UserServicePlanStates'. Rows: {0:N0}; elapsed={1:N1} sec; working set={2:N1} MB." -f $actualRows, $validationStopwatch.Elapsed.TotalSeconds, ((Get-Process -Id $PID).WorkingSet64 / 1MB)) 'INFO'
}

function Copy-LicensesCsvAtomically {
  [CmdletBinding()]
  param(
    [Parameter(Mandatory)][string]$SourcePath,
    [Parameter(Mandatory)][string]$DestinationPath
  )

  $destinationFolder = Split-Path -Path $DestinationPath -Parent
  if (-not [string]::IsNullOrWhiteSpace($destinationFolder) -and -not (Test-Path -LiteralPath $destinationFolder)) {
    New-Item -Path $destinationFolder -ItemType Directory -Force -ErrorAction Stop | Out-Null
  }
  $stagingPath = "$DestinationPath.building-$PID"
  try {
    Copy-Item -LiteralPath $SourcePath -Destination $stagingPath -Force -ErrorAction Stop
    Move-Item -LiteralPath $stagingPath -Destination $DestinationPath -Force -ErrorAction Stop
  }
  finally {
    if (Test-Path -LiteralPath $stagingPath) {
      Remove-Item -LiteralPath $stagingPath -Force -ErrorAction SilentlyContinue
    }
  }
}

function Publish-LicensesServicePlanStateCsvFile {
  [CmdletBinding()]
  param(
    [Parameter(Mandatory)][string]$BuildingPath,
    [Parameter(Mandatory)][int64]$ExpectedRows,
    [Parameter(Mandatory)][string]$CurrentOutputPath,
    [Parameter(Mandatory)][string]$LatestOutputPath
  )

  Assert-LicensesServicePlanStateCsvFile -Path $BuildingPath -ExpectedRows $ExpectedRows

  $baseFileName = 'M365_Licenses_UserServicePlanStates'
  $runBaseFileName = Add-SmartM365MaxItemsSuffixToBaseName -BaseFileName $baseFileName
  $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
  $timestampedPath = Join-Path -Path $CurrentOutputPath -ChildPath "$runBaseFileName`_$timestamp.csv"
  $currentPath = Join-Path -Path $CurrentOutputPath -ChildPath "$runBaseFileName.csv"
  $latestPath = if ([string]::IsNullOrWhiteSpace($LatestOutputPath)) { $currentPath } else { Join-Path -Path $LatestOutputPath -ChildPath "$runBaseFileName.csv" }
  if (Test-SmartM365MaxItemsMode) {
    WriteLog -Message ("MaxItems test CSV publication active. CSV paths are suffixed with {0}; standard Power BI filenames are not updated." -f (Get-SmartM365MaxItemsSuffix)) 'WARNING'
  }

  Move-Item -LiteralPath $BuildingPath -Destination $timestampedPath -Force -ErrorAction Stop
  WriteLog -Message "CSV exported to: $timestampedPath" 'INFO'
  if (-not $global:csvGeneratedPaths) {
    $global:csvGeneratedPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
  }
  [void]$global:csvGeneratedPaths.Add($timestampedPath)

  Copy-LicensesCsvAtomically -SourcePath $timestampedPath -DestinationPath $currentPath
  [void]$global:csvGeneratedPaths.Add($currentPath)
  WriteLog -Message "CSV copied to: $currentPath" 'INFO'

  $latestWritePath = $latestPath
  if ($latestPath -ine $currentPath) {
    # Shared atomic copy: Publishing fence, receipt registration and source staging when enabled.
    $latestWritePath = Get-LicensesPublicationPath -Path $latestPath
    Copy-SmartM365FileAtomically -SourcePath $timestampedPath -DestinationPath $latestWritePath -VerifyHash
    [void]$global:csvGeneratedPaths.Add($latestPath)
    WriteLog -Message $(if ($latestWritePath -cne $latestPath) { "CSV staged for global path: $latestPath" } else { "CSV copied to global path: $latestPath" }) 'INFO'
  }

  $global:csvFilePath1 = $timestampedPath
  $global:csvFilePath2 = $currentPath
  $global:csvFilePath3 = $latestPath

  if ($global:RetentionMaxCSV -gt 0) {
    Remove-SmartM365TimestampedFilesOlderThan -FolderPath $CurrentOutputPath -FilePattern "$runBaseFileName`_*.csv" -RetentionDays 7 -LogFile $global:logTextFile
  }

  if ($latestWritePath -cne $latestPath) { Add-SmartM365StagedPublicationAction -Path $latestPath -SharePointUpload }
  else { Invoke-SmartM365SharePointCsvUpload -LocalFilePath $latestPath | Out-Null }
  WriteLog -Message 'Automatic WeeklyHistory publication skipped for this CSV; the caller will publish the validated dataset group.' 'INFO'
  return [pscustomobject]@{
    TimestampedPath = $timestampedPath
    CurrentPath     = $currentPath
    PublishedPath   = $latestWritePath
    RowCount        = $ExpectedRows
  }
}

function New-LicensesDetailedServicePlanHistorySource {
  [CmdletBinding()]
  [OutputType([int64])]
  param(
    [Parameter(Mandatory)][string]$CompactCsvPath,
    [Parameter(Mandatory)][string]$DetailedCsvPath
  )

  $buildingPath = "$DetailedCsvPath.building"
  try {
    [int64]$detailCount = 0
    Import-Csv -LiteralPath $CompactCsvPath |
      ForEach-Object {
        $decodedState = ConvertFrom-ServicePlanStateCode -StateCode ([string]$_.StateCode)
        $detailCount++
        [pscustomobject][ordered]@{
          'TenantKey'       = $_.TenantKey
          'OrganizationKey' = $global:SmartM365OrganizationKey
          'EnvironmentKey'  = $global:SmartM365EnvironmentKey
          'TenantId'        = $global:SmartM365TenantId
          'UserId'          = $_.UserId
          'SkuId'           = $_.SkuId
          'PlanId'          = $_.PlanId
          'IsEnabled'       = $decodedState.IsEnabled
          'PlanStatus'      = $decodedState.PlanStatus
        }
      } |
      Export-Csv -LiteralPath $buildingPath -NoTypeInformation -Encoding UTF8

    Move-Item -LiteralPath $buildingPath -Destination $DetailedCsvPath -Force -ErrorAction Stop
    return $detailCount
  }
  finally {
    if (Test-Path -LiteralPath $buildingPath) {
      Remove-Item -LiteralPath $buildingPath -Force -ErrorAction SilentlyContinue
    }
  }
}

function Get-LicensesIsoWeekName {
  [CmdletBinding()]
  param([datetime]$Date = (Get-Date))

  $isoYear = [System.Globalization.ISOWeek]::GetYear($Date)
  $isoWeek = [System.Globalization.ISOWeek]::GetWeekOfYear($Date)
  return '{0}-W{1:00}' -f $isoYear, $isoWeek
}

function Remove-LegacyWeeklyServicePlanStateDuplicates {
  [CmdletBinding()]
  param(
    [Parameter(Mandatory)][string]$HistoryRootPath,
    [int64]$ExpectedCurrentWeekRows = 0
  )

  if (-not (Test-Path -LiteralPath $HistoryRootPath -PathType Container)) { return 0 }
  $expectedDetailedHeader = '"TenantKey","OrganizationKey","EnvironmentKey","TenantId","UserId","SkuId","PlanId","IsEnabled","PlanStatus"'
  $currentWeekName = Get-LicensesIsoWeekName
  $removedCount = 0
  $weekFolders = @(Get-ChildItem -LiteralPath $HistoryRootPath -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^\d{4}-W\d{2}$' })
  foreach ($weekFolder in $weekFolders) {
    $legacyPath = Join-Path -Path $weekFolder.FullName -ChildPath 'M365_Licenses_UserServicePlanStates.csv'
    $detailedPath = Join-Path -Path $weekFolder.FullName -ChildPath 'M365_Licenses_UserServicePlanStates_Detailed.csv'
    if (-not (Test-Path -LiteralPath $legacyPath -PathType Leaf) -or -not (Test-Path -LiteralPath $detailedPath -PathType Leaf)) { continue }

    $reader = [System.IO.StreamReader]::new($detailedPath)
    try { $detailedHeader = $reader.ReadLine() }
    finally { $reader.Dispose() }
    if ($detailedHeader -cne $expectedDetailedHeader -or (Get-Item -LiteralPath $detailedPath).Length -le $expectedDetailedHeader.Length) {
      WriteLog -Message ("Legacy WeeklyHistory duplicate preserved because the replacement detailed CSV is invalid: {0}" -f $detailedPath) 'WARNING'
      continue
    }

    $detailedRows = Get-LicensesCsvDataRowCount -Path $detailedPath
    $legacyRows = Get-LicensesCsvDataRowCount -Path $legacyPath
    $replacementCountValid = if ($weekFolder.Name -eq $currentWeekName -and $ExpectedCurrentWeekRows -gt 0) {
      $detailedRows -eq $ExpectedCurrentWeekRows
    }
    else {
      $detailedRows -eq $legacyRows
    }
    if (-not $replacementCountValid) {
      WriteLog -Message ("Legacy WeeklyHistory duplicate preserved because row counts do not prove a complete replacement. Week={0}; LegacyRows={1}; DetailedRows={2}; ExpectedCurrentRows={3}." -f $weekFolder.Name, $legacyRows, $detailedRows, $ExpectedCurrentWeekRows) 'WARNING'
      continue
    }

    # Resolve and validate before deleting any duplicate CSV. A corrupt preferred
    # manifest must not be replaced with freshly calculated historical metadata.
    $manifestPath = Resolve-SmartM365OwnedJsonPath -Path (Join-Path $weekFolder.FullName 'manifest.json') -Owner 'M365 licenses inventory' -Validate {
      param($document)
      if ($document.HistoryLabel -ne 'M365 licenses inventory' -or $document.Week -ne $weekFolder.Name) { throw 'Licensing weekly manifest owner/week mismatch.' }
    }
    $previousManifestDocument = if (Test-Path -LiteralPath $manifestPath) { Read-SmartM365JsonDocument $manifestPath } else { $null }

    $collectorPolicy=Get-Variable SmartM365CollectorUploadPolicies -Scope Global -ValueOnly -ErrorAction SilentlyContinue
    if ($global:EnableSharePointUpload -and (-not $collectorPolicy -or (Test-SmartM365CollectorUploadEnabled -Category DataAll -Policies $collectorPolicy -RunEnabled $true))) {
      $removedFromSharePoint = Remove-SmartM365SharePointFile -LocalFilePath $legacyPath
      if (-not $removedFromSharePoint) {
        WriteLog -Message ("Legacy WeeklyHistory duplicate could not be confirmed as removed from SharePoint: {0}" -f $legacyPath) 'WARNING'
      }
    }

    Remove-Item -LiteralPath $legacyPath -Force -ErrorAction Stop
    $removedCount++
    WriteLog -Message ("Legacy WeeklyHistory service-plan duplicate removed: {0}" -f $legacyPath) 'INFO'

    $manifestObject = if ($previousManifestDocument) { $previousManifestDocument.Document } else { [pscustomobject][ordered]@{
      UpdatedAt       = (Get-Date).ToString('o')
      Week            = $weekFolder.Name
      HistoryLabel    = 'M365 licenses inventory'
      HistoryRootPath = $HistoryRootPath
      Files           = @(Get-ChildItem -LiteralPath $weekFolder.FullName -Filter '*.csv' -File -ErrorAction SilentlyContinue | Sort-Object Name | ForEach-Object { $_.Name })
    } }
    $manifestObject | Add-Member -NotePropertyName Files -NotePropertyValue @(Get-ChildItem -LiteralPath $weekFolder.FullName -Filter '*.csv' -File -ErrorAction Stop | Sort-Object Name | ForEach-Object { $_.Name }) -Force
    $manifestObject | Add-Member -NotePropertyName UpdatedAt -NotePropertyValue (Get-Date).ToString('o') -Force
    $manifestContent = $manifestObject | ConvertTo-Json -Depth 7
    $expectedHash = if ($previousManifestDocument) { $previousManifestDocument.SHA256 } else { 'ABSENT' }
    $null = Write-SmartM365JsonBytesAtomically -Path $manifestPath -Bytes ([Text.UTF8Encoding]::new($false).GetBytes($manifestContent)) -ExpectedSHA256 $expectedHash -Validate { param($document) if (-not $document.PSObject.Properties['Files']) { throw 'Licensing manifest Files missing.' } }
    if ($global:EnableSharePointUpload -and (-not $collectorPolicy -or (Test-SmartM365CollectorUploadEnabled -Category DataAll -Policies $collectorPolicy -RunEnabled $true))) {
      Invoke-SmartM365SharePointCsvUpload -LocalFilePath $manifestPath | Out-Null
    }
  }
  return $removedCount
}

function Publish-LicensesWeeklyHistory {
  [CmdletBinding()]
  param(
    [Parameter(Mandatory)][string]$ServicePlanStateCsvPath,
    [Parameter(Mandatory)][int64]$ExpectedServicePlanRows,
    [Parameter(Mandatory)][string]$CurrentOutputPath,
    [Parameter(Mandatory)][string]$LatestOutputPath
  )

  if (Test-SmartM365MaxItemsMode) {
    WriteLog -Message 'Consolidated Licensing WeeklyHistory publication skipped during MaxItems validation.' 'INFO'
    return
  }

  $weeklyHistoryEnabled = [bool](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'EnableWeeklyHistory' -DefaultValue $true)
  if (-not $weeklyHistoryEnabled) {
    WriteLog -Message 'Licensing WeeklyHistory publication is disabled by configuration.' 'INFO'
    return
  }

  $historyRootPath = [string](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'WeeklyHistoryFolderPath' -DefaultValue '')
  if ([string]::IsNullOrWhiteSpace($historyRootPath)) {
    $historyRootPath = Join-Path -Path $CurrentOutputPath -ChildPath 'WeeklyHistory'
  }
  $retentionWeeks = [int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'WeeklyHistoryRetentionWeeks' -DefaultValue 52)

  $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
  $detailedSourcePath = Join-Path -Path $CurrentOutputPath -ChildPath "M365_Licenses_UserServicePlanStates_Detailed_$timestamp.csv"

  try {
    $detailCount = New-LicensesDetailedServicePlanHistorySource -CompactCsvPath $ServicePlanStateCsvPath -DetailedCsvPath $detailedSourcePath
    if ($detailCount -ne $ExpectedServicePlanRows) {
      throw "Detailed service-plan WeeklyHistory row count mismatch. Expected $ExpectedServicePlanRows, got $detailCount."
    }
    WriteLog -Message ("Detailed service-plan WeeklyHistory source created from the compact CSV: {0:N0} row(s); working set={1:N1} MB." -f $detailCount, ((Get-Process -Id $PID).WorkingSet64 / 1MB)) 'INFO'

    $latestNames = @(
      'M365_Licenses_Users.csv'
      'M365_Licenses_ServicePlans_Catalog.csv'
      'M365_Licenses_ServicePlans.csv'
      'M365_Licenses_Tenant.csv'
      'M365_Licenses_Groups.csv'
    )
    $weeklySourceFiles = New-Object System.Collections.Generic.List[string]
    foreach ($latestName in $latestNames) {
      $latestPath = Join-Path -Path $LatestOutputPath -ChildPath $latestName
      $runCopyPath = Get-LicensesPublicationPath -Path $latestPath
      if ($global:csvGeneratedPaths -and $global:csvGeneratedPaths.Contains($latestPath) -and (Test-Path -LiteralPath $runCopyPath -PathType Leaf)) {
        $weeklySourceFiles.Add($runCopyPath) | Out-Null
      }
    }
    $weeklySourceFiles.Add($detailedSourcePath) | Out-Null

    Save-SmartM365WeeklyInventoryHistory `
      -SourceFiles $weeklySourceFiles.ToArray() `
      -HistoryRootPath $historyRootPath `
      -RetentionWeeks $retentionWeeks `
      -HistoryLabel 'M365 licenses inventory' `
      -UploadChangedFilesOnly

    try {
      Remove-LegacyWeeklyServicePlanStateDuplicates -HistoryRootPath $historyRootPath -ExpectedCurrentWeekRows $detailCount | Out-Null
    }
    catch {
      WriteLog -Message ("Legacy WeeklyHistory service-plan duplicate cleanup failed after the current dataset was published: {0}" -f $_) 'WARNING'
    }
  }
  finally {
    if (Test-Path -LiteralPath $detailedSourcePath) {
      Remove-Item -LiteralPath $detailedSourcePath -Force -ErrorAction SilentlyContinue
    }
  }
}
# ==========================================================
# Main
# ==========================================================
$ScriptVersion = "1.82"
$TaskName      = "$([System.IO.Path]::GetFileNameWithoutExtension($PSCommandPath)) v$ScriptVersion ..."
$OutputPath = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LicensesCsvLogFolderPath' -DefaultValue $OutputPath
$LatestCsvFolderPath = Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LatestCsvFolderPath' -DefaultValue ''
$defaultLicenseSummaryMailStatePath = if ($LatestCsvFolderPath) { Join-Path -Path $LatestCsvFolderPath -ChildPath 'M365_Licenses_SummaryEmail_SendState.json.txt' } else { '' }
$licenseSummaryMailStatePath = [string](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LicenseSummaryMailStatePath' -DefaultValue $defaultLicenseSummaryMailStatePath)
# Includes email-only mode; the workbook remains optional for raw CSV collection.
try { Initialize-SmartM365ImportExcel | Out-Null }
catch { Write-Warning ("Optional license workbook unavailable at startup: {0}" -f $_.Exception.Message) }
if ($LicenseSummaryEmailDomain -and -not $SendLicenseSummaryEmailOnly) {
  throw '-LicenseSummaryEmailDomain applies to -SendLicenseSummaryEmailOnly; a full run sends the tenant mail and every configured AD domain mail.'
}
if ($LicenseSummaryTestTo -and (-not $SendLicenseSummaryEmailOnly -or $LicenseSummaryEmailDomain)) {
  throw '-LicenseSummaryTestTo requires tenant-only -SendLicenseSummaryEmailOnly.'
}
if ($LicenseSummaryTestDataPath -and -not $LicenseSummaryTestTo) { throw '-LicenseSummaryTestDataPath requires -LicenseSummaryTestTo.' }
if ($SendLicenseSummaryEmailOnly) {
  if ($ReportMailAudience) {
    if (-not [IO.Directory]::Exists($MailOnlyScratchPath)) { throw 'A private scratch folder is required.' }
    if ($LicenseSummaryTestTo -or $LicenseSummaryEmailDomain) { throw 'The GUI mail-only mode covers the tenant and configured domains.' }
    Set-SmartM365ManualReportAudience -Audience $ReportMailAudience
    $licenseSummaryMailStatePath = Join-Path $MailOnlyScratchPath 'LicenceMailState.json.txt'
  }
  if ($MaxItems -gt 0 -or $TopUsers -gt 0 -or $FastSample -or $InteractiveAuth) {
    throw '-SendLicenseSummaryEmailOnly cannot be combined with collection or sampling switches.'
  }
  if ($ForceAdCsvAnalysis) {
    throw '-ForceAdCsvAnalysis applies to a full collection run; email-only mode sends the license report already published by that run.'
  }
  if ([string]::IsNullOrWhiteSpace($LatestCsvFolderPath)) { throw 'LatestCsvFolderPath is required for email-only mode.' }
  if ($LicenseSummaryTestDataPath) { $LatestCsvFolderPath = (Resolve-Path -LiteralPath $LicenseSummaryTestDataPath -ErrorAction Stop).ProviderPath }
  $expectedTenantKey = if ($global:SmartM365TenantKey) { [string]$global:SmartM365TenantKey } else { $Tenant }
  $global:AppId = [string]$AppId
  $global:TenantId = [string]$TenantId
  $global:Thumb = [string]$Thumb
  $global:Thumbprint = [string](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'Thumbprint' -DefaultValue $Thumb)
  $global:OrgDomain = [string]$OrgDomain
  # Email-only mode sends exactly what is asked: the tenant mail, one AD domain, or All domains.
  $testStatePath = if ($LicenseSummaryTestTo) { Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-LicenseTest-' + [guid]::NewGuid().ToString('N') + '.json.txt') } else { '' }
  try {
    $effectiveState = if ($testStatePath) { $testStatePath } else { $licenseSummaryMailStatePath }
    $mailSent = Send-LicensesFocusedSummaryEmail -CsvFolderPath $LatestCsvFolderPath -ExpectedTenantKey $expectedTenantKey -MailStatePath $effectiveState -Manual -ForceLicenseSummaryEmail:([bool]($ForceLicenseSummaryEmail -or $ReportMailAudience)) `
      -Domain ([string]$LicenseSummaryEmailDomain) -TenantOnly:((-not $ReportMailAudience) -and [string]::IsNullOrWhiteSpace($LicenseSummaryEmailDomain)) -TestTo $LicenseSummaryTestTo
  } finally {
    if ($testStatePath -and (Test-Path -LiteralPath $testStatePath -PathType Leaf)) { Remove-Item -LiteralPath $testStatePath -Force }
  }
  if ($ReportMailAudience -and -not $mailSent) { throw 'No qualified licensing report could be rebuilt.' }
  $mailScope = if (-not $LicenseSummaryEmailDomain) { 'tenant' } elseif ($LicenseSummaryEmailDomain.Trim() -ieq 'All') { 'all AD domains' } else { "AD domain $LicenseSummaryEmailDomain" }
  if ($mailSent) { Write-Host ("License summary email ({0}) sent from the published license report: {1}" -f $mailScope, $LatestCsvFolderPath) }
  else { Write-Host ("License summary email ({0}) skipped: already sent or pending today (Europe/Paris)." -f $mailScope) }
  return
}
$connectedGraphInThisRun = $false
$currentOperation = "Initialize script environment"
$usersProcessedCount = 0
$userLicenseRowCount = 0
$servicePlanRowCount = 0
$tenantSkuRowCount = 0
$groupRowCount = 0
$servicePlanStateWriter = $null
$servicePlanStateBuildingPath = ''
$servicePlanStateLatestPath = ''
$runFinalized = $false
$inventoryEnvironmentInitialized = $false
$transcriptStarted = $false

. (Join-Path (Split-Path $modulePath -Parent) 'SmartM365-InventoryLifecycle.ps1')
$smartM365RunGuard = Start-SmartM365InventoryRun -ScriptPath $PSCommandPath -RequireReturn
try {
try {
  # ------------------------
  # Initialize script environment
  # ------------------------
  $InitializeOutputPath = InitializeScriptEnvironment -OutputPath $OutputPath -LogFileName $(($MyInvocation.MyCommand.Name) -replace '\.ps1$','')
  . (Join-Path (Split-Path $modulePath -Parent) 'SmartM365-SharePointUploadPolicy.ps1')
  Initialize-SmartM365CollectorUploadContext -LocalConfig $ScriptLocalConfig -GlobalConfig $global:SmartM365GlobalConfig -DataAllRoot $InitializeOutputPath -DataLastRoot (Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LatestCsvFolderPath' -DefaultValue '') -LogAllRoot $global:LogPath -ExternalActionsAllowed $true
  $inventoryEnvironmentInitialized = $true
  Start-SmartM365CmdbSourceReceipt -ScriptPath $PSCommandPath -SourceRootPath (Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LatestCsvFolderPath' -DefaultValue '')
  # DATA-LAST changes only when this run completes; a failed or running run leaves the previous set intact.
  Enable-SmartM365StagedSourcePublication
  Start-Transcript -Path $global:logTranscriptFile -Append
  $transcriptStarted = $true
  WriteLog -Message "Script Environment initialized at $InitializeOutputPath"
  $OutputPath = $InitializeOutputPath
  Enable-SmartM365DailyCaptureRetention -OutputRoot $OutputPath
  WriteLog -Message "Starting $TaskName..."
  $currentOperation = "Load Microsoft Graph modules"
  Ensure-GraphModules

  # ------------------------
  # Connect to Microsoft Graph via SmartM365.Core / Connect-SmartM365CloudSession
  # ------------------------
  if ($Connect) {
    Write-Host "Connect switch specified: existing Graph session (if any) will be disconnected and reconnected..." -ForegroundColor Cyan
  } else {
    Write-Host "Disconnecting any existing Microsoft Graph session before connecting..." -ForegroundColor Cyan
  }

  $currentOperation = "Disconnect existing Microsoft Graph session"
  try {
    Disconnect-SmartM365CloudSession -ExchangeOnline $false -Graph $true -VerboseDisconnect:$true
  }
  catch {
    WriteLog -Message ("Existing Microsoft Graph session cleanup did not complete: {0}" -f $_.Exception.Message) "WARN"
  }

  $currentOperation = "Connect to Microsoft Graph"
  $connectParams = @{
    ExchangeOnline = $false
    Graph          = $true
    GraphScopes    = @("Directory.Read.All", "User.Read.All")
  }

  if (-not $InteractiveAuth) {
    # Default: app-only certificate authentication
    $connectParams.AppId        = $AppId
    $connectParams.Thumbprint   = $Thumb
    $connectParams.TenantId     = $TenantId
    $connectParams.Organization = $OrgDomain
    WriteLog -Message "Connecting to Microsoft Graph with app-only certificate authentication." "INFO"
  } else {
    WriteLog -Message "Connecting to Microsoft Graph with interactive authentication." "INFO"
  }

  $connectResult = Connect-SmartM365CloudSession @connectParams

  if (-not $connectResult.GraphConnected) {
    throw "Failed to connect to Microsoft Graph."
  }

  $connectedGraphInThisRun = $connectResult.GraphConnected

  $currentOperation = "Run preflight checks"
  Invoke-SmartM365Preflight -ScriptName $TaskName -OutputPaths @($OutputPath) -RequiredGraphApplicationPermissions @('Directory.Read.All','User.Read.All','Group.Read.All') -GraphProbeUris @(
    'https://graph.microsoft.com/v1.0/subscribedSkus',
    'https://graph.microsoft.com/v1.0/users?$top=1',
    'https://graph.microsoft.com/v1.0/groups?$top=1'
  ) -RequiredModules @(
    'Microsoft.Graph.Authentication',
    'Microsoft.Graph.Identity.DirectoryManagement',
    'Microsoft.Graph.Users',
    'Microsoft.Graph.Groups'
  ) -RequiredCommands @(
    'Get-MgSubscribedSku',
    'Get-MgUser',
    'Get-MgUserLicenseDetail',
    'Get-MgGroup'
  ) | Out-Null
  # ---------------- Tenant SKUs ----------------
  $currentOperation = "Read tenant subscribed SKUs"
  WriteLog -Message "Reading tenant SubscribedSkus..."
  $subscribedSkus = Invoke-GraphWithRetry { Get-MgSubscribedSku -All }
  $skusCollectedAtUtc = [datetimeoffset]::UtcNow.ToString('o')
  $tenantSkuMap = @{}
  foreach ($s in $subscribedSkus) {
    $tenantSkuMap[$s.SkuId] = ConvertTo-LicensesTenantSkuEvidence -Sku $s
  }

  # ---------------- CSV mapping + enforcement ----------------
  $currentOperation = "Load SKU and service plan mapping CSV"
  $SkuMapByPart,$SkuMapById,$SvcMapByName,$SvcMapById = Load-SkuNameMap -Path $SkuNameCsvPath
  if ($RequireSkuNameCsv) {
    $csvExists = Test-Path -LiteralPath $SkuNameCsvPath
    $hasSkuMap = ($SkuMapByPart.Count -gt 0) -or ($SkuMapById.Count -gt 0)
    $hasSvcMap = ($SvcMapById.Count   -gt 0) # plan-friendly required for ServicePlans
    if (-not $csvExists) {
      Write-Error "RequireSkuNameCsv is set, but CSV not found: $SkuNameCsvPath"
      throw "Required SKU mapping CSV not found."
    }
    if (-not $hasSkuMap) {
      Write-Error "RequireSkuNameCsv is set, but CSV contains no usable SKU mappings."
      throw "Required SKU mapping CSV contains no SKU mappings."
    }
    if ($ServicePlans -and -not $hasSvcMap) {
      Write-Error "RequireSkuNameCsv is set, but CSV contains no usable Service Plan friendly mappings."
      throw "Required SKU mapping CSV contains no Service Plan mappings."
    }
  }

  # ---------------- Users (with LicenseAssignmentStates) ----------------
  $currentOperation = "Retrieve users from Microsoft Graph"
  WriteLog -Message "Retrieving users..."
  $usersAll = Invoke-GraphWithRetry {
    Get-MgUser -All -Property "DisplayName","UserPrincipalName","Id","AssignedLicenses","Mail","ProxyAddresses","LicenseAssignmentStates"
  }
  $licenseUsersCollectedAtUtc = [datetimeoffset]::UtcNow

  $currentOperation = 'Retrieve the complete Entra group inventory'
  $directoryGroups = @(Invoke-GraphWithRetry {
    Get-MgGroup -All -Property 'id','displayName','description','mail','mailEnabled','securityEnabled','groupTypes','membershipRule','membershipRuleProcessingState','onPremisesSyncEnabled','onPremisesSecurityIdentifier','createdDateTime' -ErrorAction Stop
  })
  $groupsCollectedAtUtc = [datetimeoffset]::UtcNow.ToString('o')
  $directoryGroupRows = @($directoryGroups | ForEach-Object {
    $groupNameCache[[string]$_.Id] = [string]$_.DisplayName
    [pscustomobject][ordered]@{
      GroupId = $_.Id; DisplayName = $_.DisplayName; Description = $_.Description
      Mail = $_.Mail; MailEnabled = $_.MailEnabled; SecurityEnabled = $_.SecurityEnabled
      GroupTypes = (@($_.GroupTypes) -join ';'); MembershipRule = $_.MembershipRule
      MembershipRuleProcessingState = $_.MembershipRuleProcessingState
      OnPremisesSyncEnabled = $_.OnPremisesSyncEnabled
      OnPremisesSecurityIdentifier = $_.OnPremisesSecurityIdentifier
      CreatedDateTime = $_.CreatedDateTime
      CollectedAtUtc = $groupsCollectedAtUtc
    }
  })

  # Sampling: prefer users with group-based licensing
  if ($TopUsers -gt 0) {
    # Legacy sampling must have the same canonical-file protection as MaxItems.
    $global:SmartM365MaxItems = $TopUsers
    $global:SmartM365TestMaxItems = $TopUsers
    $global:SmartM365IsMaxItemsRun = $true
    $groupBased=@(); $directOnly=@()
    foreach ($u in $usersAll) {
      $hasGroup = $false
      foreach ($st in (@($u.LicenseAssignmentStates) | ForEach-Object { $_ })) {
        if ($st.AssignedByGroup) { $hasGroup = $true; break }
      }
      if ($hasGroup) {
        $groupBased += $u
      } elseif ($u.AssignedLicenses -and $u.AssignedLicenses.Count -gt 0) {
        $directOnly += $u
      }
    }
    $users = New-Object System.Collections.Generic.List[object]
    foreach ($u in $groupBased) {
      if ($users.Count -lt $TopUsers) { $users.Add($u) | Out-Null }
    }
    if ($users.Count -lt $TopUsers) {
      foreach ($u in $directOnly) {
        if ($users.Count -lt $TopUsers) { $users.Add($u) | Out-Null } else { break }
      }
    }
    if ($users.Count -eq 0) {
      $users = $usersAll | Select-Object -First $TopUsers
    }
    WriteLog -Message "Users to process (sample): $($users.Count) (of $(@($usersAll).Count))"
  } else {
    $users = $usersAll
    WriteLog -Message "Users to process: $(@($users).Count)"
  }

  # ---------------- Build rows ----------------
  $currentOperation = "Resolve user licenses and service plans"
  WriteLog -Message "Resolving licenses and building rows..."
  $resultsUsers       = New-Object System.Collections.Generic.List[object]
  $assignmentPaths    = [System.Collections.Generic.List[object]]::new()
  $userResolution = @{ UserResolutionFailures = 0; UsersDeletedDuringCollection = 0 }
  $usersDeletedQualification = $null
  $rowsPlansExchange  = New-Object System.Collections.Generic.List[object]
  $servicePlanCatalog = @{}
  # Tenant catalog includes plans in SKUs with no assigned users.
  foreach ($subscribedSku in $subscribedSkus) {
    foreach ($plan in @($subscribedSku.ServicePlans)) {
      $catalogKey = "{0}|{1}" -f $subscribedSku.SkuId, $plan.ServicePlanId
      $servicePlanCatalog[$catalogKey] = [pscustomobject][ordered]@{
        SkuId = $subscribedSku.SkuId; SkuPartNumber = $subscribedSku.SkuPartNumber
        'SKU name' = Get-SkuDisplayName -SkuId $subscribedSku.SkuId -SkuPartNumber $subscribedSku.SkuPartNumber -MapByPart $SkuMapByPart -MapById $SkuMapById
        PlanId = $plan.ServicePlanId; PlanName = $plan.ServicePlanName
        PlanDisplayName = Get-ServiceFriendly -PlanName $plan.ServicePlanName -PlanId $plan.ServicePlanId -ByName $null -ById $SvcMapById
        AppliesTo = $plan.AppliesTo; TenantProvisioningStatus = $plan.ProvisioningStatus
        CollectedAtUtc = $skusCollectedAtUtc
      }
    }
  }
  if ($ServicePlans) {
    $stateRunBaseFileName = Add-SmartM365MaxItemsSuffixToBaseName -BaseFileName 'M365_Licenses_UserServicePlanStates'
    $servicePlanStateBuildingPath = Join-Path -Path $OutputPath -ChildPath ("{0}_{1}.building.csv" -f $stateRunBaseFileName, (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $servicePlanStateWriter = New-LicensesServicePlanStateWriter -Path $servicePlanStateBuildingPath
  }

  $uTotal = ($users | Measure-Object).Count
  $uIndex = 0
  # User/SKU pairs written to the service-plan states, checked against the assignment paths before publication.
  $servicePlanStatePairs = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
  $userSnapshotRefreshes = 0
  # Periodic progress line: the user loop runs for over an hour without other log writes,
  # and the orchestrator reports a job as stalled after 60 silent minutes.
  $userLoopStopwatch = [System.Diagnostics.Stopwatch]::StartNew()
  $userLoopProgressInterval = [TimeSpan]::FromMinutes(10)
  $userLoopNextProgress = $userLoopProgressInterval

  foreach ($u in $users) {
    $uIndex++
    if ($userLoopStopwatch.Elapsed -ge $userLoopNextProgress) {
      $elapsedMinutes = $userLoopStopwatch.Elapsed.TotalMinutes
      $usersPerMinute = if ($elapsedMinutes -gt 0) { ($uIndex - 1) / $elapsedMinutes } else { 0 }
      WriteLog -Message ("License resolution progress: {0:N0}/{1:N0} users; elapsed={2:N1} min; rate={3:N0} users/min; service-plan rows={4:N0}; working set={5:N1} MB." -f ($uIndex - 1), $uTotal, $elapsedMinutes, $usersPerMinute, $servicePlanRowCount, ((Get-Process -Id $PID).WorkingSet64 / 1MB)) 'INFO'
      while ($userLoopNextProgress -le $userLoopStopwatch.Elapsed) { $userLoopNextProgress += $userLoopProgressInterval }
    }
    $pct = if ($uTotal -gt 0) { [math]::Floor(($uIndex * 100.0) / $uTotal) } else { 100 }
    Write-Progress -Activity "Processing users" -Status "[$uIndex/$uTotal] $($u.UserPrincipalName)" -PercentComplete $pct

    $licenseDetailStage = $false
    $assignmentPathCountBefore = $assignmentPaths.Count
    try {
      $upn         = $u.UserPrincipalName
      $displayName = $u.DisplayName
      $uid         = $u.Id
      $primarySmtp = Get-PrimarySmtpAddress -User $u
      # Keep error/disabled paths even when Graph returns no effective license detail.
      foreach ($assignmentPath in @(ConvertTo-LicensesAssignmentPathRows -User $u -CollectedAtUtc $licenseUsersCollectedAtUtc)) {
        $assignmentPaths.Add($assignmentPath)
      }

      # Direct disabled plans per SKU (raw)
      $disabledPlansBySku=@{}
      foreach ($al in (@($u.AssignedLicenses) | ForEach-Object { $_ })) {
        if ($al.SkuId) { $disabledPlansBySku[$al.SkuId]=@($al.DisabledPlans) }
      }

      # License details (Direct + Group)
      $licenseDetailStage = $true
      $licenseDetails = Invoke-GraphWithRetry { Get-MgUserLicenseDetail -UserId $uid -ErrorAction Stop }
      # A license changed since the user list: paths and plans of this user come from one fresh read.
      $snapshot = Resolve-LicensesUserSnapshot -User $u -LicenseDetails @($licenseDetails) `
        -ReadUser { Invoke-GraphWithRetry { Get-MgUser -UserId $uid -Property "DisplayName","UserPrincipalName","Id","AssignedLicenses","Mail","ProxyAddresses","LicenseAssignmentStates" -ErrorAction Stop } } `
        -ReadLicenseDetails { Invoke-GraphWithRetry { Get-MgUserLicenseDetail -UserId $uid -ErrorAction Stop } }
      $licenseDetailStage = $false
      if ($snapshot.Refreshed) {
        $userSnapshotRefreshes++
        $u = $snapshot.User
        $licenseDetails = $snapshot.LicenseDetails
        while ($assignmentPaths.Count -gt $assignmentPathCountBefore) { $assignmentPaths.RemoveAt($assignmentPaths.Count - 1) }
        foreach ($assignmentPath in @(ConvertTo-LicensesAssignmentPathRows -User $u -CollectedAtUtc ([datetimeoffset]::UtcNow))) { $assignmentPaths.Add($assignmentPath) }
        $disabledPlansBySku = @{}
        foreach ($al in (@($u.AssignedLicenses) | ForEach-Object { $_ })) {
          if ($al.SkuId) { $disabledPlansBySku[$al.SkuId] = @($al.DisabledPlans) }
        }
        WriteLog -Message ("License assignment of user {0} changed during collection (SKU {1}); assignment paths and service plans use one fresh read." -f $uid, ($snapshot.UncoveredSkuIds -join ',')) 'WARNING'
      }
      if (-not $licenseDetails -or $licenseDetails.Count -eq 0) { continue }

      # SKU names
      $skuDisplayById=@{}; $skuPartById=@{}
      foreach ($ld in $licenseDetails) {
        $sku = $ld.SkuId
        $pn  = if ($tenantSkuMap.ContainsKey($sku)) { $tenantSkuMap[$sku].PartNumber } else { $ld.SkuPartNumber }
        $skuPartById[$sku]=$pn
        if (-not $skuDisplayById.ContainsKey($sku)) {
          $skuDisplayById[$sku] = Get-SkuDisplayName -SkuId $sku -SkuPartNumber $pn -MapByPart $SkuMapByPart -MapById $SkuMapById
        }
      }

      # For each SKU
      $statesAll = @($u.LicenseAssignmentStates)
      foreach ($ld in $licenseDetails) {
        $skuId = $ld.SkuId

        # Source + group names (for Users CSV)
        $states   = @($statesAll | Where-Object { $_.SkuId -eq $skuId })
        $groupIds = @($states | Where-Object { $_.AssignedByGroup } | Select-Object -ExpandProperty AssignedByGroup -Unique)
        $groupNames = @()
        foreach ($gid in $groupIds) {
          $name = Get-GroupNameCached -GroupId $gid
          if ($name) { $groupNames += $name }
          $skuGuid = To-GuidOrNull $skuId
          if ($skuGuid -and $gid) { Add-GroupAgg -GroupId $gid -SkuId $skuGuid -UserId $uid }
        }
        $hasDirectState = (@($states | Where-Object { -not $_.AssignedByGroup }).Count -gt 0)

        function Add-UsersRow {
          param([string]$SourceVal,[string]$GroupName,[bool]$HasBoth)
          $groupField = if ($GroupName) { $GroupName } else { "" }
          $groupCount = if ($GroupName) { 1 } else { 0 }
          $rowUsers = [ordered]@{
            "Id"                  = "$uid-$skuId"
            "User principal name" = $upn
            "primarysmtp"         = $primarySmtp
            "Display name"        = $displayName
            "UserId"              = $uid
            "SkuId"               = $skuId
            "SkuPartNumber"       = $skuPartById[$skuId]
            "SKU name"            = $skuDisplayById[$skuId]
            "Source"              = $SourceVal
            "GroupsAssigningSku"  = $groupField
            "GroupCountForSku"    = $groupCount
            "HasDirectAndGroup"   = $HasBoth
          }
          foreach ($k in @($rowUsers.Keys)) {
            if ($rowUsers[$k] -is [string]) {
              $rowUsers[$k] = $rowUsers[$k] -replace "`r`n|`n|`r"," "
              $rowUsers[$k] = $rowUsers[$k] -replace '"',"'" 
            }
          }
          $resultsUsers.Add([PSCustomObject]$rowUsers) | Out-Null
        }

        # Row-splitting for Users CSV
        if ($hasDirectState -and $groupNames.Count -gt 0) {
          Add-UsersRow -SourceVal "Direct" -GroupName $null -HasBoth $true
          foreach ($gname in $groupNames) { Add-UsersRow -SourceVal "Group" -GroupName $gname -HasBoth $true }
        } elseif ($hasDirectState) {
          Add-UsersRow -SourceVal "Direct" -GroupName $null -HasBoth $false
        } elseif ($groupNames.Count -gt 0) {
          foreach ($gname in $groupNames) { Add-UsersRow -SourceVal "Group" -GroupName $gname -HasBoth $false }
        } else {
          Add-UsersRow -SourceVal "Unknown" -GroupName $null -HasBoth $false
        }

        # Compact user service-plan state fact and normalized service-plan catalog
        if ($ServicePlans) {
          $disabledIds = if ($disabledPlansBySku.ContainsKey($skuId)) { $disabledPlansBySku[$skuId] } else { @() }
          [void]$servicePlanStatePairs.Add(('{0}|{1}' -f $uid, $skuId))
          foreach ($sp in $ld.ServicePlans) {
            $planDisplayName = Get-ServiceFriendly -PlanName $sp.ServicePlanName -PlanId $sp.ServicePlanId -ByName $null -ById $SvcMapById
            $isEnabled = (-not ($disabledIds -contains $sp.ServicePlanId))

            $servicePlanRowCount++
            Write-LicensesServicePlanStateRow `
              -Writer $servicePlanStateWriter `
              -TenantKey $global:SmartM365TenantKey `
              -UserId ([string]$uid) `
              -SkuId ([string]$skuId) `
              -PlanId ([string]$sp.ServicePlanId) `
              -StateCode (Get-ServicePlanStateCode -IsEnabled $isEnabled -PlanStatus $sp.ProvisioningStatus) `
              -RowNumber $servicePlanRowCount

            $catalogKey = "{0}|{1}" -f $skuId, $sp.ServicePlanId
            if (-not $servicePlanCatalog.ContainsKey($catalogKey)) {
              $servicePlanCatalog[$catalogKey] = [PSCustomObject][ordered]@{
                "SkuId"           = $skuId
                "SkuPartNumber"   = $skuPartById[$skuId]
                "SKU name"        = $skuDisplayById[$skuId]
                "PlanId"          = $sp.ServicePlanId
                "PlanName"        = $sp.ServicePlanName
                "PlanDisplayName" = $planDisplayName
                "AppliesTo"       = $null
                "TenantProvisioningStatus" = $null
                "CollectedAtUtc"  = $licenseUsersCollectedAtUtc.ToString('o')
              }
            }

            if ($sp.ServicePlanName -like '*EXCHANGE*' -and $skuPartById[$skuId] -like '*SPE*') {
              $rowPlanExchange = [ordered]@{
                "Id"                  = "$uid-$skuId-$($sp.ServicePlanId)"
                "User principal name" = $upn
                "primarysmtp"         = $primarySmtp
                "Display name"        = $displayName
                "UserId"              = $uid
                "SkuId"               = $skuId
                "SkuPartNumber"       = $skuPartById[$skuId]
                "SKU name"            = $skuDisplayById[$skuId]
                "PlanId"              = $sp.ServicePlanId
                "PlanName"            = $sp.ServicePlanName
                "PlanDisplayName"     = $planDisplayName
                "IsEnabled"           = $isEnabled
                "PlanStatus"          = $sp.ProvisioningStatus
              }
              foreach ($k in @($rowPlanExchange.Keys)) {
                if ($rowPlanExchange[$k] -is [string]) {
                  $rowPlanExchange[$k] = $rowPlanExchange[$k] -replace "`r`n|`n|`r"," "
                  $rowPlanExchange[$k] = $rowPlanExchange[$k] -replace '"',"'"
                }
              }
              $rowsPlansExchange.Add([PSCustomObject]$rowPlanExchange) | Out-Null
            }
          }
        }
      }
    } catch {
      if ($_.Exception.Data['SmartM365FatalServicePlanStateWrite']) { throw }
      $disposition = Register-LicensesUserFailure -ErrorRecord $_ -UserId ([string]$u.Id) -LicenseDetailStage $licenseDetailStage `
        -AssignmentPaths $assignmentPaths -AssignmentPathCountBefore $assignmentPathCountBefore -State $userResolution
      if ($disposition -ne 'Deleted') { WriteLog -Message "Error processing user $($u.UserPrincipalName): $_" "ERROR" }
    }
  }
  if ($servicePlanStateWriter) {
    Close-LicensesServicePlanStateWriter -Writer $servicePlanStateWriter
    $servicePlanStateWriter = $null
    $stateBuildingFile = Get-Item -LiteralPath $servicePlanStateBuildingPath -ErrorAction Stop
    WriteLog -Message ("Disk-backed compact service-plan source completed: Rows={0:N0}; Size={1:N1} MB; WorkingSet={2:N1} MB." -f $servicePlanRowCount, ($stateBuildingFile.Length / 1MB), ((Get-Process -Id $PID).WorkingSet64 / 1MB)) 'INFO'
  }
  Write-Progress -Activity "Processing users" -Completed -Status "Done"
  $usersDeletedQualification = Assert-LicensesUserResolution -State $userResolution -ListedUsers $uTotal `
    -MaxDeletedCount ([int](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LicenseDeletedUsersMaxCount' -DefaultValue 100)) `
    -MaxDeletedPercent ([double](Get-ScriptLocalConfigValue -Config $ScriptLocalConfig -Name 'LicenseDeletedUsersMaxPercent' -DefaultValue 1))
  if ($usersDeletedQualification) {
    try { Add-SmartM365SourceRunNote -Message ('{0}: users deleted from the directory during collection are excluded from the licensing CSVs.' -f $usersDeletedQualification) }
    catch { WriteLog -Message ("Deleted-user note could not be added to the run state: {0}" -f $_.Exception.Message) 'WARNING' }
  }

  if ($userSnapshotRefreshes -gt 0) { WriteLog -Message ("Users whose license assignment changed during collection and were read again: {0}." -f $userSnapshotRefreshes) 'WARNING' }
  $currentOperation = 'Check license assignment paths against user service-plan states'
  Assert-LicensesPlanStateCoverage -AssignmentPaths $assignmentPaths -PlanStatePairs $servicePlanStatePairs

  $currentOperation = 'Export immutable license assignment paths'
  Assert-SmartM365CsvDataCompleteness -Data $directoryGroupRows -BaseFileName 'M365_EntraGroups_All' `
    -Columns @('GroupId','DisplayName','GroupTypes','SecurityEnabled')
  $pathBaseName = Add-SmartM365MaxItemsSuffixToBaseName -BaseFileName 'M365_Licenses_AssignmentPaths'
  Export-SmartM365Csv -Data $assignmentPaths.ToArray() `
    -Columns @('UserId','SkuId','AssignedByGroupId','AssignmentRoute','AssignmentState','AssignmentError','DisabledPlanIds','LastUpdatedDateTime','CollectedAtUtc') `
    -TimestampedPath (Join-Path $OutputPath ("{0}_{1}.csv" -f $pathBaseName, (Get-Date -Format 'yyyyMMdd_HHmmss'))) `
    -LatestPath (Join-Path $LatestCsvFolderPath "$pathBaseName.csv") -NoWeeklyHistory | Out-Null

  $groupBaseName = Add-SmartM365MaxItemsSuffixToBaseName -BaseFileName 'M365_EntraGroups_All'
  Export-SmartM365Csv -Data $directoryGroupRows `
    -Columns @('GroupId','DisplayName','Description','Mail','MailEnabled','SecurityEnabled','GroupTypes','MembershipRule','MembershipRuleProcessingState','OnPremisesSyncEnabled','OnPremisesSecurityIdentifier','CreatedDateTime','CollectedAtUtc') `
    -TimestampedPath (Join-Path $OutputPath ("{0}_{1}.csv" -f $groupBaseName, (Get-Date -Format 'yyyyMMdd_HHmmss'))) `
    -LatestPath (Join-Path $LatestCsvFolderPath "$groupBaseName.csv") -NoWeeklyHistory | Out-Null

  # ---------------- Export Users ----------------
  $currentOperation = "Export user license CSV"
  if (-not $resultsUsers -or $resultsUsers.Count -eq 0) {
    Write-Warning "No user license rows produced."
    $emptyUsersBaseName = Add-SmartM365MaxItemsSuffixToBaseName -BaseFileName 'M365_Licenses_Users'
    Export-SmartM365Csv -Data @() `
      -Columns @('Id','User principal name','primarysmtp','Display name','UserId','SkuId','SkuPartNumber','SKU name','Source','GroupsAssigningSku','GroupCountForSku','HasDirectAndGroup') `
      -TimestampedPath (Join-Path $OutputPath ("{0}_{1}.csv" -f $emptyUsersBaseName, (Get-Date -Format 'yyyyMMdd_HHmmss'))) `
      -LatestPath (Join-Path $LatestCsvFolderPath "$emptyUsersBaseName.csv") -NoWeeklyHistory | Out-Null
    WriteLog -Message 'Successful empty effective-license snapshot published; older assignments are not reused.'
  } else {
    Write-Host ""
    Write-Host "--- Export CSV (Licenses - Users) ---"
$BaseFileName = "M365_Licenses_Users"
    ExportAndCopyCsvFromConvert -BaseFileName $BaseFileName `
      -OutputPath $OutputPath `
      -GlobalPath $LatestCsvFolderPath `
      -Data $resultsUsers -Encoding "UTF8" -NoTypeInformation -Delimiter "," -SkipWeeklyHistory
  }

  # ---------------- Export compact ServicePlans state fact + catalog ----------------
  $currentOperation = "Export service plan CSV"
  if ($ServicePlans) {
    $catalogRows = @($servicePlanCatalog.Values | Sort-Object SkuPartNumber, PlanName, PlanId)
    $catalogBaseName = Add-SmartM365MaxItemsSuffixToBaseName -BaseFileName 'M365_Licenses_ServicePlans_Catalog'
    Export-SmartM365Csv -Data $catalogRows `
      -Columns @('SkuId','SkuPartNumber','SKU name','PlanId','PlanName','PlanDisplayName','AppliesTo','TenantProvisioningStatus','CollectedAtUtc') `
      -TimestampedPath (Join-Path $OutputPath ("{0}_{1}.csv" -f $catalogBaseName, (Get-Date -Format 'yyyyMMdd_HHmmss'))) `
      -LatestPath (Join-Path $LatestCsvFolderPath "$catalogBaseName.csv") -NoWeeklyHistory | Out-Null
    if ($servicePlanRowCount -gt 0) {
      Write-Host ""
      Write-Host "--- Export CSV (User ServicePlan States - Compact) ---"
      $statePublication = Publish-LicensesServicePlanStateCsvFile `
        -BuildingPath $servicePlanStateBuildingPath `
        -ExpectedRows $servicePlanRowCount `
        -CurrentOutputPath $OutputPath `
        -LatestOutputPath $LatestCsvFolderPath
      $servicePlanStateLatestPath = [string]$statePublication.PublishedPath

      if ($rowsPlansExchange.Count -gt 0) {
        Write-Host ""
        Write-Host "--- Export CSV (ServicePlans - Exchange Online) ---"
        $BaseFileName = "M365_Licenses_ServicePlans"
        ExportAndCopyCsvFromConvert -BaseFileName $BaseFileName `
          -OutputPath $OutputPath `
          -GlobalPath $LatestCsvFolderPath `
          -Data $rowsPlansExchange -Encoding "UTF8" -NoTypeInformation -Delimiter "," -SkipWeeklyHistory
        WriteLog -Message ("ServicePlans filtered CSV exported: {0} rows (PlanName contains EXCHANGE + SkuPartNumber contains SPE)." -f $rowsPlansExchange.Count)
      } else {
        Write-Host "No ServicePlans rows matching PlanName containing 'EXCHANGE' and SkuPartNumber containing 'SPE'."
        WriteLog -Message "No ServicePlans rows matching PlanName containing 'EXCHANGE' and SkuPartNumber containing 'SPE'."
      }

      if (-not (Test-SmartM365MaxItemsMode)) {
        $stateLatestPath = Join-Path -Path $LatestCsvFolderPath -ChildPath "M365_Licenses_UserServicePlanStates.csv"
        $catalogLatestPath = Join-Path -Path $LatestCsvFolderPath -ChildPath "M365_Licenses_ServicePlans_Catalog.csv"
        $publishedThisRun = $global:csvGeneratedPaths -and
          $global:csvGeneratedPaths.Contains($stateLatestPath) -and
          $global:csvGeneratedPaths.Contains($catalogLatestPath)
        if (-not $publishedThisRun -or -not (Test-Path -LiteralPath $stateLatestPath) -or -not (Test-Path -LiteralPath $catalogLatestPath)) {
          throw "Compact ServicePlans state and catalog CSV publication must succeed in the current run before retiring the legacy detailed CSV."
        }
      }

      Remove-LegacyDetailedServicePlansExport -CurrentOutputPath $OutputPath -LatestOutputPath $LatestCsvFolderPath
    } else {
      # A successful empty current state must replace, not reuse, an older state CSV.
      $statePublication = Publish-LicensesServicePlanStateCsvFile -BuildingPath $servicePlanStateBuildingPath `
        -ExpectedRows 0 -CurrentOutputPath $OutputPath -LatestOutputPath $LatestCsvFolderPath
      $servicePlanStateLatestPath = [string]$statePublication.PublishedPath
      Write-Warning "No ServicePlans rows produced."
      WriteLog -Message "No ServicePlans rows to export."
    }
  }
  # ---------------- Export Tenant ----------------
  $currentOperation = "Export tenant license CSV"
  $tenantRows = New-Object System.Collections.Generic.List[object]
  foreach ($kvp in $tenantSkuMap.GetEnumerator()) {
    $tenantRows.Add([PSCustomObject]@{
      "Id"                   = "$($kvp.Key)"
      "TenantSkuDisplayName" = Get-SkuDisplayName -SkuId $kvp.Key -SkuPartNumber $kvp.Value.PartNumber -MapByPart $SkuMapByPart -MapById $SkuMapById
      "TenantSkuPartNumber"  = $kvp.Value.PartNumber
      "TenantPrepaidEnabled" = $kvp.Value.PrepaidEnabled
      "TenantConsumedUnits"  = $kvp.Value.ConsumedUnits
      "TenantPrepaidWarning" = $kvp.Value.PrepaidWarning
      "TenantPrepaidSuspended" = $kvp.Value.PrepaidSuspended
      "TenantPrepaidLockedOut" = $kvp.Value.PrepaidLockedOut
      "CapabilityStatus" = $kvp.Value.CapabilityStatus
      "AppliesTo" = $kvp.Value.AppliesTo
      "SubscriptionIds" = $kvp.Value.SubscriptionIds
      "CollectedAtUtc" = $skusCollectedAtUtc
    }) | Out-Null
  }
  if ($tenantRows.Count -gt 0) {
    Write-Host ""
    Write-Host "--- Export CSV (Licenses - Tenant) ---"
$BaseFileName = "M365_Licenses_Tenant"
    ExportAndCopyCsvFromConvert -BaseFileName $BaseFileName `
      -OutputPath $OutputPath `
      -GlobalPath $LatestCsvFolderPath `
      -Data $tenantRows -Encoding "UTF8" -NoTypeInformation -Delimiter "," -SkipWeeklyHistory
  }

  # ---------------- Export Groups ----------------
  $currentOperation = "Export group license CSV"
  $groupRows = New-Object System.Collections.Generic.List[object]
  foreach ($kvp in $groupAgg.GetEnumerator()) {
    $gid = $kvp.Key; $g = $kvp.Value
    $skuIds   = @($g.SkuIds)
    $skuParts = @()
    $skuNames = @()
    foreach ($sid in $skuIds) {
      $pn = if ($tenantSkuMap.ContainsKey($sid)) { $tenantSkuMap[$sid].PartNumber } else { "" }
      $skuParts += $pn
      $skuNames += (Get-SkuDisplayName -SkuId $sid -SkuPartNumber $pn -MapByPart $SkuMapByPart -MapById $SkuMapById)
    }
    $groupRows.Add([PSCustomObject]@{
      "Id"               = "$gid"
      "GroupId"          = $gid
      "GroupDisplayName" = $g.DisplayName
      "UsersCount"       = $g.UserIds.Count
      "DistinctSkuCount" = $skuIds.Count
      "SkuPartNumbers"   = ($skuParts | Where-Object { $_ } | Sort-Object -Unique) -join "; "
      "SKU names"        = ($skuNames | Where-Object { $_ } | Sort-Object -Unique) -join "; "
    }) | Out-Null
  }
  if ($groupRows.Count -gt 0) {
    Write-Host ""
    Write-Host "--- Export CSV (Licenses - Groups) ---"
$BaseFileName = "M365_Licenses_Groups"
    ExportAndCopyCsvFromConvert -BaseFileName $BaseFileName `
      -OutputPath $OutputPath `
      -GlobalPath $LatestCsvFolderPath `
      -Data $groupRows -Encoding "UTF8" -NoTypeInformation -Delimiter "," -SkipWeeklyHistory
  } else {
    Write-Host "No groups with license assignments discovered during this run."
  }

  if ($ServicePlans -and $servicePlanRowCount -gt 0) {
    $currentOperation = "Publish consolidated Licensing WeeklyHistory"
    Publish-LicensesWeeklyHistory `
      -ServicePlanStateCsvPath $servicePlanStateLatestPath `
      -ExpectedServicePlanRows $servicePlanRowCount `
      -CurrentOutputPath $OutputPath `
      -LatestOutputPath $LatestCsvFolderPath
  }

  # ---------------- Disconnect / Cleanup ----------------
  $usersProcessedCount = if ($null -eq $users) { 0 } else { [int]$users.Count }
  $userLicenseRowCount = $resultsUsers.Count
  $tenantSkuRowCount = $tenantRows.Count
  $groupRowCount = $groupRows.Count

  # Published before the receipt completes so its CSVs are recorded as optional outputs of this run.
  $licenseRunReport = $null
  if ($MaxItems -eq 0 -and $TopUsers -eq 0 -and -not (Test-SmartM365MaxItemsMode)) {
    $currentOperation = 'Publish license report'
    $licenseRunReport = Publish-LicensesRunReport -Folder $LatestCsvFolderPath -TenantKey $global:SmartM365TenantKey -CollectedAtUtc $skusCollectedAtUtc `
      -TenantRows $tenantRows.ToArray() -ForceAdCsvAnalysis:$ForceAdCsvAnalysis
  }

  $currentOperation = 'Complete licensing source receipt'
  Set-SmartM365CmdbSourceScope -CompleteScope ($MaxItems -eq 0 -and $TopUsers -eq 0) -Scope 'CMDB:skus,license_paths,plans,user_plans,groups' `
    -Qualifications @($usersDeletedQualification | Where-Object { $_ })
  try {
    $completedReceiptPath = Complete-SmartM365CmdbSourceReceipt -Status 'Completed'
    if (-not $completedReceiptPath -or -not (Test-Path -LiteralPath $completedReceiptPath -PathType Leaf)) {
      throw 'Licensing source receipt was not written.'
    }
    $completedReceipt = Get-Content -LiteralPath $completedReceiptPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    if ([string]$completedReceipt.Status -ne 'Completed' -or [bool]$completedReceipt.IsPartialInventory -or
        -not [bool]$completedReceipt.ConsumerScopeQualified) {
      throw ("Licensing source receipt is not qualified: {0}. {1}" -f $completedReceipt.Status, $completedReceipt.Error)
    }
  }
  catch { throw ("Licensing source receipt could not be completed; summary email was not sent: {0}" -f $_.Exception.Message) }
  if ($licenseRunReport -and $licenseRunReport.Published -and $licenseRunReport.PSObject.Properties['UploadDeferred']) {
    $currentOperation = 'Upload promoted license report'
    $licenseRunReport = Invoke-LicensesReportUpload -Result $licenseRunReport -ReportPaths $licenseRunReport.ReportPaths -SkuPaths $licenseRunReport.SkuPaths
  }

  $currentOperation = 'Send focused license summary email'
  if ($licenseRunReport -and $licenseRunReport.Published -and $licenseRunReport.UploadSatisfied) {
    [void](Send-LicensesFocusedSummaryEmail -CsvFolderPath $LatestCsvFolderPath -ExpectedTenantKey $global:SmartM365TenantKey -MailStatePath $licenseSummaryMailStatePath -ForceLicenseSummaryEmail:$ForceLicenseSummaryEmail)
  }
  else { WriteLog -Message 'Focused license summary email not sent: the license report was not published and uploaded in this run.' 'WARNING' }

  if ($connectedGraphInThisRun) {
    $currentOperation = "Disconnect Microsoft Graph"
    Write-Host ""
    Write-Host "--- Disconnect Cloud Services ---"
    try {
      Disconnect-SmartM365CloudSession -ExchangeOnline $false -Graph $true
    }
    catch {
      WriteLog -Message ("Microsoft Graph disconnect cleanup did not complete: {0}" -f $_.Exception.Message) "WARN"
    }
  }

  $currentOperation = "Apply retention cleanup"
  try {
    Remove-SmartM365TimestampedFilesOlderThan -FolderPath $OutputPath -FilePattern '*.csv' -RetentionDays 7 -RequireCurrentRunPublication -LogFile $global:logTextFile
  }
  catch {
    WriteLog -Message ("CSV retention cleanup failed: {0}" -f $_.Exception.Message) "WARN"
  }
  try {
    RemoveOldFiles -Path $global:LogPath -Filter "*.log" -KeepCount $global:RetentionMaxLogs -LogFile $global:logTextFile
  }
  catch {
    WriteLog -Message ("Log retention cleanup failed: {0}" -f $_.Exception.Message) "WARN"
  }

  $currentOperation = "Send Teams completion notification"
  Send-LicensesInventorySuccessNotification `
    -UsersProcessed $usersProcessedCount `
    -UserLicenseRows $userLicenseRowCount `
    -ServicePlanRows $servicePlanRowCount `
    -TenantSkuRows $tenantSkuRowCount `
    -GroupRows $groupRowCount `
    -UsersDeletedDuringCollection ([int]$userResolution.UsersDeletedDuringCollection) `
    -OutputPath $OutputPath

  WriteLog -Message "$TaskName completed."
  try { Stop-Transcript | Out-Null; try { $smartM365TranscriptPath = $null; $smartM365TranscriptVariable = Get-Variable -Name logTranscriptFile -Scope Global -ErrorAction SilentlyContinue; if ($smartM365TranscriptVariable -and $smartM365TranscriptVariable.Value) { $smartM365TranscriptPath = $smartM365TranscriptVariable.Value } else { $smartM365TranscriptVariable = Get-Variable -Name LogTranscriptFile -Scope Global -ErrorAction SilentlyContinue; if ($smartM365TranscriptVariable -and $smartM365TranscriptVariable.Value) { $smartM365TranscriptPath = $smartM365TranscriptVariable.Value } }; if ($smartM365TranscriptPath) { Update-SmartM365TimestampedTranscript -Path $smartM365TranscriptPath } } catch {} } catch {}
  Complete-SmartM365ExecutionContext -Status Auto
  $runFinalized = $true
}
catch [System.Management.Automation.PipelineStoppedException] {
  throw
}
catch {
  if ($servicePlanStateWriter) {
    try { Close-LicensesServicePlanStateWriter -Writer $servicePlanStateWriter } catch {}
    $servicePlanStateWriter = $null
  }
  $globalError = $_
  WriteLog -Message ("Global error in M365 licenses inventory: {0}" -f $globalError) "ERROR"
  Write-Host "A global error occurred. Check the log file for details." -ForegroundColor Red
  Send-LicensesInventoryErrorNotification -ErrorRecord $globalError -Operation $currentOperation -OutputPath $OutputPath

  # -------- Global error email notification --------
  try {
    $title = "M365 licenses inventory - ERROR"
    $msg   = @"
An error occurred in script $($MyInvocation.MyCommand.Name) on $(Get-Date -Format "yyyy-MM-dd HH:mm:ss").

Error message:
$($globalError.Exception.Message)

See attached log file for details:
$($global:logTextFile)
"@

    $bodyHtml = NewSimpleEmailBody -Title $title -Message $msg

    $attachments = @()
    if ($global:logTextFile -and (Test-Path $global:logTextFile)) {
      $attachments = @($global:logTextFile)
    }

    Send-SmartM365Mail -Subject $title -BodyHtml $bodyHtml -Attachments $attachments -SendMailMode Graph -HighPriority -MailPurpose Error
  } catch {
    WriteLog -Message ("Failed to send global error notification email: {0}" -f $_) "ERROR"
  }

  try {
    if ($connectedGraphInThisRun) {
      Disconnect-SmartM365CloudSession -ExchangeOnline $false -Graph $true
    }
  } catch {
    WriteLog -Message ("Failed to disconnect Microsoft Graph after error: {0}" -f $_.Exception.Message) "WARNING"
  }

  try { Stop-Transcript | Out-Null; try { $smartM365TranscriptPath = $null; $smartM365TranscriptVariable = Get-Variable -Name logTranscriptFile -Scope Global -ErrorAction SilentlyContinue; if ($smartM365TranscriptVariable -and $smartM365TranscriptVariable.Value) { $smartM365TranscriptPath = $smartM365TranscriptVariable.Value } else { $smartM365TranscriptVariable = Get-Variable -Name LogTranscriptFile -Scope Global -ErrorAction SilentlyContinue; if ($smartM365TranscriptVariable -and $smartM365TranscriptVariable.Value) { $smartM365TranscriptPath = $smartM365TranscriptVariable.Value } }; if ($smartM365TranscriptPath) { Update-SmartM365TimestampedTranscript -Path $smartM365TranscriptPath } } catch {} } catch {}
  Complete-SmartM365ExecutionContext -Status Auto
  $runFinalized = $true
  throw
}
finally {
  $smartM365RunGuard.InCleanup = $true
  if (-not $runFinalized) {
    Disable-SmartM365InterruptedPublication -State $smartM365RunGuard
    # Ctrl+C bypasses the normal completion path. Keep published CSVs intact,
    # but close local resources and invalidate the in-progress source receipt.
    if ($servicePlanStateWriter) {
      try { Close-LicensesServicePlanStateWriter -Writer $servicePlanStateWriter } catch {}
      $servicePlanStateWriter = $null
    }
    if ($inventoryEnvironmentInitialized) {
      try { WriteLog -Message ("Licenses inventory interrupted during: {0}" -f $currentOperation) -Level ERROR } catch {}
    }
    try { Complete-SmartM365CmdbSourceReceipt -Status 'Failed' -ErrorCount 1 | Out-Null } catch {}
    if ($connectedGraphInThisRun) {
      try { Disconnect-SmartM365CloudSession -ExchangeOnline $false -Graph $true } catch {}
    }
    if ($transcriptStarted) {
      try { Stop-Transcript | Out-Null } catch {}
      if ($global:logTranscriptFile) {
        try { Update-SmartM365TimestampedTranscript -Path $global:logTranscriptFile } catch {}
      }
    }
    if ($inventoryEnvironmentInitialized) {
      try { Write-SmartM365CompletionBanner -Status Failed -ClosedTranscriptPath ([string]$global:logTranscriptFile) -Force } catch {}
    }
    [Environment]::ExitCode = 130
  }
}

  $smartM365RunGuard.ReachedTerminal=$true
  $smartM365RunGuard.ReturnedNormally=$true
} catch {
  if ($_.Exception -isnot [Management.Automation.PipelineStoppedException] -and $_.Exception -isnot [OperationCanceledException]) { $smartM365RunGuard.ErrorRecord = $_ }
  throw
} finally {
  Complete-SmartM365InventoryRun -State $smartM365RunGuard
  if($smartM365RunGuard.ExitCode -eq 130){exit 130}
}
if ($smartM365RunGuard.ExitCode -ne 0) { exit $smartM365RunGuard.ExitCode }

# SIG # Begin signature block
# MIIfPQYJKoZIhvcNAQcCoIIfLjCCHyoCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBO83zwylZ3gPDc
# vtXm2vCivX/g20nEozq+ECGEe7/uYKCCGNgwggS9MIIDJaADAgECAhAebu87xzjh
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
# AYI3AgELMQ4wDAYKKwYBBAGCNwIBFTAvBgkqhkiG9w0BCQQxIgQgFybXTchpNcqV
# NfxtsRQBzlRrZ5WWK/v1/YFhAJP1mSUwDQYJKoZIhvcNAQEBBQAEggGAZ7sxLim2
# 1Xm/ca2jk4ggiOutCcrSMta6mqNfh1kKrn7OCCHlWJxdqkwkApbyLHuaEMXy22DE
# iqMrA9lUGDKhA2kcZRvekuyuKSO/LmleWBimBYUFdwqFdLhpbjikST94FBuiHUBO
# eSe3GyfpRNu4p90zp8s89dQ+XmhRvYyLE8u7H4OXdWHC5K+Po5UjmJuKRvZqSO2V
# wY4g3m4TXdJbzFwwtkWo3HTTYf2Gbn03VgX0o2C6GlmKpRdnyKeDk1rjTKTcQdse
# LFRzTMnRJCxvCqdOAxbT06PrXSJxLPTcnqyoYL5iR84CLtsI5YnhkByjGLwQx5hV
# P333yyeHUuQq4Q/+WX3exVzgatT7ti+WWjDQ8XfZNdG5WAYPdfgJEubRY3VdzaGC
# ZdYK7wpHLNK69yRyeLl9tI2ygsM8KUl5GZxE6UbYTX3RnL/wwv7DQ1vxYnomONOi
# zGaE4V2rmZukfkBNTk/bJc3SZPfHPnOok3XRAzPg6kddrCVZtKF/Ct0XoYIDIzCC
# Ax8GCSqGSIb3DQEJBjGCAxAwggMMAgEBMGowVTELMAkGA1UEBhMCR0IxGDAWBgNV
# BAoTD1NlY3RpZ28gTGltaXRlZDEsMCoGA1UEAxMjU2VjdGlnbyBQdWJsaWMgVGlt
# ZSBTdGFtcGluZyBDQSBSNDECEQDnTvJVsFBP+tum3/f8i6MVMA0GCWCGSAFlAwQC
# AgUAoHkwGAYJKoZIhvcNAQkDMQsGCSqGSIb3DQEHATAcBgkqhkiG9w0BCQUxDxcN
# MjYxMTE5MDgzNTA1WjA/BgkqhkiG9w0BCQQxMgQwNk1VOpc2VqUifZt6y0FwXqZD
# qDRBobEk7lhNxjI6irznh4RlpBfLYQUcnl+1C2O3MA0GCSqGSIb3DQEBAQUABIIC
# AItDSbsrdmX1/3EtEitOUk1MLrJQa17DaVoYZ2XAlgjMVgZsl99Wi8gnlQMdMVJi
# fLDNY+mUlm8Wy+oBWh/DTuv99uDTg8s7p/Nqea14cCp21fYJmi+ZtLzwDjTxduoT
# kzYav6z2GDCRoMh96Ry2mlhf4R/WROABKnqgJ8u4p8HKDLz54UfYe8fIaOD332q5
# 8yfJ1u+kRxcsWCgMB92oDM+EfdxgH+AqhLjixwtSc2PcHStYy+h34C7EUja4NKC+
# FIHIGVYRGxqVCZW8zGo5eV5ZrE96WZ3fWkXyDcURftoh7Qwz2oTdCFzFWhgxAkEs
# 1HGRw15g5q6woIzf/hqfEj8ihFbC0iYUxpWVGD3PSGEUf5F7iers39MDPvStlzLx
# pdv03kduwFzvLljgLYmIJFEDKI0Unk4M1m+q+B2ihZ1IwHEX48C7o4DMg6gQV5Tz
# +i3R+B8R2D7iVvTcGNDAK6R+amHQDlo3e+7AffNCPlKibWqyU9kio0lmLoX9V/aY
# KBIDfCBoNadLIHDinUzq/K9gu6ETvGF4JwCvP3JW5/mzLQ+VMZFSDR4vl2kvlPg+
# cFlShKt7Pn0QvAA2MUbQBFymWCjKF/MZkwGNIFX1mIPPjlHAmx6VIkVroGYc6o2p
# LUX0IjrMKiopCEhkBERzpfo1VtSJHtTUJ0RwCt5Dd7B+
# SIG # End signature block
