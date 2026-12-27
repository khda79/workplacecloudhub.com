<#
.SYNOPSIS
Offline regression tests for discovered application catalog identity and coverage.
.DESCRIPTION
Loads the actual collector helpers through AST. Graph responses, relation pages
and log sinks are synthetic; no authentication, tenant config or CSV publication.
.VERSION
1.2.0
#>
[CmdletBinding()]
param()
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
# Collector functions call exported Core helpers (Graph error classification, export download), as in production.
Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules/SmartM365.Core/SmartM365.Core.psd1') -MinimumVersion '1.0.99' -Force -Global -WarningAction SilentlyContinue
$sourcePath = Join-Path (Split-Path $PSScriptRoot -Parent) 'SmartInventory/M365Inventory/IntuneInventory/Applications/SmartM365-Intune-DiscoveredApps-Inventory.ps1'
$tokens = $null; $parseErrors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile($sourcePath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw ($parseErrors | Out-String) }
foreach ($name in @('Get-ShortGraphErrorMessage','Get-DiscoveredAppsGraphHttpErrorMessage','Get-GraphRetryDelaySeconds',
    'Invoke-GraphPagedRequest','ConvertTo-DiscoveredAppsCatalogSnapshot','Get-DiscoveredAppsStableCatalog',
    'Assert-DiscoveredAppsCatalogRelationScope','Get-DiscoveredAppsValidatedDeviceIds','Get-DiscoveredAppsStableDeviceIds',
    'Get-DiscoveredAppDeviceRelationBatchMap','ConvertTo-DiscoveredAppsAppDeviceRelationRecord','Update-DiscoveredAppsSummaryDeviceCounts',
    'Assert-DiscoveredAppsVerifiedFreshCheckpoint')) {
    $node = $ast.Find({param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name}, $true)
    if ($null -eq $node) { throw "Missing collector helper: $name" }
    Invoke-Expression $node.Extent.Text
}
$script:GraphMaxRetryAttempts = 2
$script:GraphBatchMaxRetryAttempts = 1
$script:GraphRetryDefaultSeconds = 1
$script:GraphRetryMaxSeconds = 1
$script:testCount = 0
function Reset-Fixture {
    $script:responses = [Collections.Generic.Queue[object]]::new()
    $script:requests = [Collections.Generic.List[string]]::new()
    $script:logs = [Collections.Generic.List[string]]::new()
    $script:Stat_GraphCalls = 0
    $script:Stat_ThrottleRetries = 0
    $script:Stat_BatchFallbackApps = 0
}
function WriteLog { param([string]$Message, [string]$Level) $script:logs.Add("$Level|$Message") }
function Start-Sleep { param([int]$Seconds, [int]$Milliseconds) }
function Invoke-MgGraphRequest {
    [CmdletBinding()]
    param($Method, $Uri, $OutputType, [switch]$SkipHttpErrorCheck, $StatusCodeVariable, $ResponseHeadersVariable, $Body, $ContentType)
    if ($ResponseHeadersVariable) { Set-Variable -Name $ResponseHeadersVariable -Value @{} -Scope 1 }
    $script:requests.Add("$Method $Uri")
    if ($script:responses.Count -eq 0) { throw 'Unexpected synthetic Graph request.' }
    $fixture = $script:responses.Dequeue()
    Set-Variable -Name $StatusCodeVariable -Value $fixture.Status -Scope 1
    return $fixture.Body
}
function Add-Page {
    param([AllowEmptyCollection()][AllowNull()][object[]]$Items, [string]$NextLink)
    $body = [pscustomobject]@{value=$Items}
    if ($NextLink) { $body | Add-Member '@odata.nextLink' $NextLink }
    $script:responses.Enqueue([pscustomobject]@{Status=200; Body=$body})
}
function New-App {
    param($Id='app-a', $Name='Example App', $Version='1.0', $Publisher='Example Publisher', $Platform='windows', $Count=2)
    [pscustomobject]@{id=$Id; displayName=$Name; version=$Version; publisher=$Publisher; platform=$Platform; deviceCount=$Count}
}
function Snapshot {
    param([AllowEmptyCollection()][object[]]$Items)
    $position = 0
    $occurrences = @(foreach ($item in $Items) { $position++; [pscustomobject]@{Page=1; Position=$position; Record=$item} })
    ConvertTo-DiscoveredAppsCatalogSnapshot -Occurrences $occurrences
}
function Assert-True { param([bool]$Condition, [string]$Label) if (-not $Condition) { throw $Label } }
function Assert-Rejected {
    param([scriptblock]$Body, [string]$Pattern)
    $rejected = $false
    try { & $Body | Out-Null } catch { if ($_.Exception.Message -notmatch $Pattern) { throw }; $rejected = $true }
    Assert-True $rejected "Unsafe fixture accepted; expected error: $Pattern"
}
function Test-Case {
    param([string]$Name, [scriptblock]$Body)
    Reset-Fixture
    & $Body
    $script:testCount++
    Write-Output "PASS: $Name"
}

Test-Case 'Unique native IDs retain separate versions and platforms without a second read' {
    Add-Page @((New-App), (New-App -Id app-b -Version '2.0'), (New-App -Id app-c -Platform android))
    $result = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-True ($result.Apps.Count -eq 3 -and $result.SnapshotCount -eq 1) 'App grain or platform scope changed.'
}
Test-Case 'Empty complete catalog remains a valid empty scope' {
    Add-Page @()
    $result = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-True ($result.Apps.Count -eq 0 -and $result.RawCount -eq 0) 'Empty scope rejected.'
}
Test-Case 'Exact cross-page repetitions retain page evidence and require stable reacquisition' {
    Add-Page @((New-App)) page-2
    Add-Page @((New-App))
    Add-Page @((New-App))
    $result = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-True ($result.Apps.Count -eq 1 -and $result.SnapshotCount -eq 2 -and -not $result.RequiresFreshRelations) 'Exact repeat handling failed.'
    Assert-True (($script:logs -join "`n") -match 'Page=2; Position=1; Record=') 'Raw duplicate page evidence lost.'
}
Test-Case 'Case and count variants resolve one native app without summing reported counters' {
    Add-Page @((New-App -Name 'EXAMPLE APP' -Count 14), (New-App -Count 1))
    Add-Page @((New-App -Count 14), (New-App -Name 'EXAMPLE APP' -Count 1))
    $result = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-True ($result.Apps.Count -eq 1 -and $result.RequiresFreshRelations -and $result.Apps[0].deviceCount -ne 15) 'Variants blindly summed or merged by name.'
}
Test-Case 'Disappearing variants still require fresh relations from the current run' {
    Add-Page @((New-App -Count 14), (New-App -Count 1))
    Add-Page @((New-App -Count 14))
    $result = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-True $result.RequiresFreshRelations 'An earlier ambiguity was forgotten.'
}
Test-Case 'Coverage reacquisition never unions old and new catalogs' {
    Add-Page @((New-App), (New-App))
    Add-Page @((New-App), (New-App -Id app-b))
    Add-Page @((New-App -Id app-b), (New-App))
    $result = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-True ($result.Apps.Count -eq 2 -and $result.SnapshotCount -eq 3) 'Latest stable scope not accepted.'
}
Test-Case 'Persistent identity-set drift fails at the four-snapshot bound' {
    Add-Page @((New-App), (New-App))
    Add-Page @((New-App -Id app-b))
    Add-Page @((New-App))
    Add-Page @((New-App -Id app-b))
    Assert-Rejected { Get-DiscoveredAppsStableCatalog -Uri catalog } 'did not stabilize'
    Assert-True ($script:requests.Count -eq 4) 'Unbounded catalog requests.'
}
Test-Case 'Clean, drifted, clean reads agree across the drifted read' {
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1), (New-App -Id app-b), (New-App -Id app-c))
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1), (New-App -Id app-b), (New-App -Id app-b))
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1), (New-App -Id app-b), (New-App -Id app-c))
    $result = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-True ($result.SnapshotCount -eq 3 -and $result.Apps.Count -eq 3 -and $result.RequiresFreshRelations) 'Two agreeing clean reads around paging drift were refused.'
    Assert-True (($script:logs -join "`n") -match 'Catalog snapshot 3 matches snapshot 1;') 'Non-consecutive agreement not logged.'
}
Test-Case 'A read in between with an app outside the scope blocks non-consecutive agreement' {
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1), (New-App -Id app-b))
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1), (New-App -Id app-b), (New-App -Id app-d), (New-App -Id app-d))
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1), (New-App -Id app-b))
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1), (New-App -Id app-b), (New-App -Id app-e))
    Assert-Rejected { Get-DiscoveredAppsStableCatalog -Uri catalog } 'did not stabilize'
    Assert-True ($script:requests.Count -eq 4) 'A read with a new app was bridged.'
}
Test-Case 'A read in between without extra repetition blocks non-consecutive agreement' {
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1), (New-App -Id app-b))
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1))
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1), (New-App -Id app-b))
    Add-Page @((New-App), (New-App -Name 'EXAMPLE APP' -Count 1), (New-App -Id app-b), (New-App -Id app-e))
    Assert-Rejected { Get-DiscoveredAppsStableCatalog -Uri catalog } 'did not stabilize'
    Assert-True ($script:requests.Count -eq 4) 'A genuine scope change was bridged.'
}
Test-Case 'Metadata drift across snapshots requires consecutive agreement' {
    Add-Page @((New-App), (New-App))
    Add-Page @((New-App -Version '2.0'))
    Add-Page @((New-App -Version '2.0'))
    $result = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-True ($result.SnapshotCount -eq 3 -and $result.Apps[0].version -eq '2.0') 'Stale metadata retained.'
}
foreach ($unknownFirst in @($true, $false)) {
    Test-Case "Unknown platform beside a known one keeps the known platform (unknown first: $unknownFirst)" {
        # Name of the unknown row sorts first ordinally: it must not become the published record.
        $unknown = New-App -Name 'EXAMPLE APP' -Platform unknown -Count 1
        $known = New-App -Count 14077
        $rows = if ($unknownFirst) { @($unknown, $known) } else { @($known, $unknown) }
        Add-Page $rows
        Add-Page $rows
        $result = Get-DiscoveredAppsStableCatalog -Uri catalog
        Assert-True ($result.Apps.Count -eq 1 -and $result.SnapshotCount -eq 2) 'Unknown platform row not merged.'
        Assert-True ($result.Apps[0].platform -ceq 'windows' -and $result.Apps[0].displayName -ceq 'Example App' -and $result.Apps[0].deviceCount -eq 14077) 'Unknown row chosen or counters summed.'
        Assert-True $result.RequiresFreshRelations 'Ambiguous count accepted without fresh relations.'
        Assert-True (($script:logs -join "`n") -match "INFO\|Catalog platform 'unknown' ignored .*AppId=app-a; Platform=windows") 'Merge not logged.'
    }
}
Test-Case 'Unknown platform with equal counts still requires fresh relations' {
    $result = Snapshot @((New-App), (New-App -Platform unknown))
    Assert-True ($result.VariantIds.Count -eq 1 -and $result.Apps[0].platform -ceq 'windows') 'Platform variant not recorded.'
}
Test-Case 'A later read without the unknown row agrees and keeps the fresh relation requirement' {
    Add-Page @((New-App -Platform unknown -Count 1), (New-App -Count 14))
    Add-Page @((New-App -Count 14))
    $result = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-True ($result.SnapshotCount -eq 2 -and $result.RequiresFreshRelations) 'Vanished unknown row blocked or forgotten.'
}
Test-Case 'Two known platforms still conflict when an unknown row is present' {
    Assert-Rejected { Snapshot @((New-App -Platform unknown), (New-App), (New-App -Platform android)) } 'Field=platform'
}
Test-Case 'An unknown platform row with another version, publisher or name still conflicts' {
    Assert-Rejected { Snapshot @((New-App), (New-App -Platform unknown -Version '2.0')) } 'Field=version'
    Assert-Rejected { Snapshot @((New-App), (New-App -Platform unknown -Publisher 'Other')) } 'Field=publisher'
    Assert-Rejected { Snapshot @((New-App), (New-App -Platform unknown -Name 'Other')) } 'Field=displayName'
}
Test-Case 'Rows that are all unknown stay unknown without a platform merge' {
    $result = Snapshot @((New-App -Platform unknown), (New-App -Platform unknown))
    Assert-True ($result.Apps[0].platform -ceq 'unknown' -and $result.VariantIds.Count -eq 0) 'Unknown platform invented or flagged.'
    Assert-True (($script:logs -join "`n") -notmatch 'ignored for a repeated app') 'Merge logged without a known platform.'
}
foreach ($field in @('version','publisher','platform','displayName','id')) {
    Test-Case "Conflicting duplicate $field fails closed with raw evidence" {
        $a = New-App
        $b = New-App
        $b.$field = if ($field -eq 'id') { 'APP-A' } else { 'different' }
        Assert-Rejected { Snapshot @($a,$b) } 'Conflicting discovered application identity'
        Assert-True ($script:logs.Count -eq 2) 'Conflict evidence not retained.'
    }
}
foreach ($value in @('', ' ', ' app-a ', @('app-a','app-b'), 42, $null)) {
    Test-Case 'Invalid native app ID type or whitespace is rejected' {
        Assert-Rejected { Snapshot @((New-App -Id $value)) } 'text identity'
    }
}
foreach ($value in @(-1, '2', 2.5, $true, $null, ([long][int]::MaxValue + 1))) {
    Test-Case 'Invalid count domain or type is rejected' {
        Assert-Rejected { Snapshot @((New-App -Count $value)) } 'deviceCount'
    }
}
foreach ($field in @('id','displayName','version','publisher','platform','deviceCount')) {
    Test-Case "Missing $field is not coerced into a valid catalog record" {
        $app = New-App
        $app.PSObject.Properties.Remove($field)
        Assert-Rejected { Snapshot @($app) } 'field missing'
    }
}
Test-Case 'Nullable publisher and version retain their original values' {
    $result = Snapshot @((New-App -Publisher $null -Version $null))
    Assert-True ($null -eq $result.Apps[0].version -and $null -eq $result.Apps[0].publisher) 'Nullable metadata changed.'
}
Test-Case 'Display-name whitespace is preserved rather than treated as an invalid native ID' {
    $result = Snapshot @((New-App -Name ' Example App '))
    Assert-True ($result.Apps[0].displayName -ceq ' Example App ') 'Valid display name changed.'
}
Test-Case 'Metadata arrays are rejected rather than stringified' {
    Assert-Rejected { Snapshot @((New-App -Version @('1','2'))) } 'metadata type'
}
Test-Case 'Variants require fresh complete unlimited relation scope' {
    Assert-DiscoveredAppsCatalogRelationScope -RequiresFreshRelations $true -FreshDeviceDetails -Mode All -MaxApps 0 -MaxItems 0
    foreach ($mode in @('None','Top','NonZero')) {
        Assert-Rejected { Assert-DiscoveredAppsCatalogRelationScope -RequiresFreshRelations $true -FreshDeviceDetails -Mode $mode -MaxApps 0 -MaxItems 0 } 'partial or reused'
    }
    Assert-Rejected { Assert-DiscoveredAppsCatalogRelationScope -RequiresFreshRelations $true -Mode All -MaxApps 0 -MaxItems 0 } 'partial or reused'
    Assert-Rejected { Assert-DiscoveredAppsCatalogRelationScope -RequiresFreshRelations $true -FreshDeviceDetails -Mode All -MaxApps 1 -MaxItems 0 } 'partial or reused'
    Assert-Rejected { Assert-DiscoveredAppsCatalogRelationScope -RequiresFreshRelations $true -FreshDeviceDetails -Mode All -MaxApps 0 -MaxItems 1 } 'partial or reused'
    Assert-DiscoveredAppsCatalogRelationScope -RequiresFreshRelations $false -Mode Top -MaxApps 1 -MaxItems 1
}
Test-Case 'Transient retry records each successful catalog page only once' {
    $script:responses.Enqueue([pscustomobject]@{Status=503; Body=[pscustomobject]@{error=[pscustomobject]@{message='Service unavailable'}}})
    Add-Page @((New-App)) page-2
    Add-Page @((New-App -Id app-b))
    $result = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-True ($result.Apps.Count -eq 2 -and $script:requests.Count -eq 3 -and $script:Stat_ThrottleRetries -eq 1) 'Retry duplicated a page or lost records.'
}
Test-Case 'Repeated nextLink rejects before reading a page twice' {
    Add-Page @((New-App)) catalog
    Assert-Rejected { Get-DiscoveredAppsStableCatalog -Uri catalog } 'repeated @odata.nextLink'
    Assert-True ($script:requests.Count -eq 1) 'Cycle guard too late.'
}
Test-Case 'Null record in a successful page is never silently dropped' {
    Add-Page @($null)
    Assert-Rejected { Get-DiscoveredAppsStableCatalog -Uri catalog } 'null record'
}
Test-Case 'Scalar collection and malformed nextLink are rejected' {
    $script:responses.Enqueue([pscustomobject]@{Status=200; Body=[pscustomobject]@{value=(New-App)}})
    Assert-Rejected { Get-DiscoveredAppsStableCatalog -Uri catalog } 'must be an array'
    $script:responses.Enqueue([pscustomobject]@{Status=200; Body=[pscustomobject]@{value=@((New-App)); '@odata.nextLink'=@('a','b')}})
    Assert-Rejected { Get-DiscoveredAppsStableCatalog -Uri catalog } 'invalid @odata.nextLink'
}
Test-Case 'Missing value cannot qualify an empty catalog' {
    $script:responses.Enqueue([pscustomobject]@{Status=200; Body=[pscustomobject]@{other=1}})
    Assert-Rejected { Get-DiscoveredAppsStableCatalog -Uri catalog } 'value property is missing'
}
foreach ($value in @($null, '', ' ', ' device-a ', @('device-a','device-b'), 42)) {
    Test-Case 'Invalid relation identity rejects the whole app before any rows are counted' {
        Assert-Rejected { Get-DiscoveredAppsValidatedDeviceIds -AppId app-a -Devices @([pscustomobject]@{id='device-good'}, [pscustomobject]@{id=$value}) } 'Invalid app/device relation identity'
    }
}
Test-Case 'Repeated device ID including casing is rejected, not silently deduplicated' {
    Assert-Rejected { Get-DiscoveredAppsValidatedDeviceIds -AppId app-a -Devices @([pscustomobject]@{id='device-a'},[pscustomobject]@{id='DEVICE-A'}) } 'Repeated device identity'
}
Test-Case 'Native relations from batch and continuation pages reconcile the summary without loss' {
    Add-Page @((New-App -Count 14), (New-App -Name 'EXAMPLE APP' -Count 1))
    Add-Page @((New-App -Count 14), (New-App -Name 'EXAMPLE APP' -Count 1))
    $catalog = Get-DiscoveredAppsStableCatalog -Uri catalog
    Assert-DiscoveredAppsCatalogRelationScope -RequiresFreshRelations $catalog.RequiresFreshRelations -FreshDeviceDetails -Mode All -MaxApps 0 -MaxItems 0
    $firstDevices = @(1..14 | ForEach-Object { [pscustomobject]@{id="device-$_"} })
    $script:responses.Enqueue([pscustomobject]@{Status=200; Body=[pscustomobject]@{responses=@([pscustomobject]@{id='1'; status=200; body=[pscustomobject]@{value=$firstDevices; '@odata.nextLink'='relations-page-2'}})}})
    Add-Page @([pscustomobject]@{id='device-15'})
    $relations = Get-DiscoveredAppDeviceRelationBatchMap -Apps $catalog.Apps
    $ids = @(Get-DiscoveredAppsValidatedDeviceIds -AppId app-a -Devices $relations['app-a'])
    $rows = @($ids | ForEach-Object { ConvertTo-DiscoveredAppsAppDeviceRelationRecord -App $catalog.Apps[0] -DeviceId $_ })
    $summary = @([pscustomobject]@{AppId='app-a'; DeviceCount=$catalog.Apps[0].deviceCount})
    $result = Update-DiscoveredAppsSummaryDeviceCounts -SummaryRecords $summary -ActualDeviceCountsByAppId @{'app-a'=$rows.Count} -RequireComplete
    Assert-True ($rows.Count -eq 15 -and $summary[0].DeviceCount -eq 15 -and $result.ChangedApps -eq 1) 'Native relations undercounted.'
    Assert-True (@($script:requests | Where-Object { $_ -like 'POST *' }).Count -eq 1) 'Variants caused repeated app queries.'
}
Test-Case 'Empty native relations reconcile a zero counter' {
    $ids = @(Get-DiscoveredAppsValidatedDeviceIds -AppId app-a -Devices @())
    $summary = @([pscustomobject]@{AppId='app-a'; DeviceCount=2})
    $null = Update-DiscoveredAppsSummaryDeviceCounts -SummaryRecords $summary -ActualDeviceCountsByAppId @{'app-a'=$ids.Count} -RequireComplete
    Assert-True ($summary[0].DeviceCount -eq 0) 'Zero-device scope lost.'
}
Test-Case 'Actual runtime acquisition handles empty sequential and batch results' {
    $app = New-App
    $DelayMs = 0
    $devicesUri = 'relations'
    $appDeviceRelationMap = @{}
    $acquisition = $ast.Find({param($n) $n -is [Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$devices' -and $n.Extent.Text -match 'appDeviceRelationMap.ContainsKey'}, $true)
    $validation = $ast.Find({param($n) $n -is [Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$validatedDeviceIds'}, $true)
    Assert-True ($null -ne $acquisition -and $null -ne $validation) 'Runtime acquisition branches missing.'
    Add-Page @()
    Invoke-Expression $acquisition.Extent.Text
    Invoke-Expression $validation.Extent.Text
    Assert-True ($validatedDeviceIds.Count -eq 0) 'Empty sequential app rejected.'
    $appDeviceRelationMap['app-a'] = @()
    Invoke-Expression $acquisition.Extent.Text
    Invoke-Expression $validation.Extent.Text
    Assert-True ($validatedDeviceIds.Count -eq 0 -and $script:requests.Count -eq 1) 'Empty batch app queried twice or rejected.'
}
Test-Case 'Missing actual counts still block full summary publication' {
    Assert-Rejected { Update-DiscoveredAppsSummaryDeviceCounts -SummaryRecords @([pscustomobject]@{AppId='app-a';DeviceCount=2}) -ActualDeviceCountsByAppId @{} -RequireComplete } 'publication gate failed'
}
Test-Case 'Batch null relations survive transport and fail validation' {
    $script:responses.Enqueue([pscustomobject]@{Status=200;Body=[pscustomobject]@{responses=@([pscustomobject]@{id='1';status=200;body=[pscustomobject]@{value=@($null);'@odata.nextLink'=$null}})}})
    $map = Get-DiscoveredAppDeviceRelationBatchMap -Apps @((New-App))
    Assert-Rejected { Get-DiscoveredAppsValidatedDeviceIds -AppId app-a -Devices $map['app-a'] } 'Invalid app/device relation identity'
}
Test-Case 'Batch final page without nextLink remains complete' {
    $script:responses.Enqueue([pscustomobject]@{Status=200;Body=[pscustomobject]@{responses=@([pscustomobject]@{id='1';status=200;body=[pscustomobject]@{value=@([pscustomobject]@{id='device-a'})}})}})
    $map = Get-DiscoveredAppDeviceRelationBatchMap -Apps @((New-App))
    $ids = @(Get-DiscoveredAppsValidatedDeviceIds -AppId app-a -Devices $map['app-a'])
    Assert-True ($ids.Count -eq 1) 'Valid terminal batch page rejected.'
}
Test-Case 'Repeated prefetched relation accepts two matching clean full reads' {
    Add-Page @([pscustomobject]@{id='device-a'},[pscustomobject]@{id='device-b'})
    Add-Page @([pscustomobject]@{id='device-b'},[pscustomobject]@{id='device-a'})
    $ids = @(Get-DiscoveredAppsStableDeviceIds -Devices @([pscustomobject]@{id='device-a'},[pscustomobject]@{id='DEVICE-A'}) -AppId app-a -InitialUri relations)
    Assert-True ($ids.Count -eq 2 -and $script:requests.Count -eq 2) 'Two stable fresh reads were not required.'
}
Test-Case 'Repeated identity in every fresh read still fails closed' {
    for ($i=0; $i -lt 4; $i++) { Add-Page @([pscustomobject]@{id='device-a'},[pscustomobject]@{id='device-a'}) }
    Assert-Rejected { Get-DiscoveredAppsStableDeviceIds -Devices @([pscustomobject]@{id='device-a'},[pscustomobject]@{id='device-a'}) -AppId app-a -InitialUri relations } 'coverage cannot be qualified'
    Assert-True ($script:requests.Count -eq 4) 'Fresh read retry bound changed.'
}
Test-Case 'Invalid identity remains terminal even when a duplicate occurs first' {
    Assert-Rejected { Get-DiscoveredAppsStableDeviceIds -Devices @([pscustomobject]@{id='device-a'},[pscustomobject]@{id='device-a'},[pscustomobject]@{id=' '}) -AppId app-a -InitialUri relations } 'Invalid app/device relation identity'
    Assert-True ($script:requests.Count -eq 0) 'Invalid relation triggered a retry.'
}
Test-Case 'Repeated prefetched relation can recover to two matching empty reads' {
    Add-Page @()
    Add-Page @()
    $ids = @(Get-DiscoveredAppsStableDeviceIds -Devices @([pscustomobject]@{id='device-a'},[pscustomobject]@{id='device-a'}) -AppId app-a -InitialUri relations)
    Assert-True ($ids.Count -eq 0 -and $script:requests.Count -eq 2) 'Two matching empty reads were not accepted.'
}
Test-Case 'Verified fresh checkpoint validates hashes, tenant, per-app rows and duplicate pairs' {
    $testRoot = Join-Path $env:TEMP ('SmartM365-DAppsRecovery-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -Path $testRoot -ItemType Directory
    try {
        $partial = Join-Path $testRoot 'relations.partial.csv'
        $checkpoint = Join-Path $testRoot 'relations.resume.json.txt'
        Set-Content -LiteralPath $partial -Encoding UTF8 -Value @('"TenantKey","AppId","DeviceId"','"tenant-test","app-a","device-a"','"tenant-test","app-a","device-b"')
        Set-Content -LiteralPath $checkpoint -Value 'synthetic checkpoint' -Encoding UTF8
        $state = [pscustomobject]@{ TargetCount=2; ProcessedCount=1; SkippedCount=1; DeviceDetailRows=2; Updated=(Get-Date).ToString('o');
            PartialPath=$partial; PartialLength=(Get-Item -LiteralPath $partial).Length;
            ProcessedAppIds=@('app-a'); ActualDeviceCounts=[pscustomobject]@{'app-a'=2} }
        $checkpointHash = (Get-FileHash -LiteralPath $checkpoint -Algorithm SHA256).Hash
        $partialHash = (Get-FileHash -LiteralPath $partial -Algorithm SHA256).Hash
        Assert-DiscoveredAppsVerifiedFreshCheckpoint -State $state -CheckpointPath $checkpoint -CheckpointSha256 $checkpointHash -PartialSha256 $partialHash -TargetAppIds @('app-a','app-b') -TenantKey 'tenant-test'
        Assert-Rejected { Assert-DiscoveredAppsVerifiedFreshCheckpoint -State $state -CheckpointPath $checkpoint -CheckpointSha256 ('0' * 64) -PartialSha256 $partialHash -TargetAppIds @('app-a','app-b') -TenantKey 'tenant-test' } 'checkpoint SHA-256'
        Assert-Rejected { Assert-DiscoveredAppsVerifiedFreshCheckpoint -State $state -CheckpointPath $checkpoint -CheckpointSha256 $checkpointHash -PartialSha256 $partialHash -TargetAppIds @('app-a','app-b') -TenantKey 'another-tenant' } 'invalid tenant'
        Set-Content -LiteralPath $partial -Encoding UTF8 -Value @('"TenantKey","AppId","DeviceId"','"tenant-test","app-a","device-a"','"tenant-test","app-a","device-a"')
        $duplicateHash = (Get-FileHash -LiteralPath $partial -Algorithm SHA256).Hash
        Assert-Rejected { Assert-DiscoveredAppsVerifiedFreshCheckpoint -State $state -CheckpointPath $checkpoint -CheckpointSha256 $checkpointHash -PartialSha256 $duplicateHash -TargetAppIds @('app-a','app-b') -TenantKey 'tenant-test' } 'repeated app/device pair'
    } finally {
        if (Test-Path -LiteralPath $testRoot) { Remove-Item -LiteralPath $testRoot -Recurse -Force }
    }
}
Test-Case 'Batch malformed collection and nextLink fail before output' {
    $script:responses.Enqueue([pscustomobject]@{Status=200;Body=[pscustomobject]@{responses=@([pscustomobject]@{id='1';status=200;body=[pscustomobject]@{value=[pscustomobject]@{id='device-a'}}})}})
    Assert-Rejected { Get-DiscoveredAppDeviceRelationBatchMap -Apps @((New-App)) } 'must be an array'
    $script:responses.Enqueue([pscustomobject]@{Status=200;Body=[pscustomobject]@{responses=@([pscustomobject]@{id='1';status=200;body=[pscustomobject]@{value=@();'@odata.nextLink'=42}})}})
    Assert-Rejected { Get-DiscoveredAppDeviceRelationBatchMap -Apps @((New-App)) } 'invalid @odata.nextLink'
}
Test-Case 'Batch fallback preserves the app for complete sequential acquisition' {
    $script:responses.Enqueue([pscustomobject]@{Status=200;Body=[pscustomobject]@{responses=@([pscustomobject]@{id='1';status=400;body=[pscustomobject]@{error='synthetic unsupported batch'}})}})
    $map = Get-DiscoveredAppDeviceRelationBatchMap -Apps @((New-App))
    Assert-True (-not $map.ContainsKey('app-a') -and $script:Stat_BatchFallbackApps -eq 1) 'Fallback mistaken for a successful empty app.'
    Add-Page @([pscustomobject]@{id='device-a'}) relations-page-2
    Add-Page @([pscustomobject]@{id='device-b'})
    $devices = Invoke-GraphPagedRequest -InitialUri relations
    $ids = @(Get-DiscoveredAppsValidatedDeviceIds -AppId app-a -Devices @($devices))
    Assert-True ($ids.Count -eq 2) 'Fallback truncated the relation scope.'
}
Test-Case 'Failure on a relation continuation does not return its successful first page' {
    Add-Page @([pscustomobject]@{id='device-a'}) relations-page-2
    $script:responses.Enqueue([pscustomobject]@{Status=400;Body=[pscustomobject]@{error=[pscustomobject]@{message='synthetic invalid continuation'}}})
    Assert-Rejected { Invoke-GraphPagedRequest -InitialUri relations } 'Graph request failed'
}
Test-Case 'Twelve compatible variant groups retain one native key each and reconcile independently' {
    $apps = @(1..12 | ForEach-Object { New-App -Id "app-$_" -Count 14; New-App -Id "app-$_" -Name 'EXAMPLE APP' -Count 1 })
    Add-Page $apps
    Add-Page $apps
    $catalog = Get-DiscoveredAppsStableCatalog -Uri catalog
    $summary = @($catalog.Apps | ForEach-Object { [pscustomobject]@{AppId=$_.id;DeviceCount=$_.deviceCount} })
    $counts = @{}
    foreach ($app in $catalog.Apps) { $counts[$app.id] = 15 }
    $null = Update-DiscoveredAppsSummaryDeviceCounts -SummaryRecords $summary -ActualDeviceCountsByAppId $counts -RequireComplete
    Assert-True ($summary.Count -eq 12 -and @($summary | Where-Object DeviceCount -ne 15).Count -eq 0) 'Variant keys or independent counters lost.'
}
Test-Case 'Runtime guards execute before limits, checkpoints and publication' {
    $text = $ast.Extent.Text
    $gate = $text.IndexOf('Assert-DiscoveredAppsCatalogRelationScope -RequiresFreshRelations')
    Assert-True ($gate -gt 0 -and $gate -lt $text.IndexOf('# Apply MaxApps limit') -and $gate -lt $text.IndexOf('if ($streamingEnabled -and $ResetResume)')) 'Catalog gate runs too late.'
    Assert-True ($text.IndexOf('$validatedDeviceIds = @(') -lt $text.IndexOf('$actualDeviceCountsByAppId[[string]$app.id] = $appRows.Count')) 'Counts precede validation.'
    Assert-True ($text -match 'Stat_DetailAppsFromCache -eq 0 -and \$script:Stat_AppsSkipped -eq 0 -and \$script:Stat_AppsProcessed -eq \$script:Stat_DetailAppsTargeted -and \(\$script:Stat_DetailAppsSkippedByResume -eq 0 -or \$ResumeVerifiedFreshCheckpoint\)') 'Fresh receipt guard weakened.'
    Assert-True ($text -match 'Stat_DetailAppsSkippedByResume -gt 0\) \{ ''ReusedEvidence'' \}') 'Recovered rows are not marked as reused evidence.'
    Assert-True ($text.IndexOf('Assert-DiscoveredAppsVerifiedFreshCheckpoint -State $resumeState') -lt $text.IndexOf('if ($resumeStateCompatible) {')) 'Recovery validation runs after checkpoint reuse.'
}
Write-Output "Discovered application catalog offline tests: $testCount passed. No external actions."

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCC+heyoqhcI45Rw
# JHVWAlXBK9355xiv2I+F/RlXXtnf9qCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIFpUeXKRJERpN6ZO85+BWs4Aln86+w3NyBd1Kt7nIgE8MA0GCSqG
# SIb3DQEBAQUABIIBgBTB+8BPP7cDW6oeztJS5KsPX9+2PKeefz7xS0bsospzD/8y
# /sBdXPdShQOAm0JVBNn8Samt6b7dHvWfXfWjaPdFdy79Lb7KdHXvpzomcPfmkH33
# XAsjVLkh5WCeuMtD3xI79ygTXJfysmc2sasOWSpRNB8ebaNvBF6YaUu6FL7pAEPf
# 2cDJldZ7Vycl31LEBKD0Sh2RO7/tuE+z4Bbv6W3v//dYaKpq4u69fj4sXpe0S5Ao
# xkBo/yMaOyUe+qKZotpVdg9Q3ndJvWG5Z7FwUB36nZ7IlLFoWSukr/EBUGyGIKxr
# IP8S2ZeYiycMkJFq4GO4DYEDvsP5kRKAgZ4790I+iPvDvcF/1dpU6ouf7uKWiqzP
# EDYwW8ua/FcFj5XnT8RlTE36urpZyleUUiGXLvhlrj2V4wrup2w+WLOIhI6CZ3lW
# gTaaYwFRhx17IVkwI2tLMe3YuVsFLDc3+nncY1CQXJoixXtyI8TZ4DP+ukUvZY4b
# FxCUKeTPCHoMiHrdoaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNzIy
# NTZaMC8GCSqGSIb3DQEJBDEiBCBGaBXJUUJYWqHg+gj1nrYqn9yRbrNTmWMmEUeg
# RKnlxjANBgkqhkiG9w0BAQEFAASCAgBcyBCzeU/hX3T7ecgbruAVVFzApcwXqU7o
# nPYFZIjsV+g1p+B4bezDMTqjHGOKrxEeimI54zgNhajoS6KRbMMmvA+c1ZBdIe0p
# m2QH9WkriICgWmAm3LdE5VjGdUPJqk0wtiBmVI7qIKeaBFYrftEbm+U70+7vFV4+
# gTozVTN/ytbVIpf2HYnKKcU3rUonLzKIANdlmZBUKMMYwxNM9cNvf0M/9OTAzAYd
# 0Vu7kb2xI0CARN71ZLlzlO8RiJiVGIsSMIb7EW5h0Bjza6R6avteLNoAfDbeDvHg
# bSHw3O0xvGMmsZtbWz+MumUQASXjtfoBkPD+SiKpQb6FyRsmphihKQERnc+SD/H6
# 3+CKyEpwhH1QWYPpekuMpsIpp8HeM5Ve6lvbhsHM24CZ96hj6TOn0ukaukY2qVXS
# e6Mul4TK1KsTgPpPYxMPJG4ZDpSTGvHrMubrwgbheNwrE9KCM9C9OlMVzLdXDv5K
# lBXMoGNqJEvo+rrr7V1QGPhCcRpu/nWjGbP5h79dWchc37RdrGkrNIbaCbeBm0q4
# hg0VjnSmry0ELIttZwmnVjcLEZ+uPGriFCAPBG/BXWR2aLxV77owJtWiVPg9j0r/
# gt2ysEU/s52bQaoxJfrn7a2RuzE1QdioduyKoPKqnCFcTTtYbSSVjKIul3MomZ26
# dVK3GCjrjg==
# SIG # End signature block
