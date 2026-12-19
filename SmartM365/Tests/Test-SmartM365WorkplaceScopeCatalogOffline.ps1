#Requires -Version 7.0
<#
.SYNOPSIS
Offline coherent group catalog/membership acquisition tests. No tenant calls.
.VERSION
1.0.6
#>
[CmdletBinding()]
param()
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
# The collector classifies transient Graph failures through the real Core helper.
Import-Module (Join-Path $root 'Modules/SmartM365.Core/SmartM365.Core.psd1') -MinimumVersion '1.0.134' -Global -Force -WarningAction SilentlyContinue
$collectorPath = Join-Path $root 'SmartInventory/M365Inventory/WorkplaceScope/SmartM365-WorkplaceScope-Inventory.ps1'
$collector = Get-Content -LiteralPath $collectorPath -Raw
$start = $collector.IndexOf('    $memberships = ')
$end = $collector.IndexOf('    Write-SmartM365EvidenceLog "Workplace scope collected.', $start)
if ($start -lt 0 -or $end -le $start) { throw 'Collection block boundaries changed; update this offline test.' }
$collectionBlock = [scriptblock]::Create($collector.Substring($start, $end - $start))
$script:checks = 0
function Assert-Catalog([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
    $script:checks++
}
function Invoke-CatalogFixture([object[]]$Groups, [switch]$FailMembers, [switch]$DuplicateMember, [switch]$FailPolicies,
    [int]$Member404Count=0, [string[]]$ParentResults=@('Absent','Absent'), [switch]$Reappears,
    [switch]$FailFinalCatalog, [switch]$DuplicateFinalCatalog, [switch]$CodeOnly404, [int]$MemberStatus=0,
    [ValidateSet('HttpStatus','ResponseStatus','ResponseObject','Inner')][string]$ErrorShape='HttpStatus',
    [string[]]$MemberErrors=@(), [int]$BatchSize=0, [int]$VerifySample=0,
    [ValidateSet('Success','NextLink','NotFound','Throttle','ThrottleOnce','PostFailure','Malformed','Different')][string]$BatchMode='Success') {
    $fixture = New-Module -ScriptBlock {
        param($rows, $block, $memberFailure, $duplicate, $policyFailure, $missingCount, $parents,
            $reappears, $finalFailure, $finalDuplicate, $codeOnly, $memberStatus, $errorShape, $memberErrors,
            $batchSize, $verifySample, $batchMode)
        $script:BatchSize=$batchSize; $script:VerifySample=$verifySample; $script:BatchMode=$batchMode
        $script:BatchCalls=0; $script:BatchRounds=@{}
        Set-StrictMode -Version Latest
        $script:Runtime = [pscustomobject]@{RunId='synthetic-runtime-run'}
        $script:Groups = @($rows); $script:Block = $block
        $script:FailMembers = $memberFailure; $script:DuplicateMember = $duplicate
        $script:FailPolicies = $policyFailure
        $script:MissingCount=$missingCount; $script:Parents=@($parents); $script:Reappears=$reappears
        $script:FinalFailure=$finalFailure; $script:FinalDuplicate=$finalDuplicate
        $script:CodeOnly=$codeOnly; $script:MemberStatus=$memberStatus; $script:ErrorShape=$errorShape; $script:FirstMemberCalls=0
        $script:MemberErrors=@($memberErrors); $script:CallsByGroup=@{}
        $script:Exports = @{}; $script:GroupCalls = 0; $script:MemberCalls = 0
        $script:ParentCalls=0; $script:Sleeps=[Collections.Generic.List[int]]::new()
        $script:Logs=[Collections.Generic.List[object]]::new(); $script:Qualifications=@()
        $script:Properties = @(); $script:Scope = ''; $script:ErrorText = ''
        function Write-Synthetic404 {
            if ($script:CodeOnly) { throw '[Request_ResourceNotFound] : Synthetic unavailable resource.' }
            if ($script:ErrorShape -ne 'HttpStatus') {
                $error404=[InvalidOperationException]::new('Synthetic structured unavailable resource.')
                switch ($script:ErrorShape) {
                    'ResponseStatus' { $error404 | Add-Member -NotePropertyName ResponseStatusCode -NotePropertyValue 404 }
                    'ResponseObject' { $error404 | Add-Member -NotePropertyName Response -NotePropertyValue ([pscustomobject]@{StatusCode=404}) }
                    'Inner' { $error404=[InvalidOperationException]::new('Synthetic wrapped unavailable resource.',[Net.Http.HttpRequestException]::new('Synthetic inner 404.',$null,[Net.HttpStatusCode]::NotFound)) }
                }
                throw $error404
            }
            throw [Net.Http.HttpRequestException]::new('Synthetic unavailable resource.', $null, [Net.HttpStatusCode]::NotFound)
        }
        function Get-MgBetaGroup {
            [CmdletBinding()] param([switch]$All, [string[]]$Property, [string]$GroupId)
            if ($GroupId) {
                $result=$script:Parents[$script:ParentCalls]; $script:ParentCalls++
                switch ($result) {
                    'Absent' { Write-Synthetic404 }
                    'Exists' { [pscustomobject]@{Id=$GroupId} }
                    'Forbidden' { throw [Net.Http.HttpRequestException]::new('Synthetic forbidden.', $null, [Net.HttpStatusCode]::Forbidden) }
                    'Unavailable' { throw 'Synthetic parent failure' }
                    'WrongId' { [pscustomobject]@{Id='other-group'} }
                    'Empty' { }
                    default { throw 'Unexpected parent fixture.' }
                }
                return
            }
            if (-not $All) { throw 'Full group enumeration required.' }
            $script:GroupCalls++
            if ($script:GroupCalls -eq 1) { $script:Properties = @($Property); $script:Groups; return }
            if ($script:FinalFailure) { throw 'Synthetic final catalog failure' }
            if ($script:FinalDuplicate) { $script:Groups; $script:Groups; return }
            $script:Groups | Where-Object { $_.Id -ne 'group-one' -or $script:Reappears }
        }
        function Get-MgBetaGroupMember {
            [CmdletBinding()] param([string]$GroupId, [switch]$All)
            if (-not $All) { throw 'Full membership enumeration required.' }
            $script:MemberCalls++
            if (-not $script:CallsByGroup.ContainsKey($GroupId)) { $script:CallsByGroup[$GroupId]=0 }
            $script:CallsByGroup[$GroupId]++
            if ($script:FailMembers) { throw 'Synthetic membership failure' }
            if ($GroupId -eq 'group-one') {
                $script:FirstMemberCalls++
                if ($script:FirstMemberCalls -le $script:MemberErrors.Count) {
                    $kind=$script:MemberErrors[$script:FirstMemberCalls-1]
                    # Simulate pages emitted before the SDK encounters a bad nextLink.
                    if ($kind -ne 'Success') { [pscustomobject]@{Id='discarded-pagination-member';OdataType='#microsoft.graph.user'} }
                    switch ($kind) {
                        'InvalidPageToken' { throw [Net.Http.HttpRequestException]::new('The page token is not valid.', $null, [Net.HttpStatusCode]::BadRequest) }
                        'CodeOnlyPageToken' { throw '[Request_BadRequest] : The page token is not valid.' }
                        'DirectoryPageToken' { throw '[DirectoryPageTokenNotFoundException] : Synthetic paging token failure.' }
                        'WrappedPageToken' { throw [InvalidOperationException]::new('Synthetic SDK wrapper.',[Net.Http.HttpRequestException]::new('The page token is not valid.',$null,[Net.HttpStatusCode]::BadRequest)) }
                        'GenericBadRequest' { throw [Net.Http.HttpRequestException]::new('Synthetic invalid query.', $null, [Net.HttpStatusCode]::BadRequest) }
                        'ForbiddenPageToken' { throw [Net.Http.HttpRequestException]::new('[Request_BadRequest] : The page token is not valid.', $null, [Net.HttpStatusCode]::Forbidden) }
                        'UnknownPageToken' { throw 'The page token is not valid.' }
                        'Dns' { throw [Net.Http.HttpRequestException]::new('No such host is known. (graph.microsoft.com:443)', [Net.Sockets.SocketException]::new(11001)) }
                        'NotFound' { Write-Synthetic404 }
                        'Success' { }
                        default { throw "Unknown error fixture: $kind" }
                    }
                }
                if ($script:MemberStatus) { throw [Net.Http.HttpRequestException]::new('Synthetic member error with 404-looking ID.', $null, [Net.HttpStatusCode]$script:MemberStatus) }
                if ($script:FirstMemberCalls -le $script:MissingCount) {
                    [pscustomobject]@{Id='discarded-partial-member';OdataType='#microsoft.graph.user'}
                    Write-Synthetic404
                }
                [pscustomobject]@{Id='user-one';OdataType='#microsoft.graph.user'}
                [pscustomobject]@{Id=$(if ($script:DuplicateMember) {'user-one'} else {'principal-one'});OdataType='#microsoft.graph.servicePrincipal'}
            }
        }
        function Invoke-MgGraphRequest {
            [CmdletBinding()] param([string]$Method, [string]$Uri, [string]$Body, [string]$ContentType, [string]$OutputType)
            if ($Method -ne 'POST' -or $Uri -cne 'https://graph.microsoft.com/beta/$batch') { throw "Unexpected Graph request: $Method $Uri" }
            $script:BatchCalls++
            if ($script:BatchMode -eq 'PostFailure') { throw 'Synthetic batch POST failure' }
            $requests = @((ConvertFrom-Json -InputObject $Body).requests)
            if ($requests.Count -gt 20) { throw 'Graph batch limit exceeded.' }
            $responses = foreach ($request in $requests) {
                if ($request.method -ne 'GET' -or $request.url -notmatch '^/groups/([^/]+)/members\?\$top=999$') { throw "Unexpected batch sub-request: $($request.url)" }
                $groupId = [uri]::UnescapeDataString($Matches[1])
                if (-not $script:BatchRounds.ContainsKey($groupId)) { $script:BatchRounds[$groupId]=0 }
                $script:BatchRounds[$groupId]++
                $requestId = if ($script:BatchMode -eq 'Malformed') { '99' } else { $request.id }
                $values = @()
                if ($groupId -eq 'group-one') {
                    if ($script:BatchMode -eq 'NotFound') { [pscustomobject]@{id=$requestId;status=404;body=[pscustomobject]@{error=[pscustomobject]@{code='Request_ResourceNotFound'}}}; continue }
                    if ($script:BatchMode -eq 'Throttle' -or ($script:BatchMode -eq 'ThrottleOnce' -and $script:BatchRounds[$groupId] -eq 1)) {
                        [pscustomobject]@{id=$requestId;status=429;headers=[pscustomobject]@{'Retry-After'='2'};body=$null}; continue
                    }
                    $values = @([pscustomobject]@{id='user-one';'@odata.type'='#microsoft.graph.user'})
                    if ($script:BatchMode -ne 'Different') { $values += [pscustomobject]@{id='principal-one';'@odata.type'='#microsoft.graph.servicePrincipal'} }
                }
                $subBody = [pscustomobject]@{value=$values}
                if ($groupId -eq 'group-one' -and $script:BatchMode -eq 'NextLink') { $subBody | Add-Member -NotePropertyName '@odata.nextLink' -NotePropertyValue 'https://graph.microsoft.com/beta/groups/group-one/members?$skiptoken=synthetic' }
                [pscustomobject]@{id=$requestId;status=200;body=$subBody}
            }
            [pscustomobject]@{responses=@($responses)}
        }
        # Same return semantics as SmartM365.WorkplaceSource.psm1 (arrays returned as one value with the comma operator).
        function Get-WorkplaceSourceValue {
            param([AllowNull()]$Row, [string[]]$Names, [AllowNull()]$Default='')
            if ($null -eq $Row) { return $Default }
            foreach ($name in $Names) {
                if ($Row -is [Collections.IDictionary] -and $Row.Contains($name)) { return ,$Row[$name] }
                $property = $Row.PSObject.Properties[$name]
                if ($null -ne $property) { return ,$property.Value }
            }
            return $Default
        }
        function Start-Sleep { param([int]$Seconds) $script:Sleeps.Add($Seconds) }
        function Write-SmartM365EvidenceLog { param($Message, $Level) $script:Logs.Add([pscustomobject]@{Message=$Message;Level=$Level}) }
        $script:ProgressCalls=[Collections.Generic.List[object]]::new()
        function New-SmartM365EvidenceProgress { param($Activity, $Total, $Unit) [pscustomobject]@{Activity=$Activity;Total=$Total;Unit=$Unit} }
        function Write-SmartM365EvidenceProgress { param($Progress, $Processed, $Detail) $script:ProgressCalls.Add([pscustomobject]@{Activity=$Progress.Activity;Total=$Progress.Total;Processed=$Processed;Detail=$Detail}); $false }
        function Invoke-SmartM365Preflight { throw 'Unexpected preflight in synthetic visible group collection.' }
        function Get-MgBetaDeviceManagementConfigurationPolicy {
            [CmdletBinding()] param([switch]$All)
            if ($script:FailPolicies) { throw 'Synthetic policy failure' }
        }
        function Get-MgBetaDeviceManagementDeviceConfiguration { [CmdletBinding()] param([switch]$All) }
        function Get-MgBetaDeviceManagementDeviceCompliancePolicy { [CmdletBinding()] param([switch]$All) }
        function Get-MgBetaDeviceManagementWindowsFeatureUpdateProfile { [CmdletBinding()] param([switch]$All) }
        function Get-MgBetaDeviceManagementWindowsQualityUpdateProfile { [CmdletBinding()] param([switch]$All) }
        function Assert-SmartM365CsvDataCompleteness { param($Data, $BaseFileName, $Columns) }
        function Export-SmartM365EvidenceDataset {
            param($Runtime, $Name, $Rows, $Columns, [switch]$NoWeeklyHistory, [switch]$SingleSerialization)
            if (-not $NoWeeklyHistory -or -not $SingleSerialization) { throw 'Export optimization/history contract changed.' }
            $script:Exports[$Name] = [pscustomobject]@{Rows=@($Rows);Columns=@($Columns)}
        }
        function Set-SmartM365CmdbSourceScope { param($CompleteScope, $Scope, $Qualifications) $script:Scope=$Scope; $script:Qualifications=@($Qualifications) }
        function Invoke-SyntheticCatalog {
            $MaxItems = 0; $MembershipBatchSize = $script:BatchSize; $VerifyBatchSample = $script:VerifySample
            try { & $script:Block } catch { $script:ErrorText = $_.Exception.Message }
            [pscustomobject]@{Exports=$script:Exports;GroupCalls=$script:GroupCalls;MemberCalls=$script:MemberCalls;BatchCalls=$script:BatchCalls;
                             Properties=$script:Properties;Scope=$script:Scope;ErrorText=$script:ErrorText;
                             ParentCalls=$script:ParentCalls;Sleeps=$script:Sleeps.ToArray();Logs=$script:Logs.ToArray();Qualifications=$script:Qualifications;
                             CallsByGroup=$script:CallsByGroup;ProgressCalls=$script:ProgressCalls.ToArray()}
        }
    } -ArgumentList @($Groups, $collectionBlock, [bool]$FailMembers, [bool]$DuplicateMember, [bool]$FailPolicies,
        $Member404Count, $ParentResults, [bool]$Reappears, [bool]$FailFinalCatalog, [bool]$DuplicateFinalCatalog, [bool]$CodeOnly404, $MemberStatus, $ErrorShape, $MemberErrors,
        $BatchSize, $VerifySample, $BatchMode)
    try { & $fixture { Invoke-SyntheticCatalog } }
    finally { Remove-Module $fixture -ErrorAction SilentlyContinue }
}
$group = [pscustomobject]@{Id='group-one';Visibility='Private';DisplayName="Group, quoted`nsecond line";
    MailEnabled=$false;SecurityEnabled=$true;GroupTypes=@('DynamicMembership','Unified');OnPremisesSecurityIdentifier='S-1-5-21-1-2-3-513'}
$empty = [pscustomobject]@{Id='group-empty';Visibility='Public';DisplayName='Empty group';MailEnabled=$true;
    SecurityEnabled=$false;GroupTypes=@();OnPremisesSecurityIdentifier=$null}
$result = Invoke-CatalogFixture @($group, $empty)
Assert-Catalog (-not $result.ErrorText) 'Complete synthetic group collection failed.'
Assert-Catalog ($result.GroupCalls -eq 1 -and $result.MemberCalls -eq 2) 'Catalog caused an additional group or membership enumeration.'
Assert-Catalog ($result.Exports.Count -eq 4) 'Existing four CSV exports changed.'
Assert-Catalog ($result.Scope -ceq 'CMDB:group_scope,group_members,policies,policy_assignments') 'Consumer receipt scope changed.'
foreach ($property in @('id','visibility','displayName','mailEnabled','securityEnabled','groupTypes','onPremisesSecurityIdentifier')) {
    Assert-Catalog ($result.Properties -contains $property) "Native property not requested: $property"
}
$scope = $result.Exports['M365_EntraGroupMembershipScope']
$members = $result.Exports['M365_EntraGroupMemberships_All'].Rows
Assert-Catalog ($scope.Rows.Count -eq 2 -and $members.Count -eq 2) 'Group or member rows were lost.'
$first = $scope.Rows[0]
Assert-Catalog ($first.DisplayName -ceq $group.DisplayName) 'Native multiline display name changed.'
Assert-Catalog (-not $first.MailEnabled -and $first.SecurityEnabled) 'Native false/true flags changed.'
Assert-Catalog ($first.GroupTypes -ceq 'DynamicMembership;Unified') 'Native group types changed.'
Assert-Catalog ($first.OnPremisesSecurityIdentifier -ceq $group.OnPremisesSecurityIdentifier) 'Native synchronized SID changed.'
Assert-Catalog ($first.MemberCount -eq 2 -and $scope.Rows[1].MemberCount -eq 0) 'Exact or empty member counts changed.'
Assert-Catalog ($scope.Rows[1].GroupTypes -ceq '' -and $null -eq $scope.Rows[1].OnPremisesSecurityIdentifier) 'Missing evidence was invented.'
foreach ($member in $members) {
    Assert-Catalog ($member.RunId -ceq $first.RunId -and $member.CollectedAtUtc -ceq $first.CollectedAtUtc) 'Catalog and members do not share row lineage.'
}
Assert-Catalog ([datetimeoffset]$first.GroupCollectedAtUtc -le [datetimeoffset]$first.CollectedAtUtc) 'Catalog date is after membership acquisition.'
foreach ($column in @('GroupId','Visibility','MemberCount','MemberCollectionStatus','RunId','CollectedAtUtc',
                     'DisplayName','MailEnabled','SecurityEnabled','GroupTypes','OnPremisesSecurityIdentifier','GroupCollectedAtUtc')) {
    Assert-Catalog ($scope.Columns -contains $column) "Export column missing: $column"
}
$membershipProgress = @($result.ProgressCalls | Where-Object Activity -eq 'Direct membership')
Assert-Catalog ($membershipProgress.Count -eq 2 -and ($membershipProgress.Processed -join ',') -ceq '0,1' -and $membershipProgress[0].Total -eq 2) 'Membership progress is not checked once per group with the completed count.'
Assert-Catalog ($membershipProgress[1].Detail -ceq 'membership rows=2; absent groups=0') "Membership progress detail changed: $($membershipProgress[1].Detail)"
Assert-Catalog (@($result.Logs | Where-Object { $_.Message -match '^Entra group catalog read in .* min: 2 group\(s\)\.$' }).Count -eq 1) 'Group catalog duration line missing.'
Assert-Catalog (@($result.Logs | Where-Object { $_.Message -match '^Publishing M365_EntraGroupMemberships_All: 2 row\(s\)\.$' }).Count -eq 1) 'Export start line missing.'
$zero = Invoke-CatalogFixture @()
Assert-Catalog (-not $zero.ErrorText -and $zero.Exports['M365_EntraGroupMembershipScope'].Rows.Count -eq 0) 'Successful zero collection failed.'
Assert-Catalog ($zero.Exports['M365_EntraGroupMembershipScope'].Columns.Count -eq 12) 'Empty enriched schema lost headers.'
foreach ($case in @(
    @{Groups=@($group,$group);Pattern='duplicate Entra group'},
    @{Groups=@($group);FailMembers=$true;Pattern='Synthetic membership failure'},
    @{Groups=@($group);DuplicateMember=$true;Pattern='duplicate Entra member'},
    @{Groups=@($group);FailPolicies=$true;Pattern='Synthetic policy failure'}
)) {
    $pattern=$case.Pattern; $arguments=$case.Clone(); $arguments.Remove('Pattern')
    $failed=Invoke-CatalogFixture @arguments
    Assert-Catalog ($failed.ErrorText -match $pattern -and $failed.Exports.Count -eq 0) "Failed/duplicate acquisition contract: expected=$pattern; actual=$($failed.ErrorText); exports=$($failed.Exports.Count)."
}
foreach ($count in @(1,2)) {
    $recovered=Invoke-CatalogFixture @($group,$empty) -Member404Count $count
    Assert-Catalog (-not $recovered.ErrorText -and $recovered.Exports.Count -eq 4) 'Transient 404 did not recover.'
    Assert-Catalog ($recovered.GroupCalls -eq 1 -and $recovered.ParentCalls -eq 0 -and $recovered.MemberCalls -eq (2+$count)) 'Recovered traversal made unexpected existence calls.'
    $rows=$recovered.Exports['M365_EntraGroupMemberships_All'].Rows
    Assert-Catalog ($rows.Count -eq 2 -and @($rows | Where-Object MemberId -eq 'discarded-partial-member').Count -eq 0) 'Failed pagination leaked partial membership rows.'
    Assert-Catalog (($recovered.Sleeps -join ',') -ceq $(if($count -eq 1){'5'}else{'5,15'})) 'Membership retries are not bounded to approved delays.'
}
foreach ($codeOnly in @($false,$true)) {
    $gone=Invoke-CatalogFixture @($group,$empty) -Member404Count 9 -CodeOnly404:$codeOnly
    Assert-Catalog (-not $gone.ErrorText -and $gone.Exports.Count -eq 4) 'Corroborated absent group blocked successful collection.'
    Assert-Catalog ($gone.GroupCalls -eq 2 -and $gone.ParentCalls -eq 2 -and $gone.MemberCalls -eq 4) 'Absence verification did not use three traversals, two probes and one complete catalog.'
    Assert-Catalog (($gone.Sleeps -join ',') -ceq '5,15,15') 'Absence verification delay changed.'
    $catalog=$gone.Exports['M365_EntraGroupMembershipScope'].Rows
    Assert-Catalog ($catalog.Count -eq 1 -and $catalog[0].GroupId -ceq 'group-empty') 'Excluded group was retained as empty or another group was lost.'
    Assert-Catalog ($gone.Exports['M365_EntraGroupMemberships_All'].Rows.Count -eq 0) 'Absent group retained partial members.'
    Assert-Catalog (@($gone.Logs | Where-Object { $_.Level -eq 'WARNING' -and $_.Message -match 'group-one' }).Count -eq 1) 'Absent group warning lacks its native identity.'
    Assert-Catalog (($gone.Qualifications -join ' ') -match 'group-one.*parent 404s=2') 'Current receipt qualifications do not trace exclusion.'
}
foreach ($shape in @('ResponseStatus','ResponseObject','Inner')) {
    $gone=Invoke-CatalogFixture @($group,$empty) -Member404Count 9 -ErrorShape $shape
    Assert-Catalog (-not $gone.ErrorText -and $gone.ParentCalls -eq 2 -and $gone.Exports.Count -eq 4) "Structured SDK 404 not recognized: $shape; $($gone.ErrorText)"
}
$allGone=Invoke-CatalogFixture @($group) -Member404Count 9
Assert-Catalog (-not $allGone.ErrorText -and $allGone.Exports['M365_EntraGroupMembershipScope'].Rows.Count -eq 0 -and $allGone.Exports['M365_EntraGroupMembershipScope'].Columns.Count -eq 12) 'Corroborated zero remaining groups lost the explicit schema.'
$policyFailureAfterAbsence=Invoke-CatalogFixture @($group,$empty) -Member404Count 9 -FailPolicies
Assert-Catalog ($policyFailureAfterAbsence.ErrorText -match 'policy failure' -and $policyFailureAfterAbsence.Exports.Count -eq 0 -and -not $policyFailureAfterAbsence.Scope) 'Group exclusion bypassed a later required policy failure.'
foreach ($case in @(
    @{ParentResults=@('Exists');Pattern='still exists'},
    @{ParentResults=@('Absent','Exists');Pattern='still exists'},
    @{ParentResults=@('Empty');Pattern='Ambiguous'},
    @{ParentResults=@('WrongId');Pattern='Ambiguous'},
    @{ParentResults=@('Forbidden');Pattern='forbidden'},
    @{ParentResults=@('Unavailable');Pattern='parent failure'},
    @{Reappears=$true;Pattern='reappeared'},
    @{FailFinalCatalog=$true;Pattern='final catalog failure'},
    @{DuplicateFinalCatalog=$true;Pattern='duplicate identity'}
)) {
    $pattern=$case.Pattern; $arguments=$case.Clone(); $arguments.Remove('Pattern')
    $ambiguous=Invoke-CatalogFixture @($group,$empty) -Member404Count 9 @arguments
    Assert-Catalog ($ambiguous.ErrorText -match $pattern -and $ambiguous.Exports.Count -eq 0 -and -not $ambiguous.Scope) 'Ambiguous absence or failed verification published canonical evidence.'
}
foreach ($status in @(401,403)) {
    $other=Invoke-CatalogFixture @($group,$empty) -MemberStatus $status
    Assert-Catalog ($other.Exports.Count -eq 0 -and $other.MemberCalls -eq 1 -and $other.ParentCalls -eq 0 -and $other.Sleeps.Count -eq 0) 'Non-404 error was treated as group disappearance.'
}
# Throttling or service errors left after SDK retries are transient: three complete traversals, then fail closed.
foreach ($status in @(429,503)) {
    $other=Invoke-CatalogFixture @($group,$empty) -MemberStatus $status
    Assert-Catalog ($other.Exports.Count -eq 0 -and $other.MemberCalls -eq 3 -and $other.ParentCalls -eq 0 -and ($other.Sleeps -join ',') -ceq '20,60' -and $other.ErrorText -match 'after three transient failures') "Transient HTTP $status was not retried then failed closed: $($other.ErrorText)"
}
# A DNS outage (2026-12-15) restarts the traversal instead of failing the run.
$dnsRecovered=Invoke-CatalogFixture @($empty,$group) -MemberErrors @('Dns','Success')
Assert-Catalog (-not $dnsRecovered.ErrorText -and $dnsRecovered.Exports.Count -eq 4 -and $dnsRecovered.CallsByGroup['group-one'] -eq 2 -and $dnsRecovered.ParentCalls -eq 0) "DNS failure was not retried: $($dnsRecovered.ErrorText)"
Assert-Catalog (($dnsRecovered.Sleeps -join ',') -ceq '20' -and @($dnsRecovered.Logs | Where-Object { $_.Message -match 'GroupId=group-one; reason=Transient \(No such host is known' }).Count -eq 1) 'DNS retry delay or diagnostics changed.'
Assert-Catalog (@($dnsRecovered.Exports['M365_EntraGroupMemberships_All'].Rows | Where-Object MemberId -eq 'discarded-pagination-member').Count -eq 0) 'Pages from the failed DNS attempt leaked into the export.'
$dnsFailed=Invoke-CatalogFixture @($empty,$group) -MemberErrors @('Dns','Dns','Dns')
Assert-Catalog ($dnsFailed.ErrorText -match 'GroupId=group-one; attempt=3/3' -and $dnsFailed.Exports.Count -eq 0 -and -not $dnsFailed.Scope -and $dnsFailed.ParentCalls -eq 0 -and ($dnsFailed.Sleeps -join ',') -ceq '20,60') 'Persistent DNS failure did not fail closed after three traversals.'
foreach ($kind in @('InvalidPageToken','CodeOnlyPageToken','DirectoryPageToken','WrappedPageToken')) {
    foreach ($count in @(1,2)) {
        $sequence=@(1..$count | ForEach-Object { $kind }) + @('Success')
        $pageRecovered=Invoke-CatalogFixture @($empty,$group) -MemberErrors $sequence
        Assert-Catalog (-not $pageRecovered.ErrorText -and $pageRecovered.Exports.Count -eq 4) "Page-token traversal was not restarted: $kind; $($pageRecovered.ErrorText)"
        Assert-Catalog ($pageRecovered.CallsByGroup['group-empty'] -eq 1 -and $pageRecovered.CallsByGroup['group-one'] -eq (1+$count)) 'Pagination recovery restarted a previously completed group.'
        Assert-Catalog ($pageRecovered.ParentCalls -eq 0 -and $pageRecovered.GroupCalls -eq 1) 'Pagination recovery entered absence verification.'
        $pageRows=$pageRecovered.Exports['M365_EntraGroupMemberships_All'].Rows
        Assert-Catalog ($pageRows.Count -eq 2 -and @($pageRows | Where-Object MemberId -eq 'discarded-pagination-member').Count -eq 0) 'Rejected pages leaked into the recovered membership export.'
        $pageScope=$pageRecovered.Exports['M365_EntraGroupMembershipScope'].Rows
        Assert-Catalog ($pageScope.Count -eq 2 -and $pageScope[1].MemberCount -eq 2) 'Recovered pagination lost or fabricated group coverage.'
        Assert-Catalog (($pageRecovered.Sleeps -join ',') -ceq $(if($count -eq 1){'5'}else{'5,15'})) 'Pagination delay or attempt budget changed.'
        Assert-Catalog (@($pageRecovered.Logs | Where-Object { $_.Message -match 'GroupId=group-one; reason=InvalidPageToken; attempt=' }).Count -eq $count) 'Pagination retry diagnostics omit the affected group or attempt.'
        Assert-Catalog (($pageRecovered.Qualifications -join ' ') -notmatch 'excluded') 'Recovered pagination was described as an exclusion.'
    }
}
foreach ($sequence in @(
    ,@('InvalidPageToken','NotFound','Success')
    ,@('NotFound','InvalidPageToken','Success')
)) {
    $mixed=Invoke-CatalogFixture @($empty,$group) -MemberErrors $sequence
    Assert-Catalog (-not $mixed.ErrorText -and $mixed.Exports.Count -eq 4 -and $mixed.ParentCalls -eq 0) "Recoverable mixed errors: sequence=$($sequence -join ','); error=$($mixed.ErrorText); exports=$($mixed.Exports.Count)."
}
foreach ($sequence in @(
    ,@('InvalidPageToken','InvalidPageToken','InvalidPageToken')
    ,@('InvalidPageToken','NotFound','NotFound')
    ,@('NotFound','InvalidPageToken','NotFound')
    ,@('NotFound','NotFound','InvalidPageToken')
)) {
    $failedPage=Invoke-CatalogFixture @($empty,$group) -MemberErrors $sequence
    Assert-Catalog ($failedPage.ErrorText -match 'GroupId=group-one.*no group exclusion permitted' -and $failedPage.Exports.Count -eq 0 -and -not $failedPage.Scope) 'Terminal pagination did not fail closed with the affected group identity.'
    Assert-Catalog ($failedPage.CallsByGroup['group-one'] -eq 3 -and $failedPage.ParentCalls -eq 0 -and $failedPage.GroupCalls -eq 1) 'Mixed errors or retry exhaustion entered group exclusion.'
    Assert-Catalog (($failedPage.Sleeps -join ',') -ceq '5,15') 'Terminal pagination exceeded the restart budget.'
}
foreach ($kind in @('GenericBadRequest','ForbiddenPageToken','UnknownPageToken')) {
    $notPaging=Invoke-CatalogFixture @($group) -MemberErrors @($kind)
    Assert-Catalog ($notPaging.ErrorText -match 'GroupId=group-one; attempt=1/3' -and $notPaging.MemberCalls -eq 1 -and $notPaging.Sleeps.Count -eq 0 -and $notPaging.ParentCalls -eq 0 -and $notPaging.Exports.Count -eq 0) "Unqualified error was retried or excluded: $kind"
}
foreach ($option in @('DuplicateMember','FailPolicies')) {
    $switches=@{$option=$true}
    $lateFailure=Invoke-CatalogFixture @($empty,$group) -MemberErrors @('InvalidPageToken','Success') @switches
    Assert-Catalog ($lateFailure.ErrorText -and $lateFailure.Exports.Count -eq 0 -and -not $lateFailure.Scope) 'Recovered pagination weakened downstream duplicate or policy validation.'
}
function Get-BatchMemberSignature($Result) {
    (@($Result.Exports['M365_EntraGroupMemberships_All'].Rows | ForEach-Object { '{0}|{1}|{2}|{3}|{4}' -f $_.GroupId, $_.MemberId, $_.MemberType, $_.MembershipKind, $_.CollectionStatus }) -join ';') +
    '#' + (@($Result.Exports['M365_EntraGroupMembershipScope'].Rows | ForEach-Object { '{0}|{1}|{2}' -f $_.GroupId, $_.MemberCount, $_.MemberCollectionStatus }) -join ';')
}
# Graph $batch: same published rows as the sequential reference; anything not a complete 200 page falls back.
$reference = Invoke-CatalogFixture @($group,$empty)
$referenceSignature = Get-BatchMemberSignature $reference
foreach ($size in @(20,1)) {
    $batched = Invoke-CatalogFixture @($group,$empty) -BatchSize $size
    Assert-Catalog (-not $batched.ErrorText -and $batched.Exports.Count -eq 4) "Batch collection failed: $($batched.ErrorText)"
    Assert-Catalog ($batched.MemberCalls -eq 0 -and $batched.BatchCalls -eq $(if($size -eq 1){2}else{1}) -and $batched.Sleeps.Count -eq 0) 'Batch size or sequential traversal count changed.'
    Assert-Catalog ((Get-BatchMemberSignature $batched) -ceq $referenceSignature) 'Batch rows differ from the sequential reference.'
    $batchScope = $batched.Exports['M365_EntraGroupMembershipScope'].Rows
    foreach ($row in $batched.Exports['M365_EntraGroupMemberships_All'].Rows) {
        Assert-Catalog ($row.CollectedAtUtc -ceq $batchScope[0].CollectedAtUtc -and $row.RunId -ceq 'synthetic-runtime-run') 'Batch rows lost lineage.'
    }
    Assert-Catalog ((@($batched.ProgressCalls | Where-Object Activity -eq 'Direct membership').Processed -join ',') -ceq '0,1') 'Batch mode changed per-group progress.'
    Assert-Catalog (@($batched.Logs | Where-Object { $_.Message -match 'batchRequests=\d+; groupsServedByBatch=2; sequential fallbacks: paged=0; nonSuccess=0; throttledAfterRetries=0; failedBatchRequests=0\.' }).Count -eq 1) 'Batch summary line missing.'
}
$sequentialOnly = Invoke-CatalogFixture @($group,$empty) -BatchSize 0
Assert-Catalog ($sequentialOnly.BatchCalls -eq 0 -and $sequentialOnly.MemberCalls -eq 2 -and @($sequentialOnly.Logs | Where-Object Message -match 'sequential traversal \(MembershipBatchSize=0\)').Count -eq 1) 'MembershipBatchSize 0 did not keep the sequential method.'
foreach ($case in @(
    @{Mode='NextLink';Batch=1;Member=1;Sleeps='';Stat='paged=1'},
    @{Mode='NotFound';Batch=1;Member=1;Sleeps='';Stat='nonSuccess=1'},
    @{Mode='Throttle';Batch=3;Member=1;Sleeps='5,10';Stat='throttledAfterRetries=1'},
    @{Mode='ThrottleOnce';Batch=2;Member=0;Sleeps='5';Stat='groupsServedByBatch=2'},
    @{Mode='PostFailure';Batch=1;Member=2;Sleeps='';Stat='failedBatchRequests=1'},
    @{Mode='Malformed';Batch=1;Member=2;Sleeps='';Stat='failedBatchRequests=1'}
)) {
    $fallback = Invoke-CatalogFixture @($group,$empty) -BatchSize 20 -BatchMode $case.Mode
    Assert-Catalog (-not $fallback.ErrorText -and (Get-BatchMemberSignature $fallback) -ceq $referenceSignature) "Batch fallback changed published rows: $($case.Mode); $($fallback.ErrorText)"
    Assert-Catalog ($fallback.BatchCalls -eq $case.Batch -and $fallback.MemberCalls -eq $case.Member -and ($fallback.Sleeps -join ',') -ceq $case.Sleeps) "Batch fallback calls changed: $($case.Mode); batch=$($fallback.BatchCalls); member=$($fallback.MemberCalls); sleeps=$($fallback.Sleeps -join ',')"
    Assert-Catalog (@($fallback.Logs | Where-Object { $_.Message -match "batch summary: .*$($case.Stat)" }).Count -eq 1) "Batch fallback was not counted: $($case.Mode)"
}
# A batch 404 keeps the sequential retry, parent probes and corroborated absence rules.
$batchGone = Invoke-CatalogFixture @($group,$empty) -BatchSize 20 -BatchMode NotFound -Member404Count 9
Assert-Catalog (-not $batchGone.ErrorText -and $batchGone.ParentCalls -eq 2 -and $batchGone.GroupCalls -eq 2 -and ($batchGone.Sleeps -join ',') -ceq '5,15,15') 'Batch 404 bypassed sequential absence verification.'
Assert-Catalog ($batchGone.Exports['M365_EntraGroupMembershipScope'].Rows.Count -eq 1) 'Batch 404 group was not excluded as in sequential mode.'
$batchFailure = Invoke-CatalogFixture @($group,$empty) -BatchSize 20 -BatchMode NextLink -FailMembers
Assert-Catalog ($batchFailure.ErrorText -match 'Synthetic membership failure' -and $batchFailure.Exports.Count -eq 0) 'Sequential fallback failure did not fail closed.'
$batchDuplicate = Invoke-CatalogFixture @($group,$group) -BatchSize 20
Assert-Catalog ($batchDuplicate.ErrorText -match 'duplicate Entra group' -and $batchDuplicate.Exports.Count -eq 0) 'Batch mode skipped duplicate group validation.'
# In-run qualification sample.
$verified = Invoke-CatalogFixture @($group,$empty) -BatchSize 20 -VerifySample 2
Assert-Catalog (-not $verified.ErrorText -and $verified.MemberCalls -eq 2 -and (Get-BatchMemberSignature $verified) -ceq $referenceSignature) 'Verification sample changed the collection.'
Assert-Catalog (@($verified.Logs | Where-Object { $_.Level -eq 'SUCCESS' -and $_.Message -match '^Batch membership verification PASS: sampled=2; compared=2; identical=2; different=0; sampledButSequential=0\.$' }).Count -eq 1) 'Verification PASS summary missing.'
$different = Invoke-CatalogFixture @($group,$empty) -BatchSize 20 -VerifySample 2 -BatchMode Different
Assert-Catalog (-not $different.ErrorText -and (Get-BatchMemberSignature $different) -ceq $referenceSignature) 'A verification difference did not publish the sequential reference.'
Assert-Catalog (@($different.Logs | Where-Object { $_.Level -eq 'WARNING' -and $_.Message -match 'GroupId=group-one; batchMembers=1; sequentialMembers=2' }).Count -eq 1) 'Verification difference lacks the group identity.'
Assert-Catalog (@($different.Logs | Where-Object { $_.Level -eq 'WARNING' -and $_.Message -match '^Batch membership verification FAIL: .*different=1;' }).Count -eq 1) 'Verification FAIL summary missing.'
$unsampled = Invoke-CatalogFixture @($group,$empty) -BatchSize 20 -BatchMode Different
Assert-Catalog ($unsampled.MemberCalls -eq 0 -and @($unsampled.Logs | Where-Object Message -match 'verification').Count -eq 0) 'Verification ran without a sample.'
Write-Output "PASS: $script:checks offline catalog/membership checks. No collectors, APIs, mail or live writes."

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDLPY0fF7cJIwuZ
# YKQgdlXPr/S/P3qTr2U8MBWCnVmodaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINa820ly/EjpclbDT3jAFXRhVU5FWw1AImfNm3OfkL74MA0GCSqG
# SIb3DQEBAQUABIIBgCF6YI+cNfOFfkbOh84p2GZSZnXFwMBmPsMazpzktEV+bjsx
# r2ORc/haXHJ5r2tqU1inYhNmRC4xoOpKACMy+WI27rlpSLkjDKqCg/0pDwDo5soz
# hcFGvu9qK4ObGxzsT+PIZC2B5YuqtKYyBEO98CaeTm2gASMBEquDmzxl5P0gV5q2
# 2oy4ffV6nNCgo9ezmpC4VOimtHpfjNfq1IaBeUTGgXgd9v15eV3a37XdY/saRyAL
# mPiHRmuQGgTXlLIsptyhAyfVqghwW+oReRLZ3Q32MKNXSLd6xiPhv7dXAYsl5BWa
# 9bziHqSHeQF+lnFU0aHRVrUYXHrMF3tDHtYq9aHyN/lbsjgYNd4fzUIkUsrhx6+i
# VnQca9QwUN2ptxiLYHfGQs4OrgipgI6TLdJNI62iSWaUy7b9pIghngm6NbcTgOk6
# AInrt1dqaEsINA6FrK3JPoFy1nmTIbE1n0EWT+GRThFGwPc/vn68r8iggQWNLUEb
# ctP/DB6rm49Nv3THqqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjExMTAxMjM1
# NDZaMC8GCSqGSIb3DQEJBDEiBCAbIimF1GtCk9OOI1b9PTz5sawqev4sQVDOH3iL
# A/6y4DANBgkqhkiG9w0BAQEFAASCAgCNld4FdusKA7nDF0OITn6V38l34M1uG01N
# m9DIB/bIOnznMKL+zN3iCHetNIcsN0r4Fkd2DzXTb3ttEpx06CfheFocqsupnm/E
# dgUg7znzkssQ515J/U+/bggdcCILnq1oC44q0SFC+Z0+axSR4zxBf0YxxgZzdqF7
# CZ4bg5KZJ8iG7xWtiVP+Yb/DIKjLl/U33kK9esXOijG1w7cUoOE4wdIqSmhMGlIw
# b5mviOSqPa7+BpmkZCpIjTTwgrs3RryDG+j4RnA3m2aLzK4efu0h20Oj49MgcX/c
# lVAtmgE/ynh5Pxc0IY8G1CEHgLo2UwSUld270hmQBjL7JzVPUpfd9uHT3ePcPFlt
# DEfrzFdGyGaWgMzw+iDFpXByA1o3tbEv1kj0dkFY3KW4VTwssvneHuyqSSXB0aEm
# /KvqELcoebodeB0geAtrhLGj+141mWjA+efaT6taO9nehhMyw0b8fQLw25UI4UF2
# 0VTSpSHXVYHv5COvBwR2extIymlFqpFF0ly2fTEVV9oTW//MhDSt1icGWN7aBAnD
# V6dud3TnrTnbNIezmpF8m/ratPLK00woAGaTq6X+MPIdZKnb5qD4ROZsylozyD17
# rIrahPfy8Q9eskMzzbNR1TVaondrupNCbw5y61xBnlMphx8S386lyBcjHMghT25y
# rasIsrTwOg==
# SIG # End signature block
