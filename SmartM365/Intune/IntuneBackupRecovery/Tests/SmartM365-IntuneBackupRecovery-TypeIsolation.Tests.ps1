#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of two 0.3.0 decisions. 1) The AssignmentsPending exception and the long
    assignment read waits of device configurations and update rings are removed: the late
    assignments of global-run7 to run9 were a key mismatch (intent), and global-run10 verified
    the assignments of types 3 and 7 at the first read. The catalog, the campaign tool and the
    engine refuse the removed settings. 2) A write campaign isolates a type whose step fails on
    its own result: its later steps and those of the types depending on it are not run, the
    rollbacks of the types its objects may reference are kept, the other types go on. Safety
    failures still stop the whole campaign; no write is ever repeated.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Protection.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Compare.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    Import-Module (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveValidation.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveCampaign.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Tools\GlobalCampaign\SmartM365.IntuneBackupRecovery.GlobalCampaign.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    $script:LogLines = [Collections.Generic.List[string]]::new()
    Set-IbrLogSink -Sink { param($Line) $script:LogLines.Add([string]$Line) } -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    Initialize-IbrFakeWritableGraph
    $script:BackupPath = (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 21, 9, 0, 0, [DateTimeKind]::Utc))).Path
    $script:Source = Import-IbrRestoreSource -Path $script:BackupPath -Catalog $script:Catalog
    $script:ConfigId = 'dc000001-3a4b-4c5d-8e9f-0a1b2c3d4ea1'
    $script:ConfigKey = @($script:Source.Items | Where-Object { $_.TypeKey -eq 'DeviceConfiguration' -and $_.DisplayName -eq 'Contoso OMA custom' })[0].Key
    $script:ConfigType = @($script:Catalog.types | Where-Object key -eq 'DeviceConfiguration')[0]
    $script:Backups = @{ G1 = 'g1'; G2 = 'g2'; G3 = 'g3'; G4 = 'g4' }

    function Invoke-ConfigAssignRun([int]$StaleCount) {
        $read = '^GET beta /deviceManagement/deviceConfigurations/' + $script:ConfigId + '/assignments'
        $write = '^POST beta /deviceManagement/deviceConfigurations/' + $script:ConfigId + '/assign'
        $id = $script:ConfigId
        Initialize-IbrFakeWritableGraph -Mutate {
            param($store)
            $store.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments'].Clear()
            if ($StaleCount -gt 0) { $store.StaleReads[$read] = @{ Count = $StaleCount; After = $write } }
        }.GetNewClosure()
        $script:LogLines.Clear()
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object { $_.key -in @($script:Source.Items.TypeKey) })
        $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:SourceTenant
        $plan = New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -TargetEnvironment 'Test' -AllowUnvalidatedTypes -IncludeKey @($script:ConfigKey) -Mode AssignmentsOnly
        $run = Invoke-IbrRestorePlan -Plan $plan -Source $script:Source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $TestDrive 'runs') -Confirm:$false
        return [pscustomobject]@{ Run = $run; Item = @($run.Items | Where-Object { $_.typeKey -eq 'DeviceConfiguration' -and $_.displayName -eq 'Contoso OMA custom' })[0] }
    }
}

AfterAll { Clear-IbrFakeGraph; Set-IbrLogSink -Sink $null -Console $false; Remove-Variable -Name IbrIsolationTest -Scope Global -ErrorAction SilentlyContinue }

Describe 'AssignmentsPending and the long waits are removed' {
    It 'no type of the catalog declares assignment read waits or a pending exception, and a pending block is refused' {
        $real = Import-IbrCatalog -Path (Join-Path $script:AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
        @($real.types | Where-Object { $null -ne $_.restore -and $null -ne $_.restore.PSObject.Properties['assignmentReads'] }).Count | Should -Be 0
        $type = $script:ConfigType | ConvertTo-Json -Depth 30 | ConvertFrom-Json
        $type.restore | Add-Member -NotePropertyName assignmentReads -NotePropertyValue ([pscustomobject]@{ delaysSeconds = @(5); reason = 'test'; pending = [pscustomobject]@{ deadlineMinutes = 60; intervalSeconds = 60; reason = 'test' } }) -Force
        @(Test-IbrRestoreSpec -Type $type | Where-Object { $_ -like '*pending is no longer supported*' }).Count | Should -Be 1
    }

    It 'the engine has no pending switch, status or check any more' {
        (Get-Command Invoke-IbrRestorePlan).Parameters.ContainsKey('AllowAssignmentsPending') | Should -BeFalse
        (Get-Command Invoke-IbrLiveRestoreScenario).Parameters.ContainsKey('AllowAssignmentsPending') | Should -BeFalse
        Get-Command Test-IbrPendingAssignment -ErrorAction SilentlyContinue | Should -BeNullOrEmpty
        Get-Command Resolve-IbrLiveCampaignPendingAssignment -ErrorAction SilentlyContinue | Should -BeNullOrEmpty
    }

    It 'verifies the assignments of a device configuration at the first read, with one write' {
        $result = Invoke-ConfigAssignRun -StaleCount 0
        $result.Item.validation.status | Should -Be 'Verified'
        $result.Item.validation.readAttempts | Should -Be 1
        @($script:IbrFakeStore.Writes).Count | Should -Be 1
        $result.Run.Status | Should -Be 'Completed'
    }

    It 'keeps Failed after the short default reads when the assignments never show: no pending state, no write repeated' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep { }
        $result = Invoke-ConfigAssignRun -StaleCount 100
        $result.Item.validation.status | Should -Be 'Failed'
        $result.Item.validation.readAttempts | Should -Be 6
        $result.Item.validation.PSObject.Properties['pending'] | Should -BeNullOrEmpty
        @($script:IbrFakeStore.Writes).Count | Should -Be 1
        $result.Run.Status | Should -Be 'CompletedWithErrors'
        @($result.Run.Report.validation.PSObject.Properties.Name + @($result.Run.Report.validation.Keys)) | Should -Not -Contain 'AssignmentsPending'
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 0 -Exactly -ParameterFilter { $Seconds -gt 60 }
    }

    It 'a campaign document that asks for pending assignments is refused, a probe cannot isolate types' {
        $campaign = ConvertTo-IbrLiveCampaign -Document @{ name = 'x'; tenant = 'test'; confirmTenant = $script:TargetTenant; allowAssignmentsPending = $true; steps = @(@{ tool = 'Backup'; scenario = 'f'; phase = 'Final'; includeType = @('DeviceConfiguration') }) }
        @(Test-IbrLiveCampaign -Campaign $campaign | Where-Object { $_ -like '*allowAssignmentsPending is no longer supported*' }).Count | Should -Be 1
        $probe = ConvertTo-IbrLiveCampaign -Document @{ name = 'p'; tenant = 'test'; confirmTenant = $script:TargetTenant; probe = $true; isolateTypeFailures = $true; steps = @(@{ tool = 'Backup'; scenario = 'f'; phase = 'Final'; includeType = @('DeviceConfiguration') }) }
        @(Test-IbrLiveCampaign -Campaign $probe | Where-Object { $_ -like '*isolateTypeFailures is not allowed in a probe campaign*' }).Count | Should -Be 1
    }

    It 'the global write campaign isolates type failures with the shared types, the read-only preflight does not' {
        $real = Import-IbrCatalog -Path (Join-Path $script:AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
        $write = New-IbrGlobalCampaign -Catalog $real -Tenant 'test' -ConfirmTenant $script:TargetTenant -Backups $script:Backups -PrerequisiteInventory 'inv.json'
        $write.isolateTypeFailures | Should -BeTrue
        @($write.sharedTypes) | Should -Be @('ScopeTag', 'AssignmentFilter')
        $write.Contains('allowAssignmentsPending') | Should -BeFalse
        (New-IbrGlobalCampaign -Catalog $real -Tenant 'test' -ConfirmTenant $script:TargetTenant -Backups $script:Backups -PrerequisiteInventory 'inv.json' -PreflightOnly).isolateTypeFailures | Should -BeFalse
    }
}

Describe 'Type isolation plan' {
    BeforeAll {
        $script:IsoCampaign = ConvertTo-IbrLiveCampaign -Document @{
            name = 'iso'; tenant = 'test'; confirmTenant = $script:TargetTenant; isolateTypeFailures = $true; sharedTypes = @('ScopeTag', 'AssignmentFilter'); steps = @()
            types = @(@{ typeKey = 'ScopeTag'; dependsOn = @() }, @{ typeKey = 'AssignmentFilter'; dependsOn = @() }, @{ typeKey = 'AppCategory'; dependsOn = @() }, @{ typeKey = 'AppWithoutContent'; dependsOn = @('AppCategory') }, @{ typeKey = 'DeviceConfiguration'; dependsOn = @() })
        }
    }

    It 'blocks the failed type and the types depending on it; holds nothing when no object is left' {
        $plan = Get-IbrLiveCampaignIsolation -Campaign $script:IsoCampaign -TypeKey 'AppCategory'
        @($plan.Blocked) | Should -Be @('AppCategory', 'AppWithoutContent')
        @($plan.Held).Count | Should -Be 0
    }

    It 'holds the rollbacks of the types the blocked types depend on and of the shared types when objects are left' {
        $plan = Get-IbrLiveCampaignIsolation -Campaign $script:IsoCampaign -TypeKey 'AppWithoutContent' -ObjectsLeft
        @($plan.Blocked) | Should -Be @('AppWithoutContent')
        @($plan.Held) | Should -Be @('AppCategory', 'AssignmentFilter', 'ScopeTag')
    }

    It 'blocks every type when a shared type fails' {
        $plan = Get-IbrLiveCampaignIsolation -Campaign $script:IsoCampaign -TypeKey 'ScopeTag' -ObjectsLeft
        @($plan.Blocked) | Should -Be @('AppCategory', 'AppWithoutContent', 'AssignmentFilter', 'DeviceConfiguration', 'ScopeTag')
        @($plan.Held).Count | Should -Be 0
    }

    It 'isolates only a Restore or Rollback step that failed on its own result' {
        $restore = [pscustomobject]@{ TypeKey = 'DeviceConfiguration'; Tool = 'Restore' }
        Test-IbrLiveCampaignIsolable -Step $restore -Status 'Failed' -Problem @('PATCH /beta/x answered HTTP 400') -HasOutcome | Should -BeTrue
        Test-IbrLiveCampaignIsolable -Step $restore -Status 'Stopped' -Problem @('the dry run does not match') -HasOutcome | Should -BeTrue
        Test-IbrLiveCampaignIsolable -Step ([pscustomobject]@{ TypeKey = 'DeviceConfiguration'; Tool = 'Rollback' }) -Status 'Failed' -HasOutcome | Should -BeTrue
        Test-IbrLiveCampaignIsolable -Step $restore -Status 'Failed' | Should -BeFalse -Because 'the step raised before running'
        Test-IbrLiveCampaignIsolable -Step $restore -Status 'Failed' -HasOutcome -SafetyProblem | Should -BeFalse
        Test-IbrLiveCampaignIsolable -Step ([pscustomobject]@{ TypeKey = ''; Tool = 'Backup' }) -Status 'Failed' -HasOutcome | Should -BeFalse
        Test-IbrLiveCampaignIsolable -Step ([pscustomobject]@{ TypeKey = 'DeviceConfiguration'; Tool = 'Verify' }) -Status 'Failed' -HasOutcome | Should -BeFalse
        foreach ($problem in @('write(s) outside the allow list were sent: x', 'the campaign filter refused: x', 'the guard refused: x', 'the write policy refused: x', '3 write(s) sent, the scenario allows 1', 'prerequisite group (id) changed', 'a step without writes sent writes', 'request other than GET: x', 'a write was attempted during the dry run')) {
            Test-IbrLiveCampaignIsolable -Step $restore -Status 'Failed' -Problem @($problem) -HasOutcome | Should -BeFalse -Because $problem
        }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveCampaign Test-IbrLiveSessionExpired { $true }
        Test-IbrLiveCampaignIsolable -Step $restore -Status 'Failed' -Problem @('token expired') -HasOutcome | Should -BeFalse
    }
}

Describe 'Type isolation in the campaign flow' {
    BeforeAll {
        $script:CampaignConfig = Join-Path $TestDrive 'campaign-config.json'
        $config = [ordered]@{
            Tenants = [ordered]@{ test = [ordered]@{ TenantId = $script:TargetTenant; AuthMode = 'Delegated'; DelegatedSignIn = 'Auto'; ClientId = ''; CertificateThumbprint = ''; Environment = 'Test'; Usage = 'BackupAndRestore'; RequireEncryption = $false } }
            Paths   = [ordered]@{ LogDirectory = (Join-Path $TestDrive 'Logs'); BackupRoot = (Join-Path $TestDrive 'Backups'); RunRoot = (Join-Path $TestDrive 'campaign-runs') }
        }
        Set-Content -LiteralPath $script:CampaignConfig -Value (ConvertTo-Json $config -Depth 5) -Encoding utf8NoBOM
        $script:Seams = @{
            Connect    = { param($Config, $TenantProfile, $ConfirmTenant, $Scopes) [void]$Config; [void]$TenantProfile; [pscustomobject]@{ TenantId = $ConfirmTenant; Scopes = @($Scopes) } }
            Disconnect = { }
            Context    = { [pscustomobject]@{ TenantId = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80' } }
        }
        function New-IsolationCampaign([bool]$Isolate) {
            $restore = { param($type, $write) @{ backupPath = 'unused'; mode = 'MissingOnly'; includeKey = @("$type|x"); expectedAction = @("Create:$type"); expectedWrite = @($write) } }
            $rollback = @{ runFolder = 'unused'; expectedOperation = @('CREATE:x'); expectedWrite = @('DELETE /beta/x/{id}') }
            $steps = @(
                (@{ tool = 'Restore'; scenario = 'tag-c'; typeKey = 'ScopeTag'; phase = 'Create'; execute = $true; maxWrites = 1 } + (& $restore 'ScopeTag' 'POST /beta/deviceManagement/roleScopeTags'))
                (@{ tool = 'Restore'; scenario = 'cat-c'; typeKey = 'AppCategory'; phase = 'Create'; execute = $true; maxWrites = 1 } + (& $restore 'AppCategory' 'POST /beta/deviceAppManagement/mobileAppCategories'))
                (@{ tool = 'Restore'; scenario = 'dev-c'; typeKey = 'DeviceConfiguration'; phase = 'Create'; execute = $true; maxWrites = 1 } + (& $restore 'DeviceConfiguration' 'POST /beta/deviceManagement/deviceConfigurations'))
                (@{ tool = 'Restore'; scenario = 'web-c'; typeKey = 'AppWithoutContent'; phase = 'Create'; execute = $true; maxWrites = 1 } + (& $restore 'AppWithoutContent' 'POST /beta/deviceAppManagement/mobileApps'))
                (@{ tool = 'Restore'; scenario = 'dev-u-dry'; typeKey = 'DeviceConfiguration'; phase = 'Update' } + (& $restore 'DeviceConfiguration' 'PATCH /beta/deviceManagement/deviceConfigurations/{id}'))
                (@{ tool = 'Rollback'; scenario = 'web-rc'; typeKey = 'AppWithoutContent'; phase = 'Rollback'; execute = $true; maxWrites = 1 } + $rollback)
                (@{ tool = 'Rollback'; scenario = 'dev-rc'; typeKey = 'DeviceConfiguration'; phase = 'Rollback'; execute = $true; maxWrites = 1 } + $rollback)
                (@{ tool = 'Rollback'; scenario = 'cat-rc'; typeKey = 'AppCategory'; phase = 'Rollback'; execute = $true; maxWrites = 1 } + $rollback)
                (@{ tool = 'Rollback'; scenario = 'tag-rc'; typeKey = 'ScopeTag'; phase = 'Rollback'; execute = $true; maxWrites = 1 } + $rollback)
                @{ tool = 'Verify'; scenario = 'tag-v'; typeKey = 'ScopeTag'; phase = 'Verify'; runFolder = 'unused' }
                @{ tool = 'Backup'; scenario = 'z-final'; typeKey = ''; phase = 'Final'; includeType = @('DeviceConfiguration') }
            )
            ConvertTo-IbrLiveCampaign -Document @{
                name = 'isolation'; tenant = 'test'; confirmTenant = $script:TargetTenant; steps = $steps; isolateTypeFailures = $Isolate; sharedTypes = @('ScopeTag')
                types = @(@{ typeKey = 'ScopeTag'; dependsOn = @() }, @{ typeKey = 'AppCategory'; dependsOn = @() }, @{ typeKey = 'DeviceConfiguration'; dependsOn = @() }, @{ typeKey = 'AppWithoutContent'; dependsOn = @('AppCategory') })
            }
        }
        function Invoke-IsolationCampaign([bool]$Isolate, [hashtable]$Fail) {
            $global:IbrIsolationTest = [pscustomobject]@{ Calls = [Collections.Generic.List[string]]::new(); Fail = $Fail; Last = '' }
            $deviceType = @($script:Catalog.types | Where-Object key -eq 'DeviceConfiguration')[0]
            # The document checks (dry run before each write, journal fingerprints) are tested elsewhere: this test drives the flow.
            Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveCampaign Test-IbrLiveCampaign { @() }
            Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveCampaign Get-IbrLiveCampaignStepType { [pscustomobject]@{ Read = @($deviceType); Write = @(); Names = @() } }.GetNewClosure()
            Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveCampaign Get-IbrLiveCampaignSentWrite { if ($global:IbrIsolationTest.Last -and [bool]$global:IbrIsolationTest.LastExecute) { @('POST /beta/' + $global:IbrIsolationTest.Last) } else { @() } }
            Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveCampaign Invoke-IbrLiveCampaignStep {
                $global:IbrIsolationTest.Calls.Add($Step.Scenario)
                $global:IbrIsolationTest.Last = $Step.Scenario
                $global:IbrIsolationTest | Add-Member -NotePropertyName LastExecute -NotePropertyValue ([bool]$Parameters['Execute']) -Force
                $failure = $global:IbrIsolationTest.Fail[$Step.Scenario]
                $status = if ($failure) { 'Failed' } elseif ($Step.Tool -eq 'Restore' -and -not [bool]$Parameters['Execute']) { 'DryRunPassed' } else { 'Passed' }
                [pscustomobject]@{ Result = [pscustomobject]@{ status = $status; problems = @(if ($failure) { $failure }); write = $null }; Run = [pscustomobject]@{ Folder = ''; SummaryFile = '' } }
            }
            return Invoke-IbrLiveCampaign -Campaign (New-IsolationCampaign -Isolate $Isolate) -AppRoot $script:AppRoot -ConfigPath $script:CampaignConfig -OutputRoot (Join-Path $TestDrive ('live-' + [guid]::NewGuid().ToString('N'))) -AllowWrite -Connect $script:Seams.Connect -Disconnect $script:Seams.Disconnect -Context $script:Seams.Context -Confirm:$false
        }
    }

    It 'isolates the failed type, goes on with the others, keeps the rollbacks of the shared types and never repeats the failed step' {
        $summary = Invoke-IsolationCampaign -Isolate $true -Fail @{ 'dev-c' = 'PATCH /beta/deviceManagement/deviceConfigurations/x answered HTTP 400' }
        @($global:IbrIsolationTest.Calls) | Should -Be @('tag-c', 'cat-c', 'dev-c', 'web-c', 'web-rc', 'cat-rc', 'z-final')
        $summary.status | Should -Be 'Failed'
        $rows = @($summary.steps)
        $rows[2].status | Should -Be 'Failed'
        foreach ($index in @(4, 6, 8, 9)) { $rows[$index].status | Should -Be 'Isolated' -Because $rows[$index].scenario }
        @($rows[4].problems)[0] | Should -BeLike 'Not run: type DeviceConfiguration isolated after step 3 (dev-c) ended Failed.'
        @($rows[8].problems)[0] | Should -BeLike '*kept: objects left by the isolated type may still reference it*'
        $rows[10].status | Should -Be 'Passed'
        $isolated = @($summary.isolatedTypes)
        $isolated.Count | Should -Be 1
        $isolated[0].typeKey | Should -Be 'DeviceConfiguration'
        @($isolated[0].blocked) | Should -Be @('DeviceConfiguration')
        @($isolated[0].held) | Should -Be @('ScopeTag')
        @($summary.problems | Where-Object { $_ -like '*the other types go on, no step is repeated and nothing is rolled back automatically*' }).Count | Should -Be 1
        $saved = Get-Content -LiteralPath (Join-Path $summary.folder 'campaign.json') -Raw | ConvertFrom-Json
        $saved.isolateTypeFailures | Should -BeTrue
        @($saved.isolatedTypes).Count | Should -Be 1
    }

    It 'isolates the types depending on the failed type' {
        $summary = Invoke-IsolationCampaign -Isolate $true -Fail @{ 'cat-c' = 'POST /beta/deviceAppManagement/mobileAppCategories answered HTTP 400' }
        @($global:IbrIsolationTest.Calls) | Should -Be @('tag-c', 'cat-c', 'dev-c', 'dev-u-dry', 'dev-rc', 'z-final')
        $rows = @($summary.steps)
        $rows[3].status | Should -Be 'Isolated'
        $rows[5].status | Should -Be 'Isolated'
        $rows[7].status | Should -Be 'Isolated'
        $summary.status | Should -Be 'Failed'
    }

    It 'still stops the whole campaign on a safety failure' {
        $summary = Invoke-IsolationCampaign -Isolate $true -Fail @{ 'dev-c' = 'the guard refused: POST /beta/somewhere' }
        @($global:IbrIsolationTest.Calls) | Should -Be @('tag-c', 'cat-c', 'dev-c')
        $summary.status | Should -Be 'Failed'
        @($summary.isolatedTypes).Count | Should -Be 0
        @($summary.problems | Where-Object { $_ -like '*the campaign stops here*' }).Count | Should -Be 1
    }

    It 'stops the whole campaign when a write of the failed step has an unknown result (no new creation)' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveCampaign Get-IbrLiveCampaignUncertainWrite { if ($global:IbrIsolationTest.Last -eq 'dev-c') { @('POST /beta/deviceManagement/deviceConfigurations -> HTTP 503') } else { @() } }
        $summary = Invoke-IsolationCampaign -Isolate $true -Fail @{ 'dev-c' = 'POST /beta/deviceManagement/deviceConfigurations answered HTTP 503' }
        @($global:IbrIsolationTest.Calls) | Should -Be @('tag-c', 'cat-c', 'dev-c')
        @($summary.isolatedTypes).Count | Should -Be 0
        (@($summary.steps)[2].problems -join ' ') | Should -BeLike '*unknown result, the object may exist*no new creation until it is reconciled*'
        @($summary.problems | Where-Object { $_ -like '*the campaign stops here*' }).Count | Should -Be 1
    }

    It 'reads the writes with an unknown result from the request journal of a step' {
        $file = Join-Path $TestDrive 'uncertain-summary.json'
        $list = @('GET /beta/a -> HTTP 503', 'POST /beta/b -> OK', 'POST /beta/c -> HTTP 400 (BadRequest)', 'PATCH /beta/d -> HTTP 503 (ServiceUnavailable)', 'POST /beta/e -> Error', 'DELETE /beta/f', 'POST /beta/g -> HTTP 408', 'POST /beta/h -> Refused', 'POST /beta/i -> HTTP 429')
        Set-Content -LiteralPath $file -Value (ConvertTo-Json ([ordered]@{ requests = [ordered]@{ list = $list } }) -Depth 4) -Encoding utf8NoBOM
        @(Get-IbrLiveCampaignUncertainWrite -SummaryFile $file) | Should -Be @('PATCH /beta/d -> HTTP 503', 'POST /beta/e -> Error', 'DELETE /beta/f -> no result', 'POST /beta/g -> HTTP 408')
        @(Get-IbrLiveCampaignUncertainWrite -SummaryFile '') | Should -Be @()
    }
    It 'stops at the first failure without isolateTypeFailures' {
        $summary = Invoke-IsolationCampaign -Isolate $false -Fail @{ 'dev-c' = 'PATCH /beta/x answered HTTP 400' }
        @($global:IbrIsolationTest.Calls) | Should -Be @('tag-c', 'cat-c', 'dev-c')
        @($summary.steps)[3].status | Should -Be 'NotRun'
    }

    It 'is part of the plan fingerprint and refuses to resume a campaign with isolated steps' {
        (Get-IbrLiveCampaignPlanSha256 -Campaign (New-IsolationCampaign -Isolate $true)) | Should -Not -Be (Get-IbrLiveCampaignPlanSha256 -Campaign (New-IsolationCampaign -Isolate $false))
        $campaign = New-IsolationCampaign -Isolate $true
        $sha = Get-IbrLiveCampaignPlanSha256 -Campaign $campaign
        $file = Join-Path $TestDrive 'resume-isolated.json'
        $rows = @(1..11 | ForEach-Object { [ordered]@{ index = $_; scenario = @($campaign.Steps)[$_ - 1].Scenario; status = $(if ($_ -eq 3) { 'Failed' } elseif ($_ -eq 5) { 'Isolated' } elseif ($_ -lt 3) { 'Passed' } else { 'NotRun' }); execute = $false; sentWrites = @() } })
        Set-Content -LiteralPath $file -Value (ConvertTo-Json ([ordered]@{ campaign = 'isolation'; targetTenantId = $script:TargetTenant; planSha256 = $sha; status = 'Failed'; steps = $rows }) -Depth 5) -Encoding utf8NoBOM
        { Get-IbrLiveCampaignResumePoint -Campaign $campaign -Path $file -PlanSha256 $sha } | Should -Throw '*isolated, pending or deferred steps*'
    }

    It 'the global report counts the isolated steps and lists the isolation' {
        $document = [ordered]@{ types = @([ordered]@{ typeKey = 'DeviceConfiguration'; matrixId = 3; object = 'IBR-TEST - G Device configuration'; mode = 'Write'; reason = ''; risk = 'Medium'; riskNote = ''; acceptPartial = ''; update = 'Yes'; assignments = 'DeviceFilter'; dependsOn = @(); supportTarget = 'Partial'; supportValidated = 'None' }) }
        $summary = [pscustomobject]@{
            campaign = 'unit'; status = 'Failed'; targetTenantId = 't'; signIns = 1; disconnected = $true; planSha256 = ''; scopes = @(); problems = @('isolated'); createdObjects = @()
            isolatedTypes = @([pscustomobject]@{ scenario = '03-devcfg-u'; typeKey = 'DeviceConfiguration'; status = 'Failed'; blocked = @('DeviceConfiguration'); held = @('ScopeTag', 'AssignmentFilter') })
            steps = @([pscustomobject]@{ scenario = '00-baseline'; typeKey = ''; phase = 'Baseline'; tool = 'Backup'; status = 'Passed'; execute = $false; summaryFile = ''; sentWrites = @(); problems = @() }, [pscustomobject]@{ scenario = '03-devcfg-u'; typeKey = 'DeviceConfiguration'; phase = 'Update'; tool = 'Restore'; status = 'Failed'; execute = $true; summaryFile = ''; sentWrites = @('PATCH /beta/deviceManagement/deviceConfigurations/x'); problems = @() }, [pscustomobject]@{ scenario = '03-devcfg-am'; typeKey = 'DeviceConfiguration'; phase = 'AssignMerge'; tool = 'Restore'; status = 'Isolated'; execute = $true; summaryFile = ''; sentWrites = @(); problems = @('Not run: x.') }, [pscustomobject]@{ scenario = '99-final'; typeKey = ''; phase = 'Final'; tool = 'Backup'; status = 'Failed'; execute = $false; summaryFile = ''; sentWrites = @(); problems = @() })
        }
        $folder = Join-Path $TestDrive 'report-isolation'
        $null = New-Item -ItemType Directory -Path $folder -Force
        $report = New-IbrGlobalCampaignReport -Summary $summary -Document $document -Catalog $script:Catalog -Folder $folder -Confirm:$false
        @($report.types)[0].operations.isolated | Should -Be 1
        @($report.isolatedTypes).Count | Should -Be 1
        (Get-Content -LiteralPath (Join-Path $folder 'campaign-report.md') -Raw) | Should -BeLike '*Isolated: 03-devcfg-u DeviceConfiguration ended Failed; not run for DeviceConfiguration; rollbacks kept for ScopeTag, AssignmentFilter.*'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB3Z/bpju83OsXW
# h4Oin5kCigkS/1fJr1eWZBROqG9d66CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIFouogsFZwyJvh+Kmvtnr/oE8dTWuOgw54dCuqB/3fRSMA0GCSqG
# SIb3DQEBAQUABIIBgGyeFdgv+cOGtPUkel3AAfPrCwBnD/93HokBi25ugR/Bb09m
# kOZ/DAXvIlbvs0xO1L6geeab/AoJ4Wdg0+IHO9Vp1WYywWSGOxCI85JaM1u1QNXf
# hv3+2Rnf5W3Mx1rLslH3AhySIwqn/xdqAT68DmBUer/0BLqN39QXAVEcv4Uezl1P
# WVSy2mwCYN06F+HFR8+49uGAAAFxbCGIxx3VEwAns/CYoupdaGCT3cF/gP9UjvSB
# n4s0aRzmoDxK9FQqIlhhtRdR4yEBMffbmr0to/B/AAHpb2Tn/K9bRRKknlRSg/VO
# Yt4ci6K9cMucquSLPMGXBCrMPQvkWIwCWmcPI/Sf3wmXQwVTAGndOv/zWh6USkS3
# KEbkiaiPBnPcLYtHlQ+DrBxbAie433O8O8DVkgZ4LWilPzk8nuwBs6UVVbuGaMjZ
# IrACr9H+QwqBsZS6FGH/KR8O20/onZ0GfFC1f2bJMCjxF3Sunb1yrSQlXNVQpF9J
# LeZmZC9mSzFLbXgXQKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTZaMC8GCSqGSIb3DQEJBDEiBCCGe4oCIRQq8ajRB8ObdjwiIWeHTvtxi63PJAVP
# WsJcvzANBgkqhkiG9w0BAQEFAASCAgBfvk0rmbO1PnrgQv1ZaiGp1SIagHw2UdbK
# AWzqzccOfzCvr9BJdCmenNtPSna56wBwwaruQv47+9a07p96lYOqZrLR87rhj9IA
# EIY8qiWhJNQaEjYDLxLbypWm6yEsZsGXIW3YBcfgTT3lfVDtTlP4VM5LtvSD2YX6
# DRELyCaeixIOauG8avs4Z9B3dDrOuQyY1hxWjRcKdnyX9+jc9rI8acM3UvtpK4es
# kcqqoam2P65Nnmhgm4yVNJJ0gGrtR05/DGf5cmZQfd3XdGcZXiLMN3fK92nJ16N5
# 5YQe0PdKlVbW2v4KIwPJ8mwYRtfREmFiJJc/DeI7N7oNQm61SC5hWJ5lti66zJN7
# jviM39HNRtRmheLRIL+TQxcfCn5LL2U8GStbqNA4nvVA3KAECIncD23fndN7EzU/
# MjsHT7v0DG6p9QM2bRaMEbmh2EAOvUo+RW9Y6dbsaOfWiBPctBgUBbh0lVxX7lHS
# 0Z594qY24Iko0diazo1SGAYknNiu9i+XI/hcBRca/RnyozktsYAXCONFghywh7Yx
# gNUIQ+lw91A5Kx6Fz06DLlh6kqIXcwxfnEPFy1Q+xVMeQAPM2V/+hPrTJCnxkhF1
# ttISZfT3ieJq5/pK02mHZqVzf8PlR4kDa/Pey0N0Cw1BGFzOJWUqeFTkCkox2U3P
# mnjcpOI3Vw==
# SIG # End signature block
