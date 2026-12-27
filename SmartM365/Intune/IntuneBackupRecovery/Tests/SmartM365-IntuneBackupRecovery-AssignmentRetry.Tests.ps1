#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the post-restore assignment reads: Intune can show the assignments of an
    object some time after the assign action (device configuration, global-run6). The
    validation reads the target again while only assignments differ, never writes again,
    fails at once on a property difference and stays Failed after the last read.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    $script:LogLines = [Collections.Generic.List[string]]::new()
    Set-IbrLogSink -Sink { param($Line) $script:LogLines.Add([string]$Line) } -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    Initialize-IbrFakeWritableGraph
    $script:BackupPath = (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 20, 9, 0, 0, [DateTimeKind]::Utc))).Path
    $script:Source = Import-IbrRestoreSource -Path $script:BackupPath -Catalog $script:Catalog
    $script:ConfigId = 'dc000001-3a4b-4c5d-8e9f-0a1b2c3d4ea1'
    $script:ConfigKey = @($script:Source.Items | Where-Object { $_.TypeKey -eq 'DeviceConfiguration' -and $_.DisplayName -eq 'Contoso OMA custom' })[0].Key
    $script:AssignRead = '^GET beta /deviceManagement/deviceConfigurations/' + $script:ConfigId + '/assignments'
    $script:AssignWrite = '^POST beta /deviceManagement/deviceConfigurations/' + $script:ConfigId + '/assign'
    $script:Extra = @{ id = 'extra-1'; target = @{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget' } }

    function Invoke-RetryRun {
        param([hashtable]$PlanArgs = @{}, [scriptblock]$Mutate, [int[]]$Delays = @(0, 0, 0, 0, 0), [string[]]$IncludeKey = @($script:ConfigKey))
        Initialize-IbrFakeWritableGraph -Mutate $Mutate
        $script:LogLines.Clear()
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object { $_.key -in @($script:Source.Items.TypeKey) })
        $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:SourceTenant
        $plan = New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -TargetEnvironment 'Test' -AllowUnvalidatedTypes -IncludeKey $IncludeKey @PlanArgs
        return Invoke-IbrRestorePlan -Plan $plan -Source $script:Source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $TestDrive 'runs') -AssignmentVerifyDelaySeconds $Delays -Confirm:$false
    }
    function Get-ConfigResult($Run) { @($Run.Items | Where-Object { $_.typeKey -eq 'DeviceConfiguration' -and $_.displayName -eq 'Contoso OMA custom' })[0] }
    function Get-AssignReadCount { @($script:IbrFakeStore.Requests | Where-Object { $_ -match $script:AssignRead }).Count }
    function Get-WriteCount { @($script:IbrFakeStore.Writes).Count }
}

AfterAll { Clear-IbrFakeGraph; Set-IbrLogSink -Sink $null -Console $false }

Describe 'Post-restore assignment reads with several attempts' {
    It 'verifies assignments that become visible after several reads, with one write only' {
        $id = $script:ConfigId; $read = $script:AssignRead; $write = $script:AssignWrite; $extra = $script:Extra
        $mutate = {
            param($store)
            $store.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments'].Clear()
            $store.StaleReads[$read] = @{ Count = 2; After = $write }
        }.GetNewClosure()
        $run = Invoke-RetryRun -PlanArgs @{ Mode = 'AssignmentsOnly' } -Mutate $mutate
        $result = Get-ConfigResult $run
        $result.validation.status | Should -Be 'Verified'
        $result.validation.readAttempts | Should -Be 3
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -ne 'GET' }).Count | Should -Be 1
        @($script:IbrFakeStore.Writes)[0].Path | Should -Match '/assign$'
        @($script:LogLines | Where-Object { $_ -match 'read 1 of 6 took .* s and found only assignment differences' }).Count | Should -Be 1
        @($script:LogLines | Where-Object { $_ -match 'read 3 of 6 took .* s; Verified after 3 read\(s\)' }).Count | Should -Be 1
    }

    It 'keeps Failed when the assignments are still absent after the last read, with no new write' {
        $id = $script:ConfigId; $read = $script:AssignRead; $write = $script:AssignWrite; $extra = $script:Extra
        $mutate = {
            param($store)
            $store.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments'].Clear()
            $store.StaleReads[$read] = @{ Count = 100; After = $write }
        }.GetNewClosure()
        $run = Invoke-RetryRun -PlanArgs @{ Mode = 'AssignmentsOnly' } -Mutate $mutate
        $result = Get-ConfigResult $run
        $result.validation.status | Should -Be 'Failed'
        $result.validation.readAttempts | Should -Be 6
        @($result.validation.undocumented | Where-Object { $_ -notmatch '^assignment missing: ' }).Count | Should -Be 0
        @($result.validation.undocumented).Count | Should -BeGreaterThan 0
        Get-WriteCount | Should -Be 1
        $run.Status | Should -Be 'CompletedWithErrors'
        @($script:LogLines | Where-Object { $_ -match 'read 6 of 6 took .* s; Failed after 6 read\(s\)' }).Count | Should -Be 1
    }

    It 'fails at once on a property difference, with no new read' {
        # A property difference together with an assignment difference: one read only, both reported.
        Initialize-IbrFakeWritableGraph
        $check = @{
            Type = @($script:Catalog.types | Where-Object key -eq 'DeviceConfiguration')[0]
            Envelope = @($script:Source.Items | Where-Object Key -eq $script:ConfigKey)[0].Envelope
            TargetId = $script:ConfigId; Endpoint = '/deviceManagement/deviceConfigurations'
            ExpectedObject = [pscustomobject]@{ displayName = 'Contoso OMA custom'; description = 'A description the target does not have' }
            ExpectedAssignment = @([pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' } })
            AssignmentMode = 'Merge'; Limitation = @()
        }
        $before = Get-AssignReadCount
        $module = Get-Module SmartM365.IntuneBackupRecovery.Restore
        $result = & $module { param($c) Test-IbrRestoredItemWithRetry -Validation $c -DelaySeconds @(0, 0, 0, 0, 0) -Label 'test' } $check
        $result.status | Should -Be 'Failed'
        $result.readAttempts | Should -Be 1
        @($result.undocumented | Where-Object { $_ -match '^description' }).Count | Should -Be 1
        (Get-AssignReadCount) - $before | Should -Be 1
    }

    It 'reads again while an assignment removed in Replace mode is still shown, then verifies' {
        $id = $script:ConfigId; $read = $script:AssignRead; $write = $script:AssignWrite; $extra = $script:Extra
        $mutate = {
            param($store)
            $list = $store.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments']
            $stale = @($list | ForEach-Object { $_ }) + @($extra)
            $list.Add($extra)
            $store.StaleReads[$read] = @{ Count = 2; After = $write; Value = $stale }
        }.GetNewClosure()
        $run = Invoke-RetryRun -PlanArgs @{ Mode = 'AssignmentsOnly'; AssignmentMode = 'Replace' } -Mutate $mutate
        $result = Get-ConfigResult $run
        $result.validation.status | Should -Be 'Verified'
        $result.validation.readAttempts | Should -Be 3
        Get-WriteCount | Should -Be 1
        @($script:LogLines | Where-Object { $_ -match 'found only assignment differences' }).Count | Should -Be 2
    }

    It 'never writes during the reads and waits only between them' {
        $id = $script:ConfigId; $read = $script:AssignRead; $write = $script:AssignWrite; $extra = $script:Extra
        $mutate = {
            param($store)
            $store.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments'].Clear()
            $store.StaleReads[$read] = @{ Count = 100; After = $write }
        }.GetNewClosure()
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep { }
        $run = Invoke-RetryRun -PlanArgs @{ Mode = 'AssignmentsOnly' } -Mutate $mutate -Delays @(5, 10, 15, 30, 60)
        (Get-ConfigResult $run).validation.readAttempts | Should -Be 6
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 5 -Exactly
        foreach ($wanted in @(5, 10, 15, 30, 60)) { Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 1 -Exactly -ParameterFilter ([scriptblock]::Create('$Seconds -eq ' + $wanted)) }
        $writes = @($script:IbrFakeStore.Writes)
        $writes.Count | Should -Be 1
        $index = [array]::IndexOf(@($script:IbrFakeStore.Requests), @($script:IbrFakeStore.Requests | Where-Object { $_ -match $script:AssignWrite })[0])
        @(@($script:IbrFakeStore.Requests)[($index + 1)..(@($script:IbrFakeStore.Requests).Count - 1)] | Where-Object { $_ -notmatch '^GET ' }).Count | Should -Be 0
    }

    It 'reads once when assignments are not compared or already match' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep { }
        $run = Invoke-RetryRun -PlanArgs @{ Mode = 'AssignmentsOnly' }
        (Get-ConfigResult $run).validation.status | Should -Be 'Verified'
        (Get-ConfigResult $run).validation.readAttempts | Should -Be 1
        $run = Invoke-RetryRun -PlanArgs @{ Mode = 'MissingAndUpdate' } -IncludeKey @($script:Source.Items | Where-Object { $_.TypeKey -eq 'DeviceConfiguration' } | ForEach-Object Key)
        foreach ($item in @($run.Items | Where-Object { $null -ne $_.validation })) { $item.validation.readAttempts | Should -Be 1 -Because $item.displayName }
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 0 -Exactly
    }
}

Describe 'Assignment read waits declared per type' {
    BeforeAll {
        $script:ConfigType = @($script:Catalog.types | Where-Object key -eq 'DeviceConfiguration')[0]
        $script:CatalogWaits = @(5, 10, 15, 30, 60, 120, 120, 120, 120)
        $script:Other = @($script:Source.Items | Where-Object { $_.TypeKey -eq 'SettingsCatalogPolicy' -and @($_.Assignments | Where-Object { $null -ne $_ }).Count -gt 0 })[0]
        # No type of the catalog declares waits any more (types 3 and 7 verified at the first read in global-run10):
        # the engine capability is kept and tested with waits given to the in-memory type only.
        $script:ConfigType.restore | Add-Member -NotePropertyName assignmentReads -NotePropertyValue ([pscustomobject]@{ delaysSeconds = $script:CatalogWaits; reason = 'test: waits declared for one type' }) -Force
    }
    AfterAll { $script:ConfigType.restore.PSObject.Properties.Remove('assignmentReads') }

    It 'declares no long waits in the catalog: device configurations and update rings use the short default reads' {
        $real = Import-IbrCatalog -Path (Join-Path $script:AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
        @($real.types | Where-Object { $null -ne $_.restore -and $null -ne $_.restore.PSObject.Properties['assignmentReads'] }).Count | Should -Be 0
        $module = Get-Module SmartM365.IntuneBackupRecovery.Restore
        foreach ($key in @('DeviceConfiguration', 'WindowsUpdateRing')) {
            $type = @($real.types | Where-Object key -eq $key)[0]
            @(& $module { param($t) Get-IbrAssignmentReadDelay -Type $t -Default @(5, 10, 15, 30, 60) } $type) | Should -Be @(5, 10, 15, 30, 60) -Because $key
        }
        @(Test-IbrRestoreSpec -Type $script:ConfigType).Count | Should -Be 0
    }

    It 'rejects waits above the cap, without a reason or on a type without assignment write' {
        $type = $script:ConfigType | ConvertTo-Json -Depth 30 | ConvertFrom-Json
        $type.restore.assignmentReads = [pscustomobject]@{ delaysSeconds = @(300, 300, 30, -1, 'x'); reason = '' }
        $problems = @(Test-IbrRestoreSpec -Type $type)
        @($problems | Where-Object { $_ -like '*total 629 s exceeds 600 s*' }).Count | Should -Be 1
        @($problems | Where-Object { $_ -like '*value -1 must be between 0 and 300*' }).Count | Should -Be 1
        @($problems | Where-Object { $_ -like "*value 'x' must be a whole number*" }).Count | Should -Be 1
        @($problems | Where-Object { $_ -like '*assignmentReads needs a reason*' }).Count | Should -Be 1
        $type.restore.assignmentReads = [pscustomobject]@{ delaysSeconds = @(); reason = 'test' }
        @(Test-IbrRestoreSpec -Type $type | Where-Object { $_ -like '*must hold 1 to 20 waits*' }).Count | Should -Be 1
        $type.restore.PSObject.Properties.Remove('assign')
        $type.restore.assignmentReads = [pscustomobject]@{ delaysSeconds = @(5); reason = 'test' }
        @(Test-IbrRestoreSpec -Type $type | Where-Object { $_ -like '*needs restore.assign*' }).Count | Should -Be 1
    }

    It 'uses the catalog waits of the type unless waits are given to the run' {
        $module = Get-Module SmartM365.IntuneBackupRecovery.Restore
        $other = @($script:Catalog.types | Where-Object key -eq 'SettingsCatalogPolicy')[0]
        @(& $module { param($t) Get-IbrAssignmentReadDelay -Type $t -Default @(5, 10, 15, 30, 60) } $script:ConfigType) | Should -Be $script:CatalogWaits
        @(& $module { param($t) Get-IbrAssignmentReadDelay -Type $t -Default @(5, 10, 15, 30, 60) } $other) | Should -Be @(5, 10, 15, 30, 60)
        @(& $module { param($t) Get-IbrAssignmentReadDelay -Type $t -Default @(0, 0) -Override } $script:ConfigType) | Should -Be @(0, 0)
    }

    It 'reads a device configuration up to 10 times over 10 minutes, then keeps Failed, with no new write' {
        $id = $script:ConfigId; $read = $script:AssignRead; $write = $script:AssignWrite
        $mutate = {
            param($store)
            $store.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments'].Clear()
            $store.StaleReads[$read] = @{ Count = 100; After = $write }
        }.GetNewClosure()
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep { }
        Initialize-IbrFakeWritableGraph -Mutate $mutate
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object { $_.key -in @($script:Source.Items.TypeKey) })
        $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:SourceTenant
        $plan = New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -TargetEnvironment 'Test' -AllowUnvalidatedTypes -IncludeKey @($script:ConfigKey) -Mode AssignmentsOnly
        $run = Invoke-IbrRestorePlan -Plan $plan -Source $script:Source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $TestDrive 'runs') -Confirm:$false
        $result = Get-ConfigResult $run
        $result.validation.status | Should -Be 'Failed'
        $result.validation.readAttempts | Should -Be 10
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 9 -Exactly
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 4 -Exactly -ParameterFilter { $Seconds -eq 120 }
        @($script:IbrFakeStore.Writes).Count | Should -Be 1
        @($script:LogLines | Where-Object { $_ -match 'read 10 of 10 took .* s; Failed after 10 read\(s\)' }).Count | Should -Be 1
    }

    It 'stops reading a device configuration as soon as its assignments match' {
        $id = $script:ConfigId; $read = $script:AssignRead; $write = $script:AssignWrite
        $mutate = {
            param($store)
            $store.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments'].Clear()
            $store.StaleReads[$read] = @{ Count = 6; After = $write }
        }.GetNewClosure()
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep { }
        Initialize-IbrFakeWritableGraph -Mutate $mutate
        $script:LogLines.Clear()
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object { $_.key -in @($script:Source.Items.TypeKey) })
        $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:SourceTenant
        $plan = New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -TargetEnvironment 'Test' -AllowUnvalidatedTypes -IncludeKey @($script:ConfigKey) -Mode AssignmentsOnly
        $run = Invoke-IbrRestorePlan -Plan $plan -Source $script:Source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $TestDrive 'runs') -Confirm:$false
        $result = Get-ConfigResult $run
        $result.validation.status | Should -Be 'Verified'
        $result.validation.readAttempts | Should -Be 7
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 6 -Exactly
        @($script:IbrFakeStore.Writes).Count | Should -Be 1
        @($script:LogLines | Where-Object { $_ -match 'read 7 of 10 took .* s; Verified after 7 read\(s\)' }).Count | Should -Be 1
    }

    It 'keeps the short default waits for a type without catalog waits' {
        $otherId = [string]$script:Other.Envelope.object.id
        $read = '^GET beta /deviceManagement/configurationPolicies/' + $otherId + '/assignments'
        $write = '^POST beta /deviceManagement/configurationPolicies/' + $otherId + '/assign'
        $mutate = {
            param($store)
            $store.Children["beta /deviceManagement/configurationPolicies/$otherId"]['assignments'].Clear()
            $store.StaleReads[$read] = @{ Count = 100; After = $write }
        }.GetNewClosure()
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep { }
        Initialize-IbrFakeWritableGraph -Mutate $mutate
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object { $_.key -in @($script:Source.Items.TypeKey) })
        $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:SourceTenant
        $plan = New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -TargetEnvironment 'Test' -AllowUnvalidatedTypes -IncludeKey @($script:Other.Key) -Mode AssignmentsOnly
        $run = Invoke-IbrRestorePlan -Plan $plan -Source $script:Source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $TestDrive 'runs') -Confirm:$false
        $result = @($run.Items | Where-Object { $_.key -eq $script:Other.Key -or $_.displayName -eq $script:Other.DisplayName })[0]
        $result.validation.status | Should -Be 'Failed'
        $result.validation.readAttempts | Should -Be 6
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 5 -Exactly
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 0 -Exactly -ParameterFilter { $Seconds -eq 120 }
        @($script:IbrFakeStore.Writes).Count | Should -Be 1
    }
}

Describe 'Assignment rollback verification with waits declared for a type' {
    BeforeAll {
        function Invoke-AssignThenStale {
            param([int]$StaleCount)
            $id = $script:ConfigId
            Initialize-IbrFakeWritableGraph -Mutate { param($store) $store.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments'].Clear() }.GetNewClosure()
            $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object { $_.key -in @($script:Source.Items.TypeKey) })
            $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:SourceTenant
            $plan = New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -TargetEnvironment 'Test' -AllowUnvalidatedTypes -IncludeKey @($script:ConfigKey) -Mode AssignmentsOnly
            $run = Invoke-IbrRestorePlan -Plan $plan -Source $script:Source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $TestDrive 'runs') -AssignmentVerifyDelaySeconds @() -Confirm:$false
            (Get-ConfigResult $run).validation.status | Should -Be 'Verified'
            # The assignments written by the run stay visible for a while after the rollback removes them.
            $shown = @($script:IbrFakeStore.Children["beta /deviceManagement/deviceConfigurations/$id"]['assignments'] | ForEach-Object { Copy-IbrFakeValue $_ })
            $script:IbrFakeStore.StaleReads[$script:AssignRead] = @{ Count = $StaleCount; After = $script:AssignWrite; Value = $shown }
            $script:LogLines.Clear()
            return $run
        }
        $script:RollbackType = @($script:Catalog.types | Where-Object key -eq 'DeviceConfiguration')[0]
        $script:RollbackType.restore | Add-Member -NotePropertyName assignmentReads -NotePropertyValue ([pscustomobject]@{ delaysSeconds = @(5, 10, 15, 30, 60, 120, 120, 120, 120); reason = 'test: waits declared for one type' }) -Force
    }
    AfterAll { $script:RollbackType.restore.PSObject.Properties.Remove('assignmentReads') }

    It 'reads again with the catalog waits until the rolled back assignments are gone, with one rollback write' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep { }
        $run = Invoke-AssignThenStale -StaleCount 4
        $writesBefore = @($script:IbrFakeStore.Writes).Count
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -Confirm:$false
        $item = @($rollback.Items)[0]
        $item.verification | Should -Be 'Verified'
        @($script:IbrFakeStore.Writes).Count - $writesBefore | Should -Be 1
        # One stale read before the rollback write, three after it: verified at the fourth verification read.
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 3 -Exactly
        foreach ($wanted in @(5, 10, 15)) { Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 1 -Exactly -ParameterFilter ([scriptblock]::Create('$Seconds -eq ' + $wanted)) }
        @($script:LogLines | Where-Object { $_ -match 'Rollback verification ROLLBACK_ASSIGN DeviceConfiguration seq \d+: Verified after 4 read\(s\)' }).Count | Should -Be 1
    }

    It 'stays Failed after the last catalog wait, the rollback write not repeated' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep { }
        $run = Invoke-AssignThenStale -StaleCount 100
        $writesBefore = @($script:IbrFakeStore.Writes).Count
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyAttempts 2 -VerifyDelaySeconds 0 -Confirm:$false
        $item = @($rollback.Items)[0]
        $item.verification | Should -Be 'Failed'
        @($item.verificationDetails | Where-Object { $_ -like 'assignment not expected*' }).Count | Should -BeGreaterThan 0
        @($script:IbrFakeStore.Writes).Count - $writesBefore | Should -Be 1
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 9 -Exactly
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Restore Start-Sleep -Times 4 -Exactly -ParameterFilter { $Seconds -eq 120 }
    }
}
# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA0aBT7/q/7tZRd
# yWD4yW2HqgGNNKcKtveJ+A1G79OFSqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIC+90qG5ltT3CFG5tjoXUvx7Ppg49K5q3h49VU40CnUFMA0GCSqG
# SIb3DQEBAQUABIIBgAGdpEc99lCVyKQ8Op/YsJDUSthEL8KVW4NEMTEnj8vX7MtR
# Z5s9bk9188W9Of5QpTBsWPpxO4ceigRCHpXW5wGoLttFN+OZhCHDDm/ociiAqTNi
# 3rMTbYdB9ahs9fgyY7olw5fnR8cibYQY20O9EyCdY46BH2nBZZgwq6JTaRfqQWhz
# E6XSdiQdFK7rFQZOlXPYawf0BP1gF5zgIhszS9yXasEd5TC9Ce8AVLuOg+IB3K7n
# qXtApccHk1XnIU+7ym41FDGx6iuyRBkjfXZKkRIHPNgVmNwPEPu+sHwuQTEFPGwi
# 8dhp6peyoYmbqDX07n836BAXT+53IjvbpYxboEtlyW5Leb4JWrL93x/Gq2/yBoha
# CpAbQFtwpcavG1jyDVpkD9pMMW0OcEmjiIkCGai16mRSQwUMNeKEOfvWkmE5h6pU
# AYRTdsqO5Hul3krGw+29GcxXyOy/a6mF+LWuVMdx5zt0fbzPe8vmxwYZDR73eX+3
# lO18JLNwJPfFIMiGOKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MDlaMC8GCSqGSIb3DQEJBDEiBCBcaZ/toHPGVYmUqTbuUnoqXQUBm+O2QftS6uBn
# VZax8TANBgkqhkiG9w0BAQEFAASCAgAjMw1vPwysSKf0No9tEcJEKH7GtWbfglti
# MW8RhjLBUCNi6giJMN5Q7sQGf2YqqHTzx/wtEN+kmsr1MesHjIJ8Z284AeheHrcZ
# Rzyx2Zv2f1qzW6r95qtr5F4FNpjQDqff16KaJ2VUKW/Jed7pATZ0gRn41yQ3X7kI
# cVx4qy095CZgmkJhLNcAt0Cfv4nFX1VsWeV15lzalB9cfXYjIUEHZEL9+D1gvpJf
# SVGZRaY3JFPQ6GOL2vxhS/zst0xS6p6QDLQJOK2mfKCE+ve4lnxCP0oMg504X1qk
# aGDvgQNSikQKt1HkxQZLepvO/280YuttnKPux57AwhhXNLGxH0WYVWJcS47Lz93b
# LMlnIwcxsCVfTUYbu7wWK4aG0+wCAIxsTRhHwcift3VWbB5oVP0gYeQfDAR96+PX
# LhhdtVDOLN2rfc3Ad0RyyJXIhHEsfpjKlhN7tqQvBGRzVhax66+QHUSqW+NvlPiL
# a6znKY8CFhjLCQBRrF2vcSgesoROOHNmsIcMHnH+6aAN4RlbnjjU1dbN1hUfoJV+
# KrEUgwDYooLLT5wvjEn9ETBtn4pGSxZWLJ8vRANVCv1o5hCt42hNOLiEXHDPj/i/
# LAjnQ+fDlQEl+TS0hq7RmgYt9CYJLwLoGWZDRReGakGh17bbzFu96uQEZctyaR6s
# Pk8wtsZ3og==
# SIG # End signature block
