#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the rollback protections: the window asks for the same confirmations as a
    restore and stops when anything changed (R1); a run folder that does not fit together never
    writes nor deletes anything, and only an object created by the run is deleted (R2). The Graph
    transport is simulated: no network request is sent.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:TargetGroups = @(
        @{ id = 'b2000001-0000-4000-8000-000000000001'; displayName = 'Contoso-Paris-Admins'; mailNickname = 'contoso-paris-admins'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() },
        @{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership') }
    )
    $script:RunRoot = Join-Path $TestDrive 'runs'

    function New-TestBackup([string]$Name, [string[]]$Key = @('AppCategory', 'PowerShellScript')) {
        Initialize-IbrFakeWritableGraph
        return (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog -Key $Key) -BackupRoot (Join-Path $TestDrive $Name) -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 18, 10, 0, 0, [DateTimeKind]::Utc))).Path
    }
    # Empty target tenant; every request is recorded with the write policy that was active, before it is answered.
    function Reset-TestTenant {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
        $fake = Get-IbrGraphTransport
        $script:Sent = [Collections.Generic.List[object]]::new()
        $sent = $script:Sent
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            $sent.Add([pscustomobject]@{ Method = $Method; Uri = $Uri; Policy = ($null -ne (Get-IbrGraphWritePolicyState)) })
            if (([Uri]$Uri).Host -ne 'graph.microsoft.com') { return '{"id":"11111111-1111-4111-8111-111111111111","value":[]}' }
            & $fake $Method $Uri $Body
        }.GetNewClosure()
    }
    function Get-TestWrite { return @($script:Sent | Where-Object Method -ne 'GET') }
    function Get-TestPlan($Source, [hashtable]$Change = @{}) {
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types)
        $map = New-IbrReferenceMap -Source $Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant -RunRoot $script:RunRoot
        $arguments = @{ Source = $Source; Catalog = $script:Catalog; Map = $map; Mode = 'MissingOnly'; TargetEnvironment = 'Test'; AllowUnvalidatedTypes = $true }
        foreach ($name in $Change.Keys) { $arguments[$name] = $Change[$name] }
        return [pscustomobject]@{ Map = $map; Plan = (New-IbrRestorePlan @arguments) }
    }
    # One run on the simulated tenant: a category and a script created, or an existing category and script updated.
    function New-TestRun([ValidateSet('Create', 'Update', 'Copy')][string]$Kind = 'Create') {
        Reset-TestTenant
        # Its own run root: the mapping kept by the runs of another test must not guide this one.
        $script:RunRoot = Join-Path $TestDrive ('runs-' + [guid]::NewGuid().ToString('N'))
        $run = Invoke-TestRestore 'MissingOnly'
        if ($Kind -eq 'Copy') { Reset-TestTenant; $run = Invoke-TestRestore 'Copy' }
        if ($Kind -eq 'Update') {
            foreach ($entry in @(Get-TestCreation $run.RunFolder)) { [void](Invoke-IbrGraphRequest -Method PATCH -Uri ('{0}/{1}' -f $entry.endpoint, $entry.targetId) -Body @{ description = 'Before the restore' }) }
            $script = @(Get-TestCreation $run.RunFolder | Where-Object typeKey -eq 'PowerShellScript')[0]
            [void](Invoke-IbrGraphRequest -Method POST -Uri ('{0}/{1}/assign' -f $script.endpoint, $script.targetId) -Body @{ deviceManagementScriptAssignments = @() })
            $run = Invoke-TestRestore 'MissingAndUpdate'
        }
        $script:Sent.Clear()
        return $run
    }
    function Invoke-TestRestore([string]$Mode) {
        $change = @{ Mode = $Mode }
        if ($Mode -eq 'Copy') { $change.CopySuffix = ' (copy)' }
        $planned = Get-TestPlan $script:Source $change
        return (Invoke-IbrRestorePlan -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunRoot $script:RunRoot -Confirm:$false)
    }
    function Get-TestCreation([string]$RunFolder) { return @(Read-IbrRestoreJournal -RunFolder $RunFolder | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Succeeded' }) }
    # Changes entries of the journal the way somebody who edits the file would.
    function Edit-TestJournal([string]$RunFolder, [scriptblock]$Change) {
        $entries = @(Read-IbrRestoreJournal -RunFolder $RunFolder)
        foreach ($entry in $entries) { & $Change $entry }
        [IO.File]::WriteAllLines((Join-Path $RunFolder 'journal.jsonl'), [string[]]@($entries | ForEach-Object { ConvertTo-Json -InputObject $_ -Compress -Depth 10 }))
    }
    function Add-TestJournal([string]$RunFolder, [object[]]$Entry) { [IO.File]::AppendAllLines((Join-Path $RunFolder 'journal.jsonl'), [string[]]@($Entry | ForEach-Object { ConvertTo-Json -InputObject $_ -Compress -Depth 10 })) }
    function Edit-TestPlan([string]$RunFolder, [scriptblock]$Change) {
        $path = Join-Path $RunFolder 'plan.json'
        $plan = Read-IbrJsonFile -Path $path
        & $Change $plan
        Save-IbrJsonFile -Path $path -InputObject $plan -Confirm:$false
    }
    # Dry run and rollback of a run: nothing may be written for the operation, and both say why.
    function Assert-TestRefused($Run, [string]$Operation, [string]$TypeKey, [string]$Why) {
        $script:Sent.Clear()
        $preview = @(Get-IbrRollbackPreview -RunFolder $Run.RunFolder -Catalog $script:Catalog | Where-Object { $_.operation -eq $Operation -and $_.typeKey -eq $TypeKey })
        $preview.Count | Should -BeGreaterThan 0
        foreach ($item in $preview) {
            $item.status | Should -Be 'Error' -Because 'the dry run stops the whole rollback'
            @($item.writes).Count | Should -Be 0
            $item.message | Should -BeLike $Why
        }
        # The engine alone, without the dry run, holds too.
        $rollback = Invoke-IbrRestoreRollback -RunFolder $Run.RunFolder -Catalog $script:Catalog -VerifyAttempts 1 -VerifyDelaySeconds 0 -Confirm:$false
        foreach ($item in @($rollback.Items | Where-Object { $_.operation -eq $Operation -and $_.typeKey -eq $TypeKey })) { $item.status | Should -Be 'Failed'; $item.message | Should -BeLike $Why }
        $collection = @{ AppCategory = 'mobileAppCategories'; PowerShellScript = 'deviceManagementScripts' }[$TypeKey]
        # The assignment of the same object is another operation, with its own valid state file.
        $method = @{ CREATE = 'DELETE'; UPDATE = 'PATCH' }[$Operation]
        @(Get-TestWrite | Where-Object { $_.Method -eq $method -and $_.Uri -like ('*/{0}/*' -f $collection) }).Count | Should -Be 0
    }
    $script:Source = Import-IbrRestoreSource -Path (New-TestBackup 'rollback') -Catalog $script:Catalog
    $script:Categories = '/deviceAppManagement/mobileAppCategories'
}

AfterAll { Clear-IbrFakeGraph }

Describe 'R2: legitimate rollbacks still work' {
    It 'deletes the objects a run created and shows their real names' {
        $run = New-TestRun
        $preview = @(Get-IbrRollbackPreview -RunFolder $run.RunFolder -Catalog $script:Catalog)
        @($preview | Where-Object status -eq 'Error').Count | Should -Be 0 -Because (@($preview.message) -join ' ')
        foreach ($item in @($preview | Where-Object operation -eq 'CREATE')) { $item.status | Should -Be 'WillWrite'; $item.targetName | Should -Be $item.displayName }
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        $rollback.Status | Should -Be 'Completed'
        @($rollback.Items | Where-Object { $_.status -eq 'RolledBack' -and $_.verification -eq 'Verified' }).Count | Should -Be 2
        @(Get-TestWrite | Where-Object Method -eq 'DELETE').Count | Should -Be 2
    }

    It 'deletes the copies of a Copy run, whose names carry the suffix' {
        $run = New-TestRun Copy
        $preview = @(Get-IbrRollbackPreview -RunFolder $run.RunFolder -Catalog $script:Catalog | Where-Object operation -eq 'CREATE')
        @($preview.targetName | Where-Object { $_ -like '* (copy)' }).Count | Should -Be 2
        (Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false).Status | Should -Be 'Completed'
    }

    It 'puts back an updated object from the state file of its run' {
        $run = New-TestRun Update
        $update = @(Read-IbrRestoreJournal -RunFolder $run.RunFolder | Where-Object { $_.operation -eq 'UPDATE' -and $_.status -eq 'Succeeded' })
        $update.Count | Should -BeGreaterThan 0
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        $rollback.Status | Should -Be 'Completed' -Because (@($rollback.Items.message) -join ' ')
        (Invoke-IbrGraphRequest -Method GET -Uri ('{0}/{1}' -f $update[0].endpoint, $update[0].targetId)).description | Should -Be 'Before the restore'
        @(Get-TestWrite | Where-Object Method -eq 'DELETE').Count | Should -Be 0
    }

    It 'sends no DELETE for an object that is already gone' {
        $run = New-TestRun
        foreach ($entry in @(Get-TestCreation $run.RunFolder)) { [void](Invoke-IbrGraphRequest -Method DELETE -Uri ('{0}/{1}' -f $entry.endpoint, $entry.targetId)) }
        $script:Sent.Clear()
        (Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false).Status | Should -Be 'Completed'
        (Get-TestWrite).Count | Should -Be 0
    }
}

Describe 'R2: the state file of an operation' {
    BeforeEach {
        $script:Run = New-TestRun Update
        $script:Outside = Join-Path $TestDrive 'outside.json'
        $update = @(Read-IbrRestoreJournal -RunFolder $script:Run.RunFolder | Where-Object { $_.operation -eq 'UPDATE' -and $_.typeKey -eq 'PowerShellScript' })[0]
        $script:StateFile = [string]$update.snapshotFile
        # A file that would pass every other check: only its place is wrong.
        Copy-Item -LiteralPath (Join-Path $script:Run.RunFolder $script:StateFile) -Destination $script:Outside
        function script:Set-StateFile([string]$Path) { Edit-TestJournal $script:Run.RunFolder { param($e) if ($e.operation -eq 'UPDATE' -and $e.typeKey -eq 'PowerShellScript') { $e.snapshotFile = $Path } } }
    }

    It 'refuses <Name>' -ForEach @(
        @{ Name = 'a path that goes up'; Path = '../../../outside.json' }
        @{ Name = 'a path that goes up through the snapshot folder'; Path = 'snapshot/../../../../outside.json' }
        @{ Name = 'a path that goes up with backslashes'; Path = 'snapshot\..\..\..\..\outside.json' }
        @{ Name = 'an absolute path'; Path = '<outside>' }
        @{ Name = 'a network path'; Path = '\\server.example.test\share\outside.json' }
        @{ Name = 'another file of the run folder'; Path = 'plan.json' }
        @{ Name = 'a sub-folder of the snapshot folder'; Path = 'snapshot/other/outside.json' }
        @{ Name = 'an alternate data stream'; Path = 'snapshot/0001-x.json:hidden.json' }
        @{ Name = 'an empty path'; Path = '' }
    ) {
        Set-StateFile $Path.Replace('<outside>', $script:Outside)
        Assert-TestRefused $script:Run 'UPDATE' 'PowerShellScript' '*not a file of the snapshot folder*'
    }

    It 'refuses a snapshot folder that is a link to another folder' {
        $folder = Join-Path $script:Run.RunFolder 'snapshot'
        $moved = Join-Path $TestDrive ('moved-' + [guid]::NewGuid().ToString('N'))
        Move-Item -LiteralPath $folder -Destination $moved
        [void](New-Item -ItemType Junction -Path $folder -Target $moved)
        Assert-TestRefused $script:Run 'UPDATE' 'PowerShellScript' '*reached through a link*'
        [IO.Directory]::Delete($folder)
    }

    It 'refuses a state file that is a hard link to an outside file' {
        $path = Join-Path $script:Run.RunFolder $script:StateFile
        [IO.File]::Delete($path)
        [void](New-Item -ItemType HardLink -Path $path -Target $script:Outside)
        Assert-TestRefused $script:Run 'UPDATE' 'PowerShellScript' '*reached through a link*'
    }

    It 'refuses a missing state file' {
        [IO.File]::Delete((Join-Path $script:Run.RunFolder $script:StateFile))
        Assert-TestRefused $script:Run 'UPDATE' 'PowerShellScript' '*is refused*missing*'
    }

    It 'refuses the state file of another operation' {
        $other = @(Read-IbrRestoreJournal -RunFolder $script:Run.RunFolder | Where-Object { $_.operation -eq 'ASSIGN' -and $_.typeKey -eq 'PowerShellScript' })[0]
        if ($null -eq $other) { $other = @(Read-IbrRestoreJournal -RunFolder $script:Run.RunFolder | Where-Object { $_.operation -eq 'UPDATE' -and $_.typeKey -ne 'PowerShellScript' })[0] }
        $other | Should -Not -BeNullOrEmpty
        Set-StateFile ([string]$other.snapshotFile)
        Assert-TestRefused $script:Run 'UPDATE' 'PowerShellScript' '*state file of another operation*'
    }

    It 'refuses a state file whose <Field> is not the one of the operation' -ForEach @(
        @{ Field = 'typeKey'; Value = 'ShellScript' }
        @{ Field = 'targetId'; Value = '11111111-1111-4111-8111-111111111111' }
        @{ Field = 'endpoint'; Value = '/deviceManagement/deviceShellScripts' }
    ) {
        $path = Join-Path $script:Run.RunFolder $script:StateFile
        $state = Read-IbrJsonFile -Path $path
        $state.$Field = $Value
        Save-IbrJsonFile -Path $path -InputObject $state -Confirm:$false
        Assert-TestRefused $script:Run 'UPDATE' 'PowerShellScript' ('*its {0} is not the one of the operation*' -f $Field)
    }

    It 'refuses a state file that holds another object' {
        $path = Join-Path $script:Run.RunFolder $script:StateFile
        $state = Read-IbrJsonFile -Path $path
        $state.object.id = '11111111-1111-4111-8111-111111111111'
        Save-IbrJsonFile -Path $path -InputObject $state -Confirm:$false
        Assert-TestRefused $script:Run 'UPDATE' 'PowerShellScript' '*holds another object*'
    }
}

Describe 'R2: only an object created by the run is deleted' {
    BeforeEach {
        $script:Run = New-TestRun
        # An object of the tenant the run knows nothing about, with the very name of the restored one.
        $script:Name = [string]@(Get-TestCreation $script:Run.RunFolder | Where-Object typeKey -eq 'AppCategory')[0].displayName
        $script:Foreign = [string](Invoke-IbrGraphRequest -Method POST -Uri $script:Categories -Body @{ displayName = $script:Name }).id
    }
    AfterEach { (Invoke-IbrGraphRequest -Method GET -Uri ('{0}/{1}' -f $script:Categories, $script:Foreign)).id | Should -Be $script:Foreign -Because 'the object of the tenant is still there' }

    It 'refuses a journal that adds a creation the plan does not hold' {
        $entry = @(Get-TestCreation $script:Run.RunFolder | Where-Object typeKey -eq 'AppCategory')[0].PSObject.Copy()
        $entry.seq = 900; $entry.itemKey = 'AppCategory|99999999-9999-4999-8999-999999999999'; $entry.sourceId = '99999999-9999-4999-8999-999999999999'; $entry.targetId = $script:Foreign
        Add-TestJournal $script:Run.RunFolder $entry
        $preview = @(Get-IbrRollbackPreview -RunFolder $script:Run.RunFolder -Catalog $script:Catalog | Where-Object seq -eq 900)[0]
        $preview.status | Should -Be 'Error'
        $preview.message | Should -BeLike '*the plan holds 0 object(s)*'
        $rollback = Invoke-IbrRestoreRollback -RunFolder $script:Run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        @($rollback.Items | Where-Object seq -eq 900)[0].status | Should -Be 'Failed'
    }

    It 'refuses two creations of the same object, instead of choosing one' {
        $creation = @(Get-TestCreation $script:Run.RunFolder | Where-Object typeKey -eq 'AppCategory')[0].PSObject.Copy()
        $creation.seq = 900; $creation.targetId = $script:Foreign
        Add-TestJournal $script:Run.RunFolder $creation
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' '*several creations*'
    }

    It 'refuses two entries with the same number' {
        $creation = @(Get-TestCreation $script:Run.RunFolder | Where-Object typeKey -eq 'AppCategory')[0].PSObject.Copy()
        $creation.targetId = $script:Foreign
        Add-TestJournal $script:Run.RunFolder $creation
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' '*several entries with this number*'
    }

    It 'refuses a creation whose start is not in the journal' {
        Edit-TestJournal $script:Run.RunFolder { param($e) if ($e.operation -eq 'CREATE' -and $e.status -eq 'Started' -and $e.typeKey -eq 'AppCategory') { $e.operation = 'PREPARE' } }
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' '*does not hold the start of this creation*'
    }

    It 'refuses a target that the plan already knew before the run' {
        $target = [string]@(Get-TestCreation $script:Run.RunFolder | Where-Object typeKey -eq 'AppCategory')[0].targetId
        Edit-TestPlan $script:Run.RunFolder { param($p) @($p.items | Where-Object typeKey -eq 'PowerShellScript')[0].targetId = $target }
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' '*existed before the run*'
    }

    It 'refuses a deletion when the plan says <Action>' -ForEach @(@{ Action = 'Update' }, @{ Action = 'Assign' }, @{ Action = 'Skip' }) {
        Edit-TestPlan $script:Run.RunFolder { param($p) @($p.items | Where-Object typeKey -eq 'AppCategory')[0].action = $Action }
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' '*the plan does not create this object*'
    }

    It 'refuses a journal whose <Field> is not the one of the plan' -ForEach @(@{ Field = 'displayName' }, @{ Field = 'sourceId' }) {
        Edit-TestJournal $script:Run.RunFolder { param($e) if ($e.typeKey -eq 'AppCategory') { $e.$Field = 'another value' } }
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' ('*{0} is not the one of the plan*' -f $Field)
    }

    It 'refuses a target id that is not an id: <Id>' -ForEach @(@{ Id = 'x/assign' }, @{ Id = '../mobileApps/x' }, @{ Id = '..' }, @{ Id = 'x?y=1' }) {
        Edit-TestJournal $script:Run.RunFolder { param($e) if ($e.typeKey -eq 'AppCategory' -and $e.operation -eq 'CREATE' -and $e.status -eq 'Succeeded') { $e.targetId = $Id } }
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' '*is not an object id*'
    }

    It 'refuses a journal moved from another run' {
        $other = $script:Run
        $script:Run = Invoke-TestRestore 'Copy'
        Copy-Item -LiteralPath (Join-Path $other.RunFolder 'journal.jsonl') -Destination (Join-Path $script:Run.RunFolder 'journal.jsonl') -Force
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' '*belongs to the run*'
    }

    It 'refuses a run folder without its plan' {
        [IO.File]::Delete((Join-Path $script:Run.RunFolder 'plan.json'))
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' '*no readable plan.json*'
    }

    It 'keeps an object whose real name is another one, and shows that name' {
        $target = @(Get-TestCreation $script:Run.RunFolder | Where-Object typeKey -eq 'AppCategory')[0].targetId
        [void](Invoke-IbrGraphRequest -Method PATCH -Uri ('{0}/{1}' -f $script:Categories, $target) -Body @{ displayName = 'Renamed by an administrator' })
        $preview = @(Get-IbrRollbackPreview -RunFolder $script:Run.RunFolder -Catalog $script:Catalog | Where-Object { $_.operation -eq 'CREATE' -and $_.typeKey -eq 'AppCategory' })[0]
        $preview.targetName | Should -Be 'Renamed by an administrator'
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' "*'Renamed by an administrator'*is kept*the restore created an object named*"
    }

    It 'keeps an existing object with the same name, created before the run' {
        # The journal is changed to name it: name and type match, only the creation date tells.
        $real = $script:IbrFakeStore.Collections.Keys | Where-Object { $_ -like '*mobileAppCategories' }
        $script:IbrFakeStore.Collections[$real][$script:Foreign]['createdDateTime'] = '2026-11-02T08:15:30Z'
        Edit-TestJournal $script:Run.RunFolder { param($e) if ($e.typeKey -eq 'AppCategory' -and $e.PSObject.Properties['targetId'] -and $e.targetId) { $e.targetId = $script:Foreign } }
        Assert-TestRefused $script:Run 'CREATE' 'AppCategory' '*created on 2026-11-02 08:15 UTC, not during this run*'
    }

    It 'refuses an update whose target is not the one of the plan' {
        $update = New-TestRun Update
        $script:Foreign = [string](Invoke-IbrGraphRequest -Method POST -Uri $script:Categories -Body @{ displayName = $script:Name }).id
        Edit-TestJournal $update.RunFolder { param($e) if ($e.typeKey -eq 'PowerShellScript' -and $e.operation -eq 'UPDATE') { $e.targetId = '11111111-1111-4111-8111-111111111111' } }
        Assert-TestRefused $update 'UPDATE' 'PowerShellScript' '*the target is not the one of the plan*'
    }

    It 'reads the object again after the confirmation, just before the DELETE' {
        # The object is renamed between the first check and the deletion (a confirmation can wait).
        $script:Reads = 0
        $target = [string]@(Get-TestCreation $script:Run.RunFolder | Where-Object typeKey -eq 'AppCategory')[0].targetId
        $inner = Get-IbrGraphTransport
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if ($Method -eq 'GET' -and $Uri -like ('*/mobileAppCategories/{0}*' -f $target)) {
                $script:Reads++
                if ($script:Reads -eq 2) { [void](& $inner 'PATCH' ('https://graph.microsoft.com/beta/deviceAppManagement/mobileAppCategories/' + $target) '{"displayName":"Renamed meanwhile"}') }
            }
            & $inner $Method $Uri $Body
        }.GetNewClosure()
        $rollback = Invoke-IbrRestoreRollback -RunFolder $script:Run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        $item = @($rollback.Items | Where-Object { $_.operation -eq 'CREATE' -and $_.typeKey -eq 'AppCategory' })[0]
        $item.status | Should -Be 'Failed'
        $item.message | Should -BeLike '*Renamed meanwhile*is kept*'
        @(Get-TestWrite | Where-Object { $_.Method -eq 'DELETE' -and $_.Uri -like "*$target*" }).Count | Should -Be 0
    }
}

Describe 'R1: the rollback of the window asks for the confirmations of a restore' {
    BeforeAll {
        # Functions of the window, run here with simulated controls; background jobs run at once.
        $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1'), [ref]$null, [ref]$null)
        $code = @($ast.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] }, $false) | Where-Object { $_.Name -eq 'Test-IbrGuiTermsCheck' -or ($_.Name -like '*IbrGui*Rollback*' -and $_.Name -notlike '*DependencyText') -or $_.Name -eq 'Test-IbrGuiWriteReady' } | ForEach-Object { $_.Extent.Text })
        . ([scriptblock]::Create($code -join "`n"))
        $Demo = $false
        [void]$Demo
        function Show-IbrGuiMessage {
            param($Text, $Icon, $Buttons)
            [void]$Icon
            $script:Messages.Add($Text)
            if ($Buttons -ne 'YesNo') { return 'OK' }
            $script:Question = $Text
            if ($script:WhileAsking) { & $script:WhileAsking }
            return $script:Answer
        }
        function Update-IbrGuiRunList { }
        function Update-IbrGuiCommandState { }
        function Show-IbrGuiRunDetail { param($RollbackResult) $script:Result = $RollbackResult; if (Get-Command Clear-IbrGuiRollbackPreview -ErrorAction SilentlyContinue) { Clear-IbrGuiRollbackPreview } }
        function Update-IbrGuiRollbackSelection { }
        function Write-IbrGuiError { param($Message) $script:Messages.Add($Message) }
        function Start-IbrGuiJob {
            param($Title, $Script, $Arguments = @(), $Context = @{}, $OnSuccess, $OnFailure)
            $script:Jobs.Add($Title)
            $IbrGuiWorker = @{ Catalog = $script:Catalog }
            [void]$IbrGuiWorker
            try { $output = @(& ([scriptblock]::Create($Script.ToString())) @Arguments) }
            catch { $script:Messages.Add($_.Exception.Message); if ($OnFailure) { & $OnFailure $_.Exception.Message $Context }; return $true }
            if ($OnSuccess) { & $OnSuccess $(if ($output.Count) { $output[-1] } else { $null }) $Context }
            return $true
        }
        function Initialize-TestWindow($Run, [string]$Environment = 'Test', [string]$Usage = 'BackupAndRestore') {
            $script:Messages = [Collections.Generic.List[string]]::new()
            $script:Jobs = [Collections.Generic.List[string]]::new()
            $script:Answer = 'Yes'; $script:Question = ''; $script:Result = $null; $script:WhileAsking = $null; $script:RollbackUpdating = $false
            $row = [pscustomobject]@{ RunId = $Run.RunId; Folder = $Run.RunFolder; TargetTenantId = $script:TargetTenant }
            $script:Ui = @{
                RunsGrid = [pscustomobject]@{ SelectedItem = $row }; RollbackGrid = ([pscustomobject]@{ ItemsSource = $null } | Add-Member -MemberType ScriptMethod -Name CommitEdit -Value { $true } -PassThru)
                RollbackSelectionText = [pscustomobject]@{ Text = '' }; RollbackConfirmPanel = [pscustomobject]@{ Visibility = 'Collapsed' }
                RollbackConfirmTenantBox = [pscustomobject]@{ Text = '' }; RollbackProductionCheck = [pscustomobject]@{ IsChecked = $false }
                RollbackTermsCheck = [pscustomobject]@{ IsChecked = $false }
            }
            $model = @(Get-IbrRollbackSelectionModel -RunFolder $Run.RunFolder)
            $script:RollbackModel = $model
            $script:RollbackTable = [pscustomobject]@{ Rows = @($model | ForEach-Object { @{ Seq = [int]$_.seq; Name = [string]$_.displayName; RealName = ''; Preview = ''; Writes = '' } }) }
            $script:State = @{
                Connection = [pscustomobject]@{ TenantId = $script:TargetTenant; Scopes = @(Get-IbrRequiredWritePermission -Types @($script:Catalog.types)) }; Catalog = $script:Catalog
                Profile = [pscustomobject]@{ Name = 'lab'; Environment = $Environment; Usage = $Usage; AuthMode = 'Delegated'; TenantId = $script:TargetTenant }
                Runs = @($row); LastRollback = $null; RollbackPreview = $null
                RollbackCheck = [pscustomobject]@{ Valid = $true; Problems = @(); Seq = [int[]]@($model | Where-Object { $_.operation -eq 'CREATE' } | ForEach-Object { [int]$_.seq }) }
            }
            $script:Sent.Clear()
        }
        function Get-TestDelete { return @(Get-TestWrite | Where-Object Method -eq 'DELETE') }
    }
    BeforeEach { $script:Run = New-TestRun }
    AfterEach { Get-IbrGraphWritePolicyState | Should -BeNullOrEmpty -Because 'the write policy is removed after a rollback' }

    It 'writes nothing without the typed id of the target tenant' {
        Initialize-TestWindow $script:Run
        Invoke-IbrGuiRollbackPreview
        Invoke-IbrGuiRollback
        (Get-TestWrite).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike '*type the id of the target tenant*'
        $script:Ui.RollbackConfirmTenantBox.Text = $script:SourceTenant
        Invoke-IbrGuiRollback
        (Get-TestWrite).Count | Should -Be 0 -Because 'the id typed is the one of another tenant'
    }

    It 'writes nothing to a Production tenant without its confirmation, then works with it' {
        Initialize-TestWindow $script:Run -Environment Production
        Invoke-IbrGuiRollbackPreview
        $script:Ui.RollbackConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.RollbackTermsCheck.IsChecked = $true
        Invoke-IbrGuiRollback
        (Get-TestWrite).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike '*tick the production confirmation*'
        $script:Ui.RollbackProductionCheck.IsChecked = $true
        Invoke-IbrGuiRollback
        (Get-TestDelete).Count | Should -Be 2
        [string]$script:Result.Status | Should -Be 'Completed'
    }

    It 'writes nothing until the terms of use are accepted, then works, and asks them again' {
        Initialize-TestWindow $script:Run
        Invoke-IbrGuiRollbackPreview
        $script:Ui.RollbackConfirmTenantBox.Text = $script:TargetTenant
        Invoke-IbrGuiRollback
        (Get-TestWrite).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike '*accept the terms of use*'
        $script:Ui.RollbackTermsCheck.IsChecked = $true
        Invoke-IbrGuiRollback
        (Get-TestDelete).Count | Should -Be 2
        $script:Ui.RollbackTermsCheck.IsChecked | Should -BeFalse
    }

    It 'never writes with a BackupOnly profile, every confirmation given' {
        Initialize-TestWindow $script:Run
        Invoke-IbrGuiRollbackPreview
        $script:State.Profile.Environment = 'Production'; $script:State.Profile.Usage = 'BackupOnly'
        $script:Ui.RollbackConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.RollbackTermsCheck.IsChecked = $true
        $script:Ui.RollbackProductionCheck.IsChecked = $true
        Invoke-IbrGuiRollback
        (Get-TestWrite).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike '*BackupOnly*'
    }

    It 'makes the dry run again, shows the real names, asks, then writes only what was shown, under the write policy' {
        Initialize-TestWindow $script:Run
        Invoke-IbrGuiRollbackPreview
        $script:Ui.RollbackConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.RollbackTermsCheck.IsChecked = $true
        Invoke-IbrGuiRollback
        @($script:Jobs) | Should -Be @('Rollback dry run', 'Rollback check', 'Rollback')
        foreach ($entry in @(Get-TestCreation $script:Run.RunFolder)) { $script:Question | Should -BeLike ("*Delete {0} '{1}'*" -f $entry.typeKey, $entry.displayName) }
        (Get-TestDelete).Count | Should -Be 2
        @($script:Sent | Where-Object { $_.Method -ne 'GET' -and -not $_.Policy }).Count | Should -Be 0
        $script:Ui.RollbackConfirmTenantBox.Text | Should -Be '' -Because 'the next rollback has to be confirmed again'
    }

    It 'writes nothing when the last question is answered No' {
        Initialize-TestWindow $script:Run
        Invoke-IbrGuiRollbackPreview
        $script:Ui.RollbackConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.RollbackTermsCheck.IsChecked = $true
        $script:Answer = 'No'
        Invoke-IbrGuiRollback
        (Get-TestWrite).Count | Should -Be 0
        $script:Question | Should -Not -BeNullOrEmpty
    }

    It 'stops when the tenant changed <When>' -ForEach @(@{ When = 'after the dry run' }, @{ When = 'while the last question was open' }) {
        Initialize-TestWindow $script:Run
        Invoke-IbrGuiRollbackPreview
        $script:Ui.RollbackConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.RollbackTermsCheck.IsChecked = $true
        $target = @(Get-TestCreation $script:Run.RunFolder | Where-Object typeKey -eq 'PowerShellScript')[0]
        # Same name, same writes: only a value of the object is another one.
        $change = { [void](Invoke-IbrGraphRequest -Method PATCH -Uri ('{0}/{1}' -f $target.endpoint, $target.targetId) -Body @{ description = 'Changed by somebody else' }) }.GetNewClosure()
        if ($When -eq 'after the dry run') { & $change } else { $script:WhileAsking = $change }
        Invoke-IbrGuiRollback
        (Get-TestDelete).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike '*changed since the dry run*'
        $script:Ui.RollbackConfirmTenantBox.Text | Should -Be '' -Because 'the new dry run has to be confirmed again'
    }

    It 'stops when the state of the run folder changed after the dry run' {
        $update = New-TestRun Update
        Initialize-TestWindow $update
        $script:State.RollbackCheck.Seq = [int[]]@($script:RollbackModel | Where-Object { $_.operation -eq 'UPDATE' } | ForEach-Object { [int]$_.seq })
        Invoke-IbrGuiRollbackPreview
        $script:Ui.RollbackConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.RollbackTermsCheck.IsChecked = $true
        $file = [string]@(Read-IbrRestoreJournal -RunFolder $update.RunFolder | Where-Object operation -eq 'UPDATE')[0].snapshotFile
        $path = Join-Path $update.RunFolder $file
        $state = Read-IbrJsonFile -Path $path
        $state.object.description = 'Another previous value'
        Save-IbrJsonFile -Path $path -InputObject $state -Confirm:$false
        Invoke-IbrGuiRollback
        (Get-TestWrite).Count | Should -Be 0
        ($script:Messages -join ' ') | Should -BeLike '*changed since the dry run*'
    }

    It 'does not offer the rollback when the dry run refuses an operation' {
        Initialize-TestWindow $script:Run
        Edit-TestJournal $script:Run.RunFolder { param($e) if ($e.typeKey -eq 'AppCategory') { $e.displayName = 'Another name' } }
        Invoke-IbrGuiRollbackPreview
        $script:State.RollbackPreview | Should -BeNullOrEmpty
        $script:Ui.RollbackConfirmPanel.Visibility | Should -Be 'Collapsed'
        $script:Ui.RollbackConfirmTenantBox.Text = $script:TargetTenant; $script:Ui.RollbackTermsCheck.IsChecked = $true
        Invoke-IbrGuiRollback
        (Get-TestWrite).Count | Should -Be 0
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB1P0NHndqwnymK
# aLuZY6tSoH5zQF4JPtFPsb6CBy/8aqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIEFXE7obKNNcjPQcz5fzqGgTrVCLaA9vANICyRBxaR9SMA0GCSqG
# SIb3DQEBAQUABIIBgK0s8BikyFlSbK3LWIBdIzq0kKO7nTv99JAJTwHkfbxjHUTZ
# iQw18Ee/1zMUUI8awBcrI/VhF6lQf34NO7yGsAHC9flzT7BxtmiAQ0t/ig84hQ4R
# gGoxBhh7VkSzTjNXp8EchXKlUgWwlRNddQQyjxWHfIjl8QEAVPBF0ApTQk9Tq1zh
# WcnH+oJgJi7uzjAKJE64v9c2WRtiSE2oNhU3R7A8ZimBHO+BcgVnJJ2zwAZYv1bv
# RmlElymWLfPNas8yFfk7IQgFGvRTo7UL3vwxtT6EaOTq/1Oq125CV7kzoRswU8yS
# qTCslh8UHtNMMN2O91YlbqCCON6Ma5rK9Yg+DmZzibjyiR0vor+uzDVEHxTaRnJh
# Xj3WCtKpBq8TCUgdRz+wjkNcwqLX9BOVWj9H/dhoLlVgG9d5nxY4PYaa2UxrsCn7
# RYWvoFQxmyV/HbWy3j71usHuBvphrekPTquI6MxaXFR45loYGVeq4jPYpywNuwKU
# VWsdYc85dQZa8OW/fqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MThaMC8GCSqGSIb3DQEJBDEiBCCL+Z0Zb3sLM/7e7TQCStdAzQftYC0h0poCbTfJ
# 6YQsXjANBgkqhkiG9w0BAQEFAASCAgAnivdseh+DwqoXzaeh/8ML3GV93j7NVKbk
# T+V/l5yPKsvX/y1vJslX7JCW+Q2yNtp+jQQbgq+D/MiGu0Y/KhcTd4I2M2l/JJom
# vonPvGOhE4phDk0P4X1Srlaw9Ysc1vTUjHz5VXI2B1hfmYBdUAFluzKXqr9QkYrj
# eVrxkcB3YEWX35/CjL6UmgoabnI69qJEgk4ZO9Iq/k9KLgoWPygn6sgpdkAmukq5
# aZzHlFVeuZ8jdnuy2vpHxvhbQHvmWlyriAURO2VzFE/wG8Vaya0JALEhjiPKZOqi
# khdpv23YWHD0k1asWxR1Z8vICIB/a9RHSQtJjaKdq+8NTm1bXfDzZxx7UltAtVM7
# pGwuM2rHAUYIPsn36NNwiyMA6iI/6cATtY6ZDVWtGAlLY0PUys3xfkMGdaSS7yOU
# nlXYtrJvCFkJXF2Vs0wt+E3/yPDI8l732nJdeyqubt2PR5FTt4GwHDe97iF5834H
# UpU7y/X1QIcHU1IbLXOsoT/yjFuEvt/HxcBHQSMV21eCyBDH1+rRRNnSfxJF1SOx
# /XLdicEPKMbVvzYJl5g5xIfuRYnqSyziVGV5zRFK/FAyqCHo7B2Lpsgb2xynbQ0L
# EXg4J8eLO3k+drdzVbnreggfe/az3ihRz3QmZUWK0gXuBtYbAtw7uVDTJ8aHjU6h
# +gjLtQ9xww==
# SIG # End signature block
