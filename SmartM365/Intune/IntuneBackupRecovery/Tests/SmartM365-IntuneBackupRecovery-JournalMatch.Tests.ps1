#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the journal match (method Journal): Intune lists lag behind a creation, so a
    restore run again must find the object it created in the restore journals, read it again by
    its id and never create it a second time. The fake tenant reproduces what Graph did on the
    test tenant: the object is read by its id but left out of the collection list. No network
    request is sent.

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
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:TargetGroups = @(
        @{ id = 'b2000001-0000-4000-8000-000000000001'; displayName = 'Contoso-Paris-Admins'; mailNickname = 'contoso-paris-admins'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() },
        @{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership') }
    )
    Initialize-IbrFakeWritableGraph
    $script:BackupPath = (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 18, 9, 0, 0, [DateTimeKind]::Utc))).Path
    $script:Source = Import-IbrRestoreSource -Path $script:BackupPath -Catalog $script:Catalog

    $script:Key = 'DeviceComplianceScript|c5000001-b1c2-4d3e-a4f5-a6b7c8d9e002'
    $script:Collection = '/deviceManagement/deviceComplianceScripts'

    function Reset-JmTarget { Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups }
    function New-JmRoot { Join-Path $TestDrive ('runs-' + [guid]::NewGuid().ToString('N').Substring(0, 8)) }
    function New-JmPlan {
        param([string]$RunRoot, [string]$Mode = 'MissingOnly', [string[]]$Keys = @($script:Key), [string]$AssignmentMode = 'Merge', [string]$TargetTenant = $script:TargetTenant)
        $types = @($script:Catalog.types | Where-Object { $_.key -in @($script:Source.Items.TypeKey) -or $_.referenceKind -in @('Group', 'ScopeTag', 'AssignmentFilter') })
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types $types
        $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $TargetTenant -RunRoot $RunRoot
        $matched = @{}
        foreach ($mapKey in @($map.Entries.Keys)) { $matched[$mapKey] = [pscustomobject]@{ status = $map.Entries[$mapKey].status; method = $map.Entries[$mapKey].method; targetId = $map.Entries[$mapKey].targetId; reason = $map.Entries[$mapKey].reason } }
        $plan = New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -Mode $Mode -AssignmentMode $AssignmentMode -IncludeKey $Keys -TargetEnvironment Test -AllowUnvalidatedTypes
        return [pscustomobject]@{ Map = $map; Plan = $plan; Matched = $matched }
    }
    function Invoke-JmRun {
        param($Planned, [string]$RunRoot)
        return Invoke-IbrRestorePlan -Plan $Planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $Planned.Map -RunRoot $RunRoot -Confirm:$false
    }
    function Get-JmEntry($Planned, [string]$Key = $script:Key) {
        $kind, $id = $Key.Split('|', 2)
        $type = @($script:Catalog.types | Where-Object key -eq $kind)[0]
        return $Planned.Matched[('{0}|{1}' -f [string]$type.referenceKind, $id)]
    }
    function Get-JmItem($Planned, [string]$Key = $script:Key) { @($Planned.Plan.items | Where-Object key -eq $Key)[0] }
    function Get-JmCreate([string]$Collection = $script:Collection) { @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Path -eq $Collection }).Count }
    function Get-JmStored([string]$Collection = $script:Collection) { @(Get-IbrFakeStoredItem -CollectionPath $Collection) }
    # First restore: creates the object, then Intune leaves it out of the list (list lag).
    function Initialize-JmCreated {
        param([string]$RunRoot, [string[]]$Keys = @($script:Key))
        $run = Invoke-JmRun -Planned (New-JmPlan -RunRoot $RunRoot -Keys $Keys) -RunRoot $RunRoot
        foreach ($item in @($run.Items)) { if ($item.targetId) { [void]$script:IbrFakeStore.HiddenFromList.Add([string]$item.targetId) } }
        $script:IbrFakeStore.Writes.Clear()
        return $run
    }
    function Set-JmJournal([string]$RunFolder, [scriptblock]$Change) {
        $path = Join-Path $RunFolder 'journal.jsonl'
        $lines = [Collections.Generic.List[string]]::new([string[]][IO.File]::ReadAllLines($path))
        & $Change $lines
        [IO.File]::WriteAllText($path, (($lines | Where-Object { $_ }) -join "`n") + "`n", [Text.UTF8Encoding]::new($false))
    }
    function Copy-JmRun([string]$RunFolder, [string]$NewRunId) {
        $target = Join-Path (Split-Path -Path $RunFolder -Parent) $NewRunId
        Copy-Item -LiteralPath $RunFolder -Destination $target -Recurse
        $oldRunId = Split-Path -Path $RunFolder -Leaf
        $journalPath = Join-Path $target 'journal.jsonl'
        [IO.File]::WriteAllText($journalPath, [IO.File]::ReadAllText($journalPath).Replace($oldRunId, $NewRunId), [Text.UTF8Encoding]::new($false))
        return $target
    }
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Journal match: an object read by its id but not yet in the list' {
    BeforeEach { Reset-JmTarget; $script:Root = New-JmRoot }

    It 'reproduces the Graph behaviour: the item is read by its id, the list does not show it' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        $list = Invoke-IbrGraphRequest -Method GET -Uri $script:Collection -Api beta
        @($list.value).Count | Should -Be 0
        (Invoke-IbrGraphRequest -Method GET -Uri ('{0}/{1}' -f $script:Collection, $id) -Api beta).id | Should -Be $id
    }

    It 'a restore run again from the same computer maps the object by its journal and creates nothing' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $planned = New-JmPlan -RunRoot $script:Root
        $entry = Get-JmEntry $planned
        $entry.status | Should -Be 'Mapped'
        $entry.method | Should -Be 'Journal'
        $entry.targetId | Should -Be ([string]@($run.Items)[0].targetId)
        $entry.reason | Should -BeLike ('*' + $run.RunId + '*')
        (Get-JmItem $planned).action | Should -Be 'Skip'
        (Get-JmItem $planned).match | Should -Be 'Journal'
        $null = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        Get-JmCreate | Should -Be 0
        @(Get-JmStored).Count | Should -Be 1
    }

    It 'without the journal (no run root) the engine would create the object again: the gap the journal closes' {
        $null = Initialize-JmCreated -RunRoot $script:Root
        (Get-JmItem (New-JmPlan -RunRoot '')).action | Should -Be 'Create'
    }

    It 'only reads (GET) to confirm the object' {
        $null = Initialize-JmCreated -RunRoot $script:Root
        $script:IbrFakeStore.Requests.Clear()
        $null = New-JmPlan -RunRoot $script:Root
        @($script:IbrFakeStore.Requests | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
        @($script:IbrFakeStore.Requests | Where-Object { $_ -like ('GET beta {0}/*' -f $script:Collection) }).Count | Should -BeGreaterOrEqual 1
    }

    It 'MissingAndUpdate with no change left writes nothing and creates nothing' {
        $null = Initialize-JmCreated -RunRoot $script:Root
        $planned = New-JmPlan -RunRoot $script:Root -Mode MissingAndUpdate
        (Get-JmItem $planned).action | Should -Be 'Update'
        @(Get-IbrPlanChangePreview -Plan $planned.Plan -Source $script:Source -Map $planned.Map | Where-Object { $_.key -eq $script:Key -and $_.status -ne 'NoChange' }).Count | Should -Be 0
        Get-JmCreate | Should -Be 0
    }

    It 'a real change in the target gives an Update of that object (PATCH), never a Create' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        $script:IbrFakeStore.Collections["beta $script:Collection"][$id]['publisher'] = 'Changed in the target since the restore'
        $planned = New-JmPlan -RunRoot $script:Root -Mode MissingAndUpdate
        (Get-JmItem $planned).action | Should -Be 'Update'
        $preview = @(Get-IbrPlanChangePreview -Plan $planned.Plan -Source $script:Source -Map $planned.Map | Where-Object key -eq $script:Key)
        $preview[0].status | Should -Not -Be 'NoChange'
        $null = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        Get-JmCreate | Should -Be 0
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'PATCH' -and $_.Path -eq ('{0}/{1}' -f $script:Collection, $id) }).Count | Should -Be 1
    }

    It 'AssignmentsOnly applies the assignments to the object found by its journal' {
        $null = Initialize-JmCreated -RunRoot $script:Root
        $planned = New-JmPlan -RunRoot $script:Root -Mode AssignmentsOnly -AssignmentMode Replace
        (Get-JmEntry $planned).method | Should -Be 'Journal'
        # Same assignments as the backup: nothing to apply; above all no Create and no Blocked.
        (Get-JmItem $planned).action | Should -BeIn @('Assign', 'Skip')
        $null = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        Get-JmCreate | Should -Be 0
    }

    It 'Copy still creates a copy (by design), and the journal of a Copy run is never used as a match' {
        $null = Initialize-JmCreated -RunRoot $script:Root
        $copy = New-JmPlan -RunRoot $script:Root -Mode Copy
        (Get-JmItem $copy).action | Should -Be 'Create'
        $copyRun = Invoke-JmRun -Planned $copy -RunRoot $script:Root
        [void]$script:IbrFakeStore.HiddenFromList.Add([string]@($copyRun.Items)[0].targetId)
        $evidence = Read-IbrJournalCreateEvidence -RunRoot $script:Root -TargetTenantId $script:TargetTenant -SourceTenantId $script:SourceTenant
        @($evidence[$script:Key].Succeeded).Count | Should -Be 1
    }
}

Describe 'Journal match: what the journal proves' {
    BeforeEach { Reset-JmTarget; $script:Root = New-JmRoot }

    It 'a creation rolled back is not reused: the object is created again, once' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        $rollback.Status | Should -Be 'Completed'
        $script:IbrFakeStore.Writes.Clear()
        $planned = New-JmPlan -RunRoot $script:Root
        (Get-JmEntry $planned).status | Should -Be 'Missing'
        (Get-JmItem $planned).action | Should -Be 'Create'
        $null = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        Get-JmCreate | Should -Be 1
        @(Get-JmStored).Count | Should -Be 1
    }

    It 'a creation whose outcome is unknown (CREATE Started only) blocks any new creation until it is reconciled' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $folder = Copy-JmRun -RunFolder $run.RunFolder -NewRunId '20261220-120000-aaaaaa'
        Remove-Item -LiteralPath $run.RunFolder -Recurse -Force
        Set-JmJournal -RunFolder $folder -Change { param($Lines) $keep = @($Lines | Select-Object -First 1); $Lines.Clear(); $Lines.AddRange([string[]]$keep) }
        $script:IbrFakeStore.Collections["beta $script:Collection"].Clear()
        $planned = New-JmPlan -RunRoot $script:Root
        (Get-JmEntry $planned).status | Should -Be 'Unconfirmed'
        (Get-JmEntry $planned).reason | Should -BeLike '*outcome is not recorded*'
        $item = Get-JmItem $planned
        $item.action | Should -Be 'Blocked'
        ($item.reasons -join ' ') | Should -BeLike '*not created again until that is confirmed*'
        $null = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        Get-JmCreate | Should -Be 0
        # Checked outside the tool: the object was not created. The Started entry is kept as it is.
        $null = Add-IbrCreateReconciliation -RunFolder $folder -Seq 1 -Outcome NotCreated -Evidence 'Not in the Intune admin center.' -Confirm:$false
        @(Read-IbrRestoreJournal -RunFolder $folder)[0].status | Should -Be 'Started'
        (Get-JmItem (New-JmPlan -RunRoot $script:Root)).action | Should -Be 'Create'
    }

    It 'a reconciliation Created points to the object found, which is then matched by its journal' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        Set-JmJournal -RunFolder $run.RunFolder -Change { param($Lines) $keep = @($Lines | Select-Object -First 1); $Lines.Clear(); $Lines.AddRange([string[]]$keep) }
        { Add-IbrCreateReconciliation -RunFolder $run.RunFolder -Seq 1 -Outcome Created -Evidence 'x' -Confirm:$false } | Should -Throw '*needs the -TargetId*'
        $null = Add-IbrCreateReconciliation -RunFolder $run.RunFolder -Seq 1 -Outcome Created -TargetId $id -Evidence 'Found in the admin center.' -Confirm:$false
        { Add-IbrCreateReconciliation -RunFolder $run.RunFolder -Seq 1 -Outcome NotCreated -Evidence 'x' -Confirm:$false } | Should -Throw '*already has a recorded outcome*'
        $entry = Get-JmEntry (New-JmPlan -RunRoot $script:Root)
        $entry.method | Should -Be 'Journal'
        $entry.targetId | Should -Be $id
    }

    It 'two journals naming two objects that both still exist are contradictory: the item is blocked' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $first = [string]@($run.Items)[0].targetId
        $second = 'c5ffffff-0000-4000-8000-00000000c502'
        $copy = Copy-IbrFakeValue $script:IbrFakeStore.Collections["beta $script:Collection"][$first]
        $copy['id'] = $second
        $script:IbrFakeStore.Collections["beta $script:Collection"][$second] = $copy
        [void]$script:IbrFakeStore.HiddenFromList.Add($second)
        $other = Copy-JmRun -RunFolder $run.RunFolder -NewRunId '20261220-120000-bbbbbb'
        Set-JmJournal -RunFolder $other -Change { param($Lines) for ($i = 0; $i -lt $Lines.Count; $i++) { $Lines[$i] = $Lines[$i].Replace($first, $second) } }
        $planned = New-JmPlan -RunRoot $script:Root
        (Get-JmEntry $planned).status | Should -Be 'Ambiguous'
        (Get-JmItem $planned).action | Should -Be 'Blocked'
        $null = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        Get-JmCreate | Should -Be 0
    }

    It 'an object deleted outside the tool then created again with the same name is matched by the list, never created a third time' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $first = [string]@($run.Items)[0].targetId
        $again = Copy-IbrFakeValue $script:IbrFakeStore.Collections["beta $script:Collection"][$first]
        $script:IbrFakeStore.Collections["beta $script:Collection"].Remove($first)
        $again['id'] = 'c5eeeeee-0000-4000-8000-00000000c503'
        $script:IbrFakeStore.Collections["beta $script:Collection"][$again['id']] = $again
        $planned = New-JmPlan -RunRoot $script:Root
        (Get-JmEntry $planned).method | Should -Be 'Name'
        (Get-JmEntry $planned).targetId | Should -Be $again['id']
        $null = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        Get-JmCreate | Should -Be 0
    }

    It 'an object deleted outside the tool and not in the list is not reused (HTTP 404): it is created again, once' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $script:IbrFakeStore.Collections["beta $script:Collection"].Remove([string]@($run.Items)[0].targetId)
        $planned = New-JmPlan -RunRoot $script:Root
        (Get-JmEntry $planned).status | Should -Be 'Missing'
        (Get-JmEntry $planned).reason | Should -BeLike '*no longer exists*'
        (Get-JmItem $planned).action | Should -Be 'Create'
    }

    It 'an object renamed since its creation no longer has the identity of the backup object: it is not reused' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $script:IbrFakeStore.Collections["beta $script:Collection"][[string]@($run.Items)[0].targetId]['displayName'] = 'Renamed by someone'
        $planned = New-JmPlan -RunRoot $script:Root
        (Get-JmEntry $planned).status | Should -Be 'Missing'
        (Get-JmEntry $planned).reason | Should -BeLike '*no longer has the same name*'
    }

    It 'a journal of another source tenant is ignored; a plan naming another target tenant makes the run untrusted' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $planPath = Join-Path $run.RunFolder 'plan.json'
        $text = [IO.File]::ReadAllText($planPath)
        [IO.File]::WriteAllText($planPath, $text.Replace($script:SourceTenant, '11111111-2222-4333-8444-555555555555'), [Text.UTF8Encoding]::new($false))
        (Read-IbrJournalCreateEvidence -RunRoot $script:Root -TargetTenantId $script:TargetTenant -SourceTenantId $script:SourceTenant).Count | Should -Be 0
        [IO.File]::WriteAllText($planPath, $text.Replace($script:TargetTenant, '11111111-2222-4333-8444-555555555555'), [Text.UTF8Encoding]::new($false))
        $planned = New-JmPlan -RunRoot $script:Root
        (Get-JmEntry $planned).status | Should -Be 'Unconfirmed'
        (Get-JmEntry $planned).reason | Should -BeLike '*another target tenant*'
        (Get-JmItem $planned).action | Should -Be 'Blocked'
    }
}

Describe 'Journal match: a damaged or changed journal is never trusted' {
    BeforeEach { Reset-JmTarget; $script:Root = New-JmRoot; $script:Run = Initialize-JmCreated -RunRoot $script:Root }

    It 'blocks the item when <Name>' -ForEach @(
        @{ Name = 'a line in the middle is damaged'; Change = { param($Lines) $Lines[0] = '{"seq":1,"timeUtc": broken' }; Expect = '*line 1 is damaged*' }
        @{ Name = 'a sequence number was changed'; Change = { param($Lines) $Lines[1] = $Lines[1].Replace('"seq":2', '"seq":5') }; Expect = '*seq 5 found where 2 was expected*' }
        @{ Name = 'an entry was moved from another run'; Change = { param($Lines) $Lines[1] = [regex]::Replace($Lines[1], '"runId":"[^"]+"', '"runId":"20200101-000000-ffffff"') }; Expect = '*belongs to another run*' }
        @{ Name = 'an outcome refers to another item'; Change = { param($Lines) $Lines[1] = $Lines[1].Replace('"refSeq":1', '"refSeq":9') }; Expect = '*refers to seq 9*' }
        @{ Name = 'a creation that succeeded lost its target id'; Change = { param($Lines) $Lines[1] = [regex]::Replace($Lines[1], '"targetId":"[^"]+",', '') }; Expect = '*has no target id*' }
    ) {
        Set-JmJournal -RunFolder $script:Run.RunFolder -Change $Change
        $planned = New-JmPlan -RunRoot $script:Root
        (Get-JmEntry $planned).status | Should -Be 'Unconfirmed'
        (Get-JmEntry $planned).reason | Should -BeLike $Expect
        (Get-JmItem $planned).action | Should -Be 'Blocked'
        $null = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        Get-JmCreate | Should -Be 0
    }

    It 'a damaged last line is an interrupted write: the outcome it held is unknown, so the item is blocked' {
        Set-JmJournal -RunFolder $script:Run.RunFolder -Change { param($Lines) $Lines[$Lines.Count - 1] = $Lines[$Lines.Count - 1].Substring(0, 40) }
        $planned = New-JmPlan -RunRoot $script:Root
        (Get-JmEntry $planned).status | Should -Be 'Unconfirmed'
        (Get-JmItem $planned).action | Should -Be 'Blocked'
    }

    It 'a missing plan.json makes the run untrusted' {
        Remove-Item -LiteralPath (Join-Path $script:Run.RunFolder 'plan.json')
        (Get-JmEntry (New-JmPlan -RunRoot $script:Root)).reason | Should -BeLike '*plan.json is missing*'
    }

    It 'the journal match never changes a journal' {
        $hash = (Get-FileHash -LiteralPath (Join-Path $script:Run.RunFolder 'journal.jsonl')).Hash
        $null = New-JmPlan -RunRoot $script:Root
        (Get-FileHash -LiteralPath (Join-Path $script:Run.RunFolder 'journal.jsonl')).Hash | Should -Be $hash
    }
}

Describe 'Journal match: other computers and other types' {
    BeforeEach { Reset-JmTarget }

    It 'a restore run again without local history relies on the list: once the list shows the object, it is matched by name' {
        $null = Initialize-JmCreated -RunRoot (New-JmRoot)
        $script:IbrFakeStore.HiddenFromList.Clear()
        $planned = New-JmPlan -RunRoot (New-JmRoot)
        (Get-JmEntry $planned).method | Should -Be 'Name'
        (Get-JmItem $planned).action | Should -Be 'Skip'
    }

    It 'known limitation: without local history and while the list lags, the engine cannot see the object' {
        $null = Initialize-JmCreated -RunRoot (New-JmRoot)
        (Get-JmItem (New-JmPlan -RunRoot (New-JmRoot))).action | Should -Be 'Create'
    }

    It 'scope tag, assignment filter and Settings Catalog policy hidden from their lists are matched by their journal (MissingAndUpdate)' {
        $keys = @('ScopeTag|1', 'AssignmentFilter|f1000001-2b3c-4d5e-8f90-0a1b2c3d4e01', 'SettingsCatalogPolicy|5c000001-7d8e-4f90-a1b2-c3d4e5f6a701')
        $root = New-JmRoot
        $run = Initialize-JmCreated -RunRoot $root -Keys $keys
        @($run.Items | Where-Object { $_.status -eq 'Succeeded' }).Count | Should -Be 3
        $planned = New-JmPlan -RunRoot $root -Keys $keys -Mode MissingAndUpdate
        foreach ($key in $keys) {
            (Get-JmEntry $planned -Key $key).method | Should -Be 'Journal' -Because $key
            (Get-JmItem $planned -Key $key).action | Should -Be 'Update' -Because $key
        }
        $null = Invoke-JmRun -Planned $planned -RunRoot $root
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Path -in @('/deviceManagement/roleScopeTags', '/deviceManagement/assignmentFilters', '/deviceManagement/configurationPolicies') }).Count | Should -Be 0
    }
}

Describe 'Journal match: a creation that failed' {
    BeforeEach { Reset-JmTarget; $script:Root = New-JmRoot }

    It 'HTTP <Status> on the creation proves nothing was created: the next restore creates it, once' -ForEach @(@{ Status = 400 }, @{ Status = 403 }, @{ Status = 409 }) {
        $script:IbrFakeStore.ErrorPatterns['^POST beta /deviceManagement/deviceComplianceScripts$'] = $Status
        $run = Invoke-JmRun -Planned (New-JmPlan -RunRoot $script:Root) -RunRoot $script:Root
        $failed = @(Read-IbrRestoreJournal -RunFolder $run.RunFolder | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Failed' })[0]
        $failed.createResult | Should -Be 'NotCreated'
        [int]$failed.httpStatus | Should -Be $Status
        [int]$failed.refSeq | Should -Be 1
        $script:IbrFakeStore.ErrorPatterns.Clear()
        (Get-JmItem (New-JmPlan -RunRoot $script:Root)).action | Should -Be 'Create'
    }

    It 'HTTP <Status> (or a retried 5xx) leaves the outcome unknown: no new creation until it is reconciled' -ForEach @(@{ Status = 503 }, @{ Status = 500 }, @{ Status = 408 }) {
        $script:IbrFakeStore.ErrorPatterns['^POST beta /deviceManagement/deviceComplianceScripts$'] = $Status
        $run = Invoke-JmRun -Planned (New-JmPlan -RunRoot $script:Root) -RunRoot $script:Root
        $failed = @(Read-IbrRestoreJournal -RunFolder $run.RunFolder | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Failed' })[0]
        $failed.createResult | Should -Be 'Unknown'
        $script:IbrFakeStore.ErrorPatterns.Clear()
        $script:IbrFakeStore.Writes.Clear()
        $planned = New-JmPlan -RunRoot $script:Root
        (Get-JmEntry $planned).status | Should -Be 'Unconfirmed'
        (Get-JmEntry $planned).reason | Should -BeLike '*without proof that nothing was created*'
        (Get-JmItem $planned).action | Should -Be 'Blocked'
        $null = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        Get-JmCreate | Should -Be 0
        $null = Add-IbrCreateReconciliation -RunFolder $run.RunFolder -Seq 1 -Outcome NotCreated -Evidence 'Not in the admin center.' -Confirm:$false
        (Get-JmItem (New-JmPlan -RunRoot $script:Root)).action | Should -Be 'Create'
    }

    It 'the rule: <Name>' -ForEach @(
        @{ Name = '400 alone: not created'; Status = 400; Prior = ''; NotSent = $false; WritesMoved = $false; Expect = $true }
        @{ Name = '429 then 400: not created'; Status = 400; Prior = '429'; NotSent = $false; WritesMoved = $false; Expect = $true }
        @{ Name = '503 then 400: unknown (the 503 may have created it)'; Status = 400; Prior = '503'; NotSent = $false; WritesMoved = $false; Expect = $false }
        @{ Name = 'no HTTP status (network): unknown'; Status = 0; Prior = ''; NotSent = $false; WritesMoved = $false; Expect = $false }
        @{ Name = 'refused before sending: not created'; Status = 0; Prior = ''; NotSent = $true; WritesMoved = $false; Expect = $true }
        @{ Name = 'a write of the creation already answered: unknown'; Status = 400; Prior = ''; NotSent = $false; WritesMoved = $true; Expect = $false }
    ) {
        $exception = [InvalidOperationException]::new('x')
        $exception.Data['StatusCode'] = $Status; $exception.Data['PriorStatus'] = $Prior; $exception.Data['NotSent'] = $NotSent
        $before = (Get-IbrGraphWriteAnswerCount) - $(if ($WritesMoved) { 1 } else { 0 })
        Test-IbrGraphCreateNotDone -ErrorRecord $exception -WritesAnsweredBefore $before | Should -Be $Expect
    }

    It 'a journal written before failures were qualified: a failure without proof stays unknown, a refusal before sending does not' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        Set-JmJournal -RunFolder $run.RunFolder -Change { param($Lines) $first = $Lines[0]; $Lines.Clear(); $Lines.Add($first); $Lines.Add(($first.Replace('"seq":1', '"seq":2').Replace('"status":"Started"', '"status":"Failed","message":"[Restore] POST /beta/deviceManagement/deviceComplianceScripts failed (HTTP 400): Bad request"'))) }
        $script:IbrFakeStore.Collections["beta $script:Collection"].Clear()
        (Get-JmEntry (New-JmPlan -RunRoot $script:Root)).status | Should -Be 'Unconfirmed'
        Set-JmJournal -RunFolder $run.RunFolder -Change { param($Lines) $Lines[1] = $Lines[1].Replace('failed (HTTP 400): Bad request', 'refused: the Graph session is read only (test). Nothing was written.') }
        (Get-JmItem (New-JmPlan -RunRoot $script:Root)).action | Should -Be 'Create'
    }
}

Describe 'Journal match: a new restore and a resume' {
    BeforeEach { Reset-JmTarget; $script:Root = New-JmRoot }

    It 'a new restore uses the existing journal: the object is read by its id, no second POST' {
        $run = Initialize-JmCreated -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        $script:IbrFakeStore.Requests.Clear()
        $planned = New-JmPlan -RunRoot $script:Root -Mode MissingAndUpdate
        $second = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        $second.RunId | Should -Not -Be $run.RunId
        @($script:IbrFakeStore.Requests | Where-Object { $_ -like ('GET beta {0}/{1}*' -f $script:Collection, $id) }).Count | Should -BeGreaterThan 0
        Get-JmCreate | Should -Be 0
        @(Read-IbrRestoreJournal -RunFolder $second.RunFolder | Where-Object operation -eq 'CREATE').Count | Should -Be 0
    }

    It 'a resume after an interruption past the creation reuses the recorded id: no second POST' {
        $planned = New-JmPlan -RunRoot $script:Root
        $run = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        [void]$script:IbrFakeStore.HiddenFromList.Add($id)
        # Interrupted after the CREATE Succeeded entry: the later entries are lost.
        Set-JmJournal -RunFolder $run.RunFolder -Change { param($Lines) $keep = @($Lines | Select-Object -First 2); $Lines.Clear(); $Lines.AddRange([string[]]$keep) }
        $script:IbrFakeStore.Writes.Clear()
        $resumed = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunRoot $script:Root -ResumeRunFolder $run.RunFolder -Confirm:$false
        Get-JmCreate | Should -Be 0
        [string]@($resumed.Items)[0].targetId | Should -Be $id
        @($resumed.Items)[0].status | Should -Be 'Succeeded'
    }

    It 'a resume after an interruption during the creation (outcome unknown, list lagging) creates nothing and stays blocked until reconciled' {
        $planned = New-JmPlan -RunRoot $script:Root
        $run = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        $id = [string]@($run.Items)[0].targetId
        [void]$script:IbrFakeStore.HiddenFromList.Add($id)
        # Interrupted between the POST and its outcome: only CREATE Started is in the journal.
        Set-JmJournal -RunFolder $run.RunFolder -Change { param($Lines) $keep = @($Lines | Select-Object -First 1); $Lines.Clear(); $Lines.AddRange([string[]]$keep) }
        $script:IbrFakeStore.Writes.Clear()
        $resumed = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunRoot $script:Root -ResumeRunFolder $run.RunFolder -Confirm:$false
        Get-JmCreate | Should -Be 0
        @($resumed.Items)[0].status | Should -Be 'Failed'
        @($resumed.Items)[0].error | Should -BeLike '*outcome is unknown*not created again*'
        # A new plan stays blocked too.
        (Get-JmItem (New-JmPlan -RunRoot $script:Root)).action | Should -Be 'Blocked'
        # Checked outside the tool: the object exists. The resume then uses it, still without a POST.
        $null = Add-IbrCreateReconciliation -RunFolder $run.RunFolder -Seq 1 -Outcome Created -TargetId $id -Evidence 'Seen in the admin center.' -Confirm:$false
        $again = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunRoot $script:Root -ResumeRunFolder $run.RunFolder -Confirm:$false
        Get-JmCreate | Should -Be 0
        @($again.Items)[0].status | Should -Be 'Succeeded'
        [string]@($again.Items)[0].targetId | Should -Be $id
        @(Get-JmStored).Count | Should -Be 1
    }

    It 'a resume after a reconciliation NotCreated creates the object once' {
        $planned = New-JmPlan -RunRoot $script:Root
        $run = Invoke-JmRun -Planned $planned -RunRoot $script:Root
        $script:IbrFakeStore.Collections["beta $script:Collection"].Clear()
        Set-JmJournal -RunFolder $run.RunFolder -Change { param($Lines) $keep = @($Lines | Select-Object -First 1); $Lines.Clear(); $Lines.AddRange([string[]]$keep) }
        $null = Add-IbrCreateReconciliation -RunFolder $run.RunFolder -Seq 1 -Outcome NotCreated -Evidence 'Not in the admin center.' -Confirm:$false
        $script:IbrFakeStore.Writes.Clear()
        $resumed = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunRoot $script:Root -ResumeRunFolder $run.RunFolder -Confirm:$false
        Get-JmCreate | Should -Be 1
        @($resumed.Items)[0].status | Should -Be 'Succeeded'
        @(Get-JmStored).Count | Should -Be 1
    }
}
# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAFwOZ+Umd50JEE
# 9na/gw6vsNZrs8rIPqg5dvq3o9Z+e6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIG54IbSQtiywtE0qclrmUQeK+vCV7Oc72yhwzOqK1X83MA0GCSqG
# SIb3DQEBAQUABIIBgFrGwITKpIZAyD7pPRxqfBGWtIVmOxk16SbKaIcCVvkhw21+
# jifeAuLh9OEA8rNUBI/2I+t1LT1jdMJYEmZ4DAvLm3fwt78K6Wt8YbewgY2M2vSo
# KR3AExqHUU7jOvvfXGQBmHZf+XLsgea9c3tI0COsE456QshutCgk+pWsr3bUbyw4
# 92+KuainaaFXnryNOKNL5j8wxUx+4zPFqbfOID7+MShqKk8F/5HWdfcIBSdWi+p0
# aBFjfSPexqJAj6bG44btFI9ZzEjTtrJXMV1oOGZq8gXJiJMFF9bHoOvmgKQRllUw
# UXmAgg3iaswsKakvussEc+1eKR7RFbhPm/SyBQR73eryywGsBLS2eki1wCFYtBxP
# y/HhFlmZT47mXhFSOtfKIRru+kiJZcRiQ7maPpQLwVhO9sI7tFygP6D+ZAybB2f+
# y3rbSufzgSG/lMkVOgUEb5nPDbvs2hmnduNJYuXiXP4UpJtliJhHpWprOhRTg7F4
# +uz69N/0Swz6aUmnNqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTJaMC8GCSqGSIb3DQEJBDEiBCA1k/MIouYlp2Ao8ew++a/7wJpbAywluf05L+2G
# VXvjJzANBgkqhkiG9w0BAQEFAASCAgCfYMgrPy3+Bq8Lr6JoRyeOYYCgOM/eleww
# ibvcwgDtRtXDMA2AjQNpTnR7YNP5NGEVQhhtGJ4/H3H5intoFfRnqQXBA3zZvCfn
# 5W1q2D7zj6m76PordDZ8vODyO7/Wgd7LY3keS0MF1uwD27iR0ud4WKcQ1/3Oa869
# /rwlMxyTgzclk02+//39T3SbUDmbo5l7aWMugljooVjhM4JzFO1U+fHfNkBVaeSM
# 1KEhfydX+EAuKtoF2uSwwYKITiYP7xtRrCVO0594S6VdJeeXXjpxj+7iyf2R1sH2
# ANwqEyBhXH8TWKSieJPd2IbaNOzS2jL/rxIlhOuV9XjId5Y8BGreE1+n5QW2rZ0K
# dsabgo1Hcx4tiz9bb9yZXx/wqRjgZDDKIchXDFTxwSh5je1aoYBy5v5r9JfXOnrk
# 2Ek4tpaxGmF6Xu5nrllttPwcmI9dIzJ79keh4ickbZDogDnjinF6CnsfASvbOngI
# SdLmfcjQqqPIuB+KujeMVsL548X+pRnoEWric/4q126Ed42U1D3PdWqx2yuQwJDM
# u/ivWUU59shJDc30F48kIC92J2CM5Q+rtLCFOmABSzDi84sE/uYNWiP7HibASJiQ
# +8Zp3/gDrnJZFRFhSTb4Q3Pa2QYxDWjWj+Z+ANzezbPy3/Z69UnWwriOlO0WJFV5
# 8hPFOOYTng==
# SIG # End signature block
