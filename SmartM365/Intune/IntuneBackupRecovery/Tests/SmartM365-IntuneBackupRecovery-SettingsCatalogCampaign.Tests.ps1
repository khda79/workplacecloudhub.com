#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline rehearsal of the Settings Catalog validation campaign (VALIDATION-MATRIX section 3):
    synthetic backups S5, S6 and S7 written by the synthetic backup tool, then steps C1 to C8 run
    with the live validation tools (dry run, then -Execute) against the stateful fake tenant.
    No network request is sent.

.DESCRIPTION
    C1 create from S5 (four setting kinds, scope tag, filter, include and exclusion groups mapped
    across tenants by name); C2 update from S6; C3 rollback of the update (ROLLBACK_UPDATE);
    C4 S7 assignments Merge (nothing to write); C5 S7 assignments Replace; C6 rollback of the
    Replace (ROLLBACK_ASSIGN); C7 rollback of the creation; C8 read-only verification.
    The fake tenant holds the IBR-TEST prerequisites with target ids that differ from the
    fictitious source ids of the backups.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    Import-Module (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveValidation.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:LiveRoot = Join-Path $TestDrive 'live'
    $script:RunRoot = Join-Path $TestDrive 'runs'
    $script:Counter = 0
    $script:Policies = '/beta/deviceManagement/configurationPolicies'

    # Synthetic backups written by the tool itself, in a child process (it changes the Graph transport).
    $tool = Join-Path $script:AppRoot 'Tools\SyntheticBackups\SmartM365-IntuneBackupRecovery-New-SyntheticBackup.ps1'
    $script:Backup = @{}
    foreach ($scenario in @('S5', 'S6', 'S7')) {
        $root = Join-Path $TestDrive "synthetic-$scenario"
        $null = & pwsh -NoProfile -File $tool -Scenario $scenario -OutputRoot $root 2>&1
        if ($LASTEXITCODE -ne 0) { throw "Synthetic backup $scenario failed (exit $LASTEXITCODE)." }
        $folder = @(Get-ChildItem -LiteralPath $root -Directory | Get-ChildItem -Directory)[0].FullName
        $script:Backup[$scenario] = Import-IbrRestoreSource -Path $folder -Catalog $script:Catalog
    }

    # Target tenant: the IBR-TEST prerequisites with their own (target) ids.
    $script:Groups = @(
        @{ id = 'c3000011-0000-4000-8000-000000000011'; displayName = 'IBR-TEST - Devices'; mailNickname = 'ibr-test-devices'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() },
        @{ id = 'c3000012-0000-4000-8000-000000000012'; displayName = 'IBR-TEST - Exclusion'; mailNickname = 'ibr-test-exclusion'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }
    )
    Initialize-IbrFakeWritableGraph -Empty -Groups $script:Groups
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    $script:TagId = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/roleScopeTags' -Api beta -Body @{ displayName = 'IBR-TEST - Tag'; description = ''; isBuiltIn = $false }).id
    $script:FilterId = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/assignmentFilters' -Api beta -Body @{ displayName = 'IBR-TEST - Windows'; description = ''; platform = 'windows10AndLater'; rule = '(device.deviceName -startsWith "IBR-TEST")'; roleScopeTags = @('0'); assignmentFilterManagementType = 'devices' }).id
    $script:IbrFakeStore.Writes.Clear()
    $fake = Get-IbrGraphTransport
    $groups = @{}
    foreach ($group in $script:Groups) { $groups['/v1.0/groups/' + $group.id] = $group }
    $script:Transport = {
        param($Method, $Uri, $Body)
        $path = ([Uri]$Uri).AbsolutePath
        if ($Method -eq 'GET' -and $groups.ContainsKey($path)) { return (ConvertTo-Json -InputObject $groups[$path] -Depth 5 -Compress) }
        # Setting definitions are Microsoft data known by every tenant (the live dry run reads them for real).
        if ($Method -eq 'GET' -and $path -like '/beta/deviceManagement/configurationSettings/*') { return ('{"id":"' + $path.Split('/')[-1] + '"}') }
        & $fake $Method $Uri $Body
    }.GetNewClosure()
    Set-IbrGraphTransport -Transport $script:Transport
    $script:Inventory = Join-Path $TestDrive 'prerequisites.json'
    $objects = @($script:Groups | ForEach-Object { [pscustomobject]@{ key = $_.mailNickname; kind = 'Group'; id = $_.id; displayName = $_.displayName } })
    $objects += [pscustomobject]@{ key = 'scopetag-tag'; kind = 'ScopeTag'; id = $script:TagId; displayName = 'IBR-TEST - Tag' }
    $objects += [pscustomobject]@{ key = 'filter-windows'; kind = 'AssignmentFilter'; id = $script:FilterId; displayName = 'IBR-TEST - Windows' }
    Save-IbrJsonFile -Path $script:Inventory -Confirm:$false -InputObject ([pscustomobject]@{ tenantId = $script:TargetTenant; objects = $objects })

    function New-CampaignRun([string]$Name) { $script:Counter++; New-IbrLiveRun -OutputRoot $script:LiveRoot -TenantId $script:TargetTenant -Scenario ('{0}-{1}' -f $Name, $script:Counter) -Confirm:$false }
    function Invoke-CampaignRestore([string]$Scenario, [hashtable]$Arguments) {
        $all = @{ Run = (New-CampaignRun -Name $Scenario); Catalog = $script:Catalog; Source = $script:Backup[$Scenario]; TargetTenantId = $script:TargetTenant; RunRoot = $script:RunRoot; IncludeType = @('SettingsCatalogPolicy'); PrerequisiteInventory = $script:Inventory } + $Arguments
        $output = @(Invoke-IbrLiveRestoreScenario @all -Confirm:$false)
        $output.Count | Should -Be 1
        return $output[0]
    }
    function Invoke-CampaignRollback([string]$RunFolder, [hashtable]$Arguments) {
        $sha = (Get-FileHash -LiteralPath (Join-Path $RunFolder 'journal.jsonl') -Algorithm SHA256).Hash
        $all = @{ Catalog = $script:Catalog; RunFolder = $RunFolder; TargetTenantId = $script:TargetTenant; ExpectedJournalSha256 = $sha; PrerequisiteInventory = $script:Inventory; VerifyDelaySeconds = 0 } + $Arguments
        $dry = Invoke-IbrLiveRollbackScenario -Run (New-CampaignRun -Name 'rollback-dry') @all -Confirm:$false
        $dry.status | Should -Be 'DryRunPassed' -Because (@($dry.problems) -join '; ')
        return Invoke-IbrLiveRollbackScenario -Run (New-CampaignRun -Name 'rollback') @all -Execute -Confirm:$false
    }
    function Get-NewWrite([int]$Before) { @($script:IbrFakeStore.Writes | Select-Object -Skip $Before) }
    function Get-Setting($Id) { @(Get-IbrFakeChild -CollectionPath '/deviceManagement/configurationPolicies' -Id $Id -Suffix 'settings') }
    function Get-Assignment($Id) { @(Get-IbrFakeChild -CollectionPath '/deviceManagement/configurationPolicies' -Id $Id -Suffix 'assignments') }
}

AfterAll {
    Set-IbrGraphTransport -Transport $null
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
    Clear-IbrFakeGraph
}

Describe 'Settings Catalog campaign: synthetic backups S5 to S7' {
    It 'writes three complete backups with IBR-TEST objects and fictitious ids only' {
        foreach ($scenario in @('S5', 'S6', 'S7')) {
            $source = $script:Backup[$scenario]
            @($source.Items.TypeKey | Sort-Object) | Should -Be @('AssignmentFilter', 'ScopeTag', 'SettingsCatalogPolicy')
            @($source.Items | Where-Object { $_.DisplayName -notlike 'IBR-TEST - *' }).Count | Should -Be 0
            @($source.Items | Where-Object { $_.Problems.Count -gt 0 }).Count | Should -Be 0
        }
        $policy = @($script:Backup['S5'].Items | Where-Object TypeKey -eq 'SettingsCatalogPolicy')[0]
        @($policy.Envelope.object.settings.settingInstance.'@odata.type' | ForEach-Object { $_ -replace '^#microsoft\.graph\.deviceManagementConfiguration', '' }) | Should -Be @('ChoiceSettingInstance', 'SimpleSettingInstance', 'SimpleSettingInstance', 'SimpleSettingCollectionInstance')
        @($policy.Envelope.object.settings.settingInstance.simpleSettingValue.'@odata.type' | Where-Object { $_ }) | Should -Be @('#microsoft.graph.deviceManagementConfigurationStringSettingValue', '#microsoft.graph.deviceManagementConfigurationIntegerSettingValue')
        @($policy.Assignments).Count | Should -Be 2
        @(@($script:Backup['S7'].Items | Where-Object TypeKey -eq 'SettingsCatalogPolicy')[0].Assignments).Count | Should -Be 1
    }
}

Describe 'Settings Catalog campaign: steps C1 to C8 (fake tenant)' {
    AfterEach {
        Get-IbrGraphSessionMode | Should -Be 'ReadWrite' -Because 'the guard restores the session mode'
        Get-IbrGraphWritePolicyState | Should -BeNullOrEmpty
    }

    It 'C1 dry run: maps the scope tag, the filter and both groups by name and plans one creation' {
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-CampaignRestore -Scenario S5 -Arguments @{ Mode = 'MissingOnly'; ExpectedAction = @('Create:SettingsCatalogPolicy'); ExpectedWrite = @("POST $($script:Policies)", "POST $($script:Policies)/<new id>/assign") }
        $result.status | Should -Be 'DryRunPassed' -Because (@($result.problems) -join '; ')
        $script:IbrFakeStore.Writes.Count | Should -Be $before
        $mapping = Get-Content -LiteralPath (Join-Path $result.folder 'mapping-dryrun.json') -Raw | ConvertFrom-Json
        $text = ConvertTo-Json -InputObject $mapping -Depth 20 -Compress
        $text | Should -Match ([regex]::Escape($script:TagId))
        $text | Should -Match ([regex]::Escape($script:FilterId))
        $text | Should -Match 'c3000011-0000-4000-8000-000000000011'
        $text | Should -Match 'c3000012-0000-4000-8000-000000000012'
        $result.prerequisites.before.status | Should -Be @('Present', 'Present', 'Present', 'Present')
    }

    It 'C1 create: four setting kinds, mapped scope tag, filter and groups, validation Verified, idempotent' {
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-CampaignRestore -Scenario S5 -Arguments @{ Mode = 'MissingOnly'; ExpectedAction = @('Create:SettingsCatalogPolicy'); ExpectedWrite = @("POST $($script:Policies)", "POST $($script:Policies)/<new id>/assign"); Execute = $true }
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        $writes = Get-NewWrite $before
        @($writes | ForEach-Object Method) | Should -Be @('POST', 'POST')
        $create = $writes[0].Body
        @($create.roleScopeTagIds) | Should -Be @('0', $script:TagId)
        @($create.settings).Count | Should -Be 4
        $assign = ConvertTo-Json -InputObject $writes[1].Body -Depth 20 -Compress
        $assign | Should -Match 'c3000011-0000-4000-8000-000000000011'
        $assign | Should -Match 'c3000012-0000-4000-8000-000000000012'
        $assign | Should -Match ([regex]::Escape($script:FilterId))
        $assign | Should -Match '"deviceAndAppManagementAssignmentFilterType":"include"'
        (ConvertTo-Json -InputObject @($writes.Body) -Depth 30 -Compress) | Should -Not -Match 'a1b2c3d4-0005' -Because 'no source id is sent to the target'
        @($result.write.items | Where-Object action -eq 'Create')[0].validation | Should -Be 'Verified'
        $result.write.bodyCheck.sourceIdsForbidden | Should -Be 5 -Because 'policy, scope tag 901, filter and both groups have other ids in the target; the default scope tag 0 is kept'
        $result.write.bodyCheck.writesChecked | Should -Be 2
        $result.idempotence.result | Should -Be 'NoChange'
        @($result.prerequisites.after).Count | Should -Be 4
        $script:C1 = $result
        $script:PolicyId = [string]@($result.write.items | Where-Object action -eq 'Create')[0].targetId
        @(Get-Assignment $script:PolicyId).Count | Should -Be 2
    }

    It 'C2 update: changes the string, the integer and the collection with one PUT, then nothing more' {
        $put = "PUT $($script:Policies)/$($script:PolicyId)"
        $dry = Invoke-CampaignRestore -Scenario S6 -Arguments @{ Mode = 'MissingAndUpdate'; ExpectedAction = @('Update:SettingsCatalogPolicy'); ExpectedWrite = @($put) }
        $dry.status | Should -Be 'DryRunPassed' -Because (@($dry.problems) -join '; ')
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-CampaignRestore -Scenario S6 -Arguments @{ Mode = 'MissingAndUpdate'; ExpectedAction = @('Update:SettingsCatalogPolicy'); ExpectedWrite = @($put); Execute = $true }
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        @(Get-NewWrite $before | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) | Should -Be @("PUT /deviceManagement/configurationPolicies/$($script:PolicyId)")
        $result.idempotence.result | Should -Be 'NoChange'
        $values = ConvertTo-Json -InputObject (Get-Setting $script:PolicyId) -Depth 20 -Compress
        $values | Should -Match 'IBR-TEST notice \(changed\)'
        $values | Should -Match 'FictitiousAppTwo'
        $script:C2 = $result
    }

    It 'C3 rollback of the update (ROLLBACK_UPDATE): S5 values back, checked by a new read' {
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-CampaignRollback -RunFolder $script:C2.write.runFolder -Arguments @{ ExpectedOperation = @('UPDATE:SettingsCatalogPolicy'); ExpectedWrite = @("PUT $($script:Policies)/$($script:PolicyId)") }
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        @(Get-NewWrite $before | ForEach-Object Method) | Should -Be @('PUT')
        $result.rollback.bodyCheck.sourceIdsForbidden | Should -Be 5 -Because 'the run mapping names five source ids with other target ids'
        $result.rollback.bodyCheck.writesChecked | Should -Be 1
        $result.rollback.items[0].status | Should -Be 'RolledBack'
        $result.journalStates.rollback | Should -Be @('Succeeded')
        $result.journalStates.verification | Should -Be @('Verified')
        $result.liveCheck.live | Should -Be @('Verified')
        $values = ConvertTo-Json -InputObject (Get-Setting $script:PolicyId) -Depth 20 -Compress
        $values | Should -Not -Match 'changed\)|FictitiousAppTwo'
        $check = Invoke-CampaignRestore -Scenario S5 -Arguments @{ Mode = 'MissingAndUpdate'; ExpectedAction = @('Update:SettingsCatalogPolicy'); ExpectedWrite = @() }
        $check.status | Should -Be 'DryRunPassed' -Because 'the policy equals S5 again: nothing to write'
    }

    It 'C4 assignments Merge from S7: the backup assignment is already there, nothing to write' {
        $result = Invoke-CampaignRestore -Scenario S7 -Arguments @{ Mode = 'AssignmentsOnly'; AssignmentMode = 'Merge'; ExpectedAction = @('Assign:SettingsCatalogPolicy'); ExpectedWrite = @() }
        $result.status | Should -Be 'DryRunPassed' -Because (@($result.problems) -join '; ')
        @($result.dryRun.preview.status) | Should -Be @('NoChange')
    }

    It 'C5 assignments Replace from S7: removes the exclusion only, then nothing more' {
        $assign = "POST $($script:Policies)/$($script:PolicyId)/assign"
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-CampaignRestore -Scenario S7 -Arguments @{ Mode = 'AssignmentsOnly'; AssignmentMode = 'Replace'; ExpectedAction = @('Assign:SettingsCatalogPolicy'); ExpectedWrite = @($assign); Execute = $true }
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        $writes = Get-NewWrite $before
        @($writes | ForEach-Object Method) | Should -Be @('POST')
        @($writes[0].Body.assignments).Count | Should -Be 1
        @($result.dryRun.preview.assignmentsRemoved).Count | Should -Be 1
        $result.idempotence.result | Should -Be 'NoChange'
        $left = @(Get-Assignment $script:PolicyId)
        $left.Count | Should -Be 1
        $left[0].target.groupId | Should -Be 'c3000011-0000-4000-8000-000000000011'
        $left[0].target.deviceAndAppManagementAssignmentFilterId | Should -Be $script:FilterId
        $script:C5 = $result
    }

    It 'C6 rollback of the Replace (ROLLBACK_ASSIGN): both assignments back, checked by a new read' {
        $result = Invoke-CampaignRollback -RunFolder $script:C5.write.runFolder -Arguments @{ ExpectedOperation = @('ASSIGN:SettingsCatalogPolicy'); ExpectedWrite = @("POST $($script:Policies)/$($script:PolicyId)/assign") }
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        $result.liveCheck.live | Should -Be @('Verified')
        @(Get-Assignment $script:PolicyId).Count | Should -Be 2
    }

    It 'C7 rollback of the creation: one DELETE, absence checked by a new read' {
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-CampaignRollback -RunFolder $script:C1.write.runFolder -Arguments @{ ExpectedOperation = @('CREATE:SettingsCatalogPolicy'); ExpectedWrite = @("DELETE $($script:Policies)/$($script:PolicyId)") }
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        @(Get-NewWrite $before | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) | Should -Be @("DELETE /deviceManagement/configurationPolicies/$($script:PolicyId)")
        $result.liveCheck.live | Should -Be @('Verified')
        @($result.liveCheck.details) | Should -BeLike 'GET HTTP 404*'
    }

    It 'C8 read-only verification: policy absent, prerequisites unchanged since C1, nothing written' {
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-IbrLiveVerifyScenario -Run (New-CampaignRun -Name 'verify') -Catalog $script:Catalog -RunFolder $script:C1.write.runFolder -TargetTenantId $script:TargetTenant -PrerequisiteInventory $script:Inventory -PrerequisiteBaseline (Join-Path $script:C1.folder 'summary.json') -Confirm:$false
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        $result.requests.other | Should -Be 0
        $script:IbrFakeStore.Writes.Count | Should -Be $before
        @($script:IbrFakeStore.Writes | Where-Object { $_.Path -notlike '/deviceManagement/configurationPolicies*' }).Count | Should -Be 0 -Because 'the campaign never writes the prerequisites (scope tag, filter, groups)'
    }
}

Describe 'Settings Catalog campaign: rollback of a created object and its assignments (C7 rules)' {
    BeforeAll {
        function New-CoveredRun {
            $result = Invoke-CampaignRestore -Scenario S5 -Arguments @{ Mode = 'MissingOnly'; ExpectedAction = @('Create:SettingsCatalogPolicy'); ExpectedWrite = @("POST $($script:Policies)", "POST $($script:Policies)/<new id>/assign"); Execute = $true }
            $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
            $journal = @(Read-IbrRestoreJournal -RunFolder $result.write.runFolder)
            $create = @($journal | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Succeeded' })[0]
            $assign = @($journal | Where-Object { $_.operation -eq 'ASSIGN' -and $_.status -eq 'Succeeded' })[0]
            return [pscustomobject]@{ Folder = $result.write.runFolder; CreateSeq = [int]$create.seq; AssignSeq = [int]$assign.seq; TargetId = [string]$create.targetId }
        }
        function Get-WriteText([int]$Before) { @(Get-NewWrite $Before | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) }
        function Get-Item2($Items, [string]$Operation) { @($Items | Where-Object operation -eq $Operation)[0] }
    }

    It 'full rollback of CREATE + ASSIGN: one DELETE, the assignment NotNeeded, status Completed' {
        $run = New-CoveredRun
        $preview = @(Get-IbrRollbackPreview -RunFolder $run.Folder -Catalog $script:Catalog)
        (Get-Item2 $preview 'ASSIGN').status | Should -Be 'NotNeeded'
        @($preview | ForEach-Object { @($_.writes) }) | Should -Be @("DELETE $($script:Policies)/$($run.TargetId)")
        $before = $script:IbrFakeStore.Writes.Count
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.Folder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        Get-WriteText $before | Should -Be @("DELETE /deviceManagement/configurationPolicies/$($run.TargetId)") -Because 'no POST /assign: the DELETE covers the assignments'
        (Get-Item2 $rollback.Items 'CREATE').status | Should -Be 'RolledBack'
        (Get-Item2 $rollback.Items 'CREATE').verification | Should -Be 'Verified'
        (Get-Item2 $rollback.Items 'ASSIGN').status | Should -Be 'NotNeeded'
        $rollback.Status | Should -Be 'Completed'
    }

    It 'selective rollback of the CREATE only: the covered assignment is NotNeeded, not NotSelected, status Completed' {
        $run = New-CoveredRun
        $preview = @(Get-IbrRollbackPreview -RunFolder $run.Folder -Catalog $script:Catalog -Seq @($run.CreateSeq))
        (Get-Item2 $preview 'ASSIGN').status | Should -Be 'NotNeeded'
        (Get-Item2 $preview 'ASSIGN').message | Should -BeLike ('*seq {0}*' -f $run.CreateSeq)
        @($preview | ForEach-Object { @($_.writes) }) | Should -Be @("DELETE $($script:Policies)/$($run.TargetId)")
        $before = $script:IbrFakeStore.Writes.Count
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.Folder -Catalog $script:Catalog -Seq @($run.CreateSeq) -VerifyDelaySeconds 0 -Confirm:$false
        Get-WriteText $before | Should -Be @("DELETE /deviceManagement/configurationPolicies/$($run.TargetId)")
        (Get-Item2 $rollback.Items 'ASSIGN').status | Should -Be 'NotNeeded'
        @($rollback.Items | Where-Object status -eq 'NotSelected').Count | Should -Be 0
        $rollback.Status | Should -Be 'Completed'
    }

    It 'selective rollback of the assignment only: the snapshot assignments are put back with one POST /assign, the CREATE stays NotSelected' {
        $run = New-CoveredRun
        $preview = @(Get-IbrRollbackPreview -RunFolder $run.Folder -Catalog $script:Catalog -Seq @($run.AssignSeq))
        (Get-Item2 $preview 'ASSIGN').status | Should -Be 'WillWrite'
        (Get-Item2 $preview 'CREATE').status | Should -Be 'NotSelected'
        @($preview | ForEach-Object { @($_.writes) }) | Should -Be @("POST $($script:Policies)/$($run.TargetId)/assign")
        $before = $script:IbrFakeStore.Writes.Count
        $rollback = Invoke-IbrRestoreRollback -RunFolder $run.Folder -Catalog $script:Catalog -Seq @($run.AssignSeq) -VerifyDelaySeconds 0 -Confirm:$false
        Get-WriteText $before | Should -Be @("POST /deviceManagement/configurationPolicies/$($run.TargetId)/assign")
        (Get-Item2 $rollback.Items 'ASSIGN').status | Should -Be 'RolledBack'
        (Get-Item2 $rollback.Items 'ASSIGN').verification | Should -Be 'Verified'
        (Get-Item2 $rollback.Items 'CREATE').status | Should -Be 'NotSelected' -Because 'an operation really left out of the rollback stays NotSelected'
        $rollback.Status | Should -Be 'CompletedWithWarnings' -Because 'the CREATE was left out on purpose'
        @(Get-Assignment $run.TargetId).Count | Should -Be 0 -Because 'the snapshot was taken before the ASSIGN: the created object had no assignment'
        @(Read-IbrRestoreJournal -RunFolder $run.Folder | Where-Object { $_.operation -eq 'ROLLBACK_ASSIGN' -and $_.status -eq 'Succeeded' }).Count | Should -Be 1
        # The CREATE can still be rolled back afterwards: one DELETE, the rolled back ASSIGN is AlreadyRolledBack.
        $before = $script:IbrFakeStore.Writes.Count
        $cleanup = Invoke-IbrRestoreRollback -RunFolder $run.Folder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        Get-WriteText $before | Should -Be @("DELETE /deviceManagement/configurationPolicies/$($run.TargetId)")
        (Get-Item2 $cleanup.Items 'ASSIGN').status | Should -Be 'AlreadyRolledBack'
        $cleanup.Status | Should -Be 'Completed'
    }

    It 'never NotNeeded without an undo: every NotNeeded item has its object deleted in the same rollback or before' {
        foreach ($selection in @('all', 'create', 'assign')) {
            $run = New-CoveredRun
            $seq = [int[]]@(switch ($selection) { 'all' { @() } 'create' { @($run.CreateSeq) } 'assign' { @($run.AssignSeq) } })
            $rollback = Invoke-IbrRestoreRollback -RunFolder $run.Folder -Catalog $script:Catalog -Seq $seq -VerifyDelaySeconds 0 -Confirm:$false
            foreach ($item in @($rollback.Items | Where-Object status -eq 'NotNeeded')) {
                (Get-Item2 $rollback.Items 'CREATE').status | Should -Be 'RolledBack' -Because "selection ${selection}: NotNeeded on seq $($item.seq) needs the deletion"
            }
            if ($selection -eq 'assign') { [void](Invoke-IbrRestoreRollback -RunFolder $run.Folder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false) }
            $script:IbrFakeStore.Objects.Keys | Where-Object { $_ -like "*$($run.TargetId)*" } | Should -BeNullOrEmpty -Because "selection ${selection}: the fake tenant is clean"
        }
    }

    It 'a selected UPDATE of a created object without its CREATE is put back from its snapshot, not NotNeeded' {
        $created = Invoke-CampaignRestore -Scenario S5 -Arguments @{ Mode = 'MissingOnly'; ExpectedAction = @('Create:SettingsCatalogPolicy'); ExpectedWrite = @("POST $($script:Policies)", "POST $($script:Policies)/<new id>/assign"); Execute = $true }
        $created.status | Should -Be 'Passed' -Because (@($created.problems) -join '; ')
        $journal = @(Read-IbrRestoreJournal -RunFolder $created.write.runFolder)
        $create = @($journal | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Succeeded' })[0]
        # Simulate a later UPDATE of the same object in the same run: a journal record with a snapshot of the object as created.
        $snapshotName = 'snapshot/{0:D4}-SettingsCatalogPolicy-{1}.json' -f (1 + [int]$journal[-1].seq), $create.targetId
        $state = Get-IbrTargetObjectState -Type (@($script:Catalog.types | Where-Object key -eq 'SettingsCatalogPolicy')[0]) -EndpointPath ([string]$create.endpoint) -TargetId ([string]$create.targetId)
        [IO.File]::WriteAllText((Join-Path $created.write.runFolder $snapshotName), (ConvertTo-Json -InputObject ([pscustomobject]@{ typeKey = [string]$create.typeKey; targetId = [string]$create.targetId; endpoint = [string]$create.endpoint; object = $state.Body; assignments = @($state.Assignments) }) -Depth 30))
        $writer = & (Get-Module SmartM365.IntuneBackupRecovery.Restore) { param($f) New-IbrJournalWriter -RunFolder $f -RunId (Split-Path $f -Leaf) } $created.write.runFolder
        $common = @{ itemKey = [string]$create.itemKey; typeKey = [string]$create.typeKey; sourceId = [string]$create.sourceId; displayName = [string]$create.displayName; endpoint = [string]$create.endpoint; targetId = [string]$create.targetId; snapshotFile = $snapshotName }
        $started = & (Get-Module SmartM365.IntuneBackupRecovery.Restore) { param($w, $d) Add-IbrJournalEntry -Writer $w -Data $d } $writer ($common + @{ operation = 'UPDATE'; status = 'Started' })
        [void](& (Get-Module SmartM365.IntuneBackupRecovery.Restore) { param($w, $d) Add-IbrJournalEntry -Writer $w -Data $d } $writer ($common + @{ operation = 'UPDATE'; status = 'Succeeded'; refSeq = $started }))
        $updateSeq = @(Read-IbrRestoreJournal -RunFolder $created.write.runFolder | Where-Object { $_.operation -eq 'UPDATE' -and $_.status -eq 'Succeeded' })[0].seq
        [void]$started
        $before = $script:IbrFakeStore.Writes.Count
        $rollback = Invoke-IbrRestoreRollback -RunFolder $created.write.runFolder -Catalog $script:Catalog -Seq @([int]$updateSeq) -VerifyDelaySeconds 0 -Confirm:$false
        (Get-Item2 $rollback.Items 'UPDATE').status | Should -Be 'RolledBack'
        (Get-Item2 $rollback.Items 'UPDATE').verification | Should -Be 'Verified'
        @(Get-NewWrite $before | ForEach-Object { $_.Method }) | Should -Be @('PUT')
        [void](Invoke-IbrRestoreRollback -RunFolder $created.write.runFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false)
    }
    It 'a covered assignment follows a deletion that failed: Failed, never NotNeeded' {
        $run = New-CoveredRun
        $inner = $script:Transport
        $newError = ${function:New-IbrFakeHttpException}
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if ($Method -eq 'DELETE') { throw (& $newError -StatusCode 403 -Message 'Forbidden') }
            & $inner $Method $Uri $Body
        }.GetNewClosure()
        try { $rollback = Invoke-IbrRestoreRollback -RunFolder $run.Folder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false }
        finally { Set-IbrGraphTransport -Transport $script:Transport }
        (Get-Item2 $rollback.Items 'CREATE').status | Should -Be 'Failed'
        (Get-Item2 $rollback.Items 'ASSIGN').status | Should -Be 'Failed'
        (Get-Item2 $rollback.Items 'ASSIGN').message | Should -BeLike '*deletion of the object*Failed*'
        $rollback.Status | Should -Be 'CompletedWithErrors'
        $cleanup = Invoke-IbrRestoreRollback -RunFolder $run.Folder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        $cleanup.Status | Should -Be 'Completed'
    }

    It 'replays C7 on the fake tenant: live rollback of the creation, one DELETE, HTTP 400 ResourceNotFound read as absent, engine Completed' {
        $run = New-CoveredRun
        $inner = $script:Transport
        $newError = ${function:New-IbrFakeHttpException}
        $deleted = [ref]$false
        $target = $run.TargetId
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if ($Method -eq 'DELETE') { $deleted.Value = $true; return (& $inner $Method $Uri $Body) }
            if ($deleted.Value -and $Method -eq 'GET' -and ([Uri]$Uri).AbsolutePath -like "*/configurationPolicies/$target*") { throw (& $newError -StatusCode 400 -Message '{"error":{"code":"ResourceNotFound","message":"An error has occurred"}}') }
            & $inner $Method $Uri $Body
        }.GetNewClosure()
        $before = $script:IbrFakeStore.Writes.Count
        try { $result = Invoke-CampaignRollback -RunFolder $run.Folder -Arguments @{ ExpectedOperation = @('CREATE:SettingsCatalogPolicy'); ExpectedWrite = @("DELETE $($script:Policies)/$target") } }
        finally { Set-IbrGraphTransport -Transport $script:Transport }
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        $result.rollback.status | Should -Be 'Completed' -Because 'no unjustified warning: the assignment is covered by the DELETE'
        @($result.rollback.items | ForEach-Object { '{0}:{1}' -f $_.operation, $_.status }) | Should -Be @('ASSIGN:NotNeeded', 'CREATE:RolledBack')
        Get-WriteText $before | Should -Be @("DELETE /deviceManagement/configurationPolicies/$target")
        $result.journalStates.verification | Should -Be @('Verified')
        @($result.liveCheck.details) | Should -BeLike 'GET HTTP 400 ResourceNotFound*'
    }
}
Describe 'Rollback selection model and GUI rules (offline, journal only)' {
    BeforeAll {
        # Synthetic journal: A created by the run then assigned; B (existing object) updated then assigned twice; C a relationship.
        function New-SelectionRun([string[]]$Extra = @()) {
            $folder = Join-Path $TestDrive ('sel-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
            [void](New-Item -ItemType Directory -Path $folder)
            $lines = @(
                '{"seq":1,"operation":"CREATE","status":"Started","typeKey":"SettingsCatalogPolicy","targetId":"","displayName":"IBR-TEST - A"}'
                '{"seq":2,"operation":"CREATE","status":"Succeeded","typeKey":"SettingsCatalogPolicy","targetId":"obj-a","displayName":"IBR-TEST - A","refSeq":1}'
                '{"seq":3,"operation":"ASSIGN","status":"Succeeded","typeKey":"SettingsCatalogPolicy","targetId":"obj-a","displayName":"IBR-TEST - A"}'
                '{"seq":4,"operation":"UPDATE","status":"Succeeded","typeKey":"SettingsCatalogPolicy","targetId":"obj-b","displayName":"IBR-TEST - B"}'
                '{"seq":5,"operation":"ASSIGN","status":"Succeeded","typeKey":"SettingsCatalogPolicy","targetId":"obj-b","displayName":"IBR-TEST - B"}'
                '{"seq":6,"operation":"ASSIGN","status":"Succeeded","typeKey":"SettingsCatalogPolicy","targetId":"obj-b","displayName":"IBR-TEST - B"}'
                '{"seq":7,"operation":"RELATIONSHIP","status":"Succeeded","typeKey":"MobileApp","targetId":"obj-c","displayName":"IBR-TEST - C"}'
            ) + $Extra
            [IO.File]::WriteAllLines((Join-Path $folder 'journal.jsonl'), [string[]]$lines)
            return $folder
        }
        function Get-Row($Model, [int]$Seq) { @($Model | Where-Object { [int]$_.seq -eq $Seq })[0] }
    }

    It 'lists every operation newest first with its dependencies' {
        $model = @(Get-IbrRollbackSelectionModel -RunFolder (New-SelectionRun))
        @($model.seq) | Should -Be @(7, 6, 5, 4, 3, 2)
        (Get-Row $model 3).coveredBySeq | Should -Be 2
        @((Get-Row $model 2).covers) | Should -Be @(3)
        @((Get-Row $model 5).requiresSeq) | Should -Be @(6)
        @((Get-Row $model 6).requiresSeq).Count | Should -Be 0
        (Get-Row $model 4).coveredBySeq | Should -Be 0 -Because 'B was not created by the run'
        $app = @(Get-IbrRollbackSelectionModel -RunFolder (New-SelectionRun -Extra @(
                    '{"seq":8,"operation":"CREATE","status":"Succeeded","typeKey":"MobileApp","targetId":"obj-d","displayName":"IBR-TEST - D"}'
                    '{"seq":9,"operation":"RELATIONSHIP","status":"Succeeded","typeKey":"MobileApp","targetId":"obj-d","displayName":"IBR-TEST - D"}')))
        @((Get-Row $app 8).covers) | Should -Be @(9) -Because 'the deletion of the app covers its relationships'
        (Get-Row $model 7).selectable | Should -BeFalse
        (Get-Row $model 7).state | Should -Be 'Manual check'
        @($model | Where-Object { $_.operation -ne 'RELATIONSHIP' } | Where-Object { -not $_.selectable }).Count | Should -Be 0
    }

    It 'accepts CREATE, UPDATE and ASSIGN alone (selective rollback of each kind)' {
        $model = @(Get-IbrRollbackSelectionModel -RunFolder (New-SelectionRun))
        foreach ($seq in @(2, 3, 4, 6)) {
            $check = Test-IbrRollbackSelection -Model $model -Seq @($seq)
            $check.Valid | Should -BeTrue -Because ("#$seq alone: " + ($check.Problems -join ' '))
            @($check.Seq) | Should -Be @($seq)
        }
    }

    It 'drops a change undone by a selected CREATE, with a note' {
        $model = @(Get-IbrRollbackSelectionModel -RunFolder (New-SelectionRun))
        $check = Test-IbrRollbackSelection -Model $model -Seq @(2, 3)
        $check.Valid | Should -BeTrue
        @($check.Seq) | Should -Be @(2)
        $check.Notes | Should -BeLike '*#3*undone by the deletion of #2*'
    }

    It 'refuses incoherent selections: empty, an older ASSIGN without the newer one, a relationship, an unknown operation' {
        $model = @(Get-IbrRollbackSelectionModel -RunFolder (New-SelectionRun))
        (Test-IbrRollbackSelection -Model $model -Seq @()).Valid | Should -BeFalse
        $older = Test-IbrRollbackSelection -Model $model -Seq @(5)
        $older.Valid | Should -BeFalse
        $older.Problems | Should -BeLike '*#5*newer ASSIGN*#6*'
        (Test-IbrRollbackSelection -Model $model -Seq @(5, 6)).Valid | Should -BeTrue
        (Test-IbrRollbackSelection -Model $model -Seq @(7)).Valid | Should -BeFalse
        (Test-IbrRollbackSelection -Model $model -Seq @(42)).Problems | Should -BeLike '*#42 is not an operation of this run*'
    }

    It 'marks operations already rolled back, and changes of an object already deleted, as not selectable' {
        $folder = New-SelectionRun -Extra @(
            '{"seq":8,"operation":"ROLLBACK_CREATE","status":"Started","typeKey":"SettingsCatalogPolicy","targetId":"obj-a","refSeq":2}'
            '{"seq":9,"operation":"ROLLBACK_CREATE","status":"Succeeded","typeKey":"SettingsCatalogPolicy","targetId":"obj-a","refSeq":2}'
            '{"seq":10,"operation":"ROLLBACK_ASSIGN","status":"Succeeded","typeKey":"SettingsCatalogPolicy","targetId":"obj-b","refSeq":6}')
        $model = @(Get-IbrRollbackSelectionModel -RunFolder $folder)
        (Get-Row $model 2).state | Should -Be 'Already rolled back'
        (Get-Row $model 3).state | Should -Be 'Object deleted by the rollback of #2'
        (Get-Row $model 3).selectable | Should -BeFalse
        @((Get-Row $model 5).requiresSeq).Count | Should -Be 0 -Because 'the newer ASSIGN #6 is already rolled back'
        (Test-IbrRollbackSelection -Model $model -Seq @(5)).Valid | Should -BeTrue
        (Test-IbrRollbackSelection -Model $model -Seq @(3)).Valid | Should -BeFalse
    }

    It 'the engine and its dry run refuse an incoherent selection before any request' {
        $folder = New-SelectionRun
        { Invoke-IbrRestoreRollback -RunFolder $folder -Catalog $script:Catalog -Seq @(5) -Confirm:$false } | Should -Throw '*Rollback selection refused*#5*'
        { Get-IbrRollbackPreview -RunFolder $folder -Catalog $script:Catalog -Seq @(7) } | Should -Throw '*Rollback selection refused*'
    }

    It 'the GUI runs a dry run before the rollback and limits the writes to it' {
        $gui = Get-Content -Raw -LiteralPath (Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1')
        $gui | Should -Match 'x:Name="PreviewRollbackButton"'
        $gui | Should -Match 'x:Name="RollbackSelectionText"'
        $gui | Should -Match '<Setter Property="IsEnabled" Value="\{Binding Selectable\}"/>'
        foreach ($column in @('Dependencies', 'Dry run', 'Graph writes', 'Result', 'Verification')) { $gui | Should -Match ('Header="{0}"' -f $column) }
        $gui | Should -Match 'RollbackButton\.IsEnabled = \$writes -and \$null -ne \$u\.RunsGrid\.SelectedItem -and \(Test-IbrGuiRollbackPreviewCurrent\)'
        $rollback = $gui.Substring($gui.IndexOf('function Invoke-IbrGuiRollback {'))
        $rollback = $rollback.Substring(0, $rollback.IndexOf('function Set-IbrGuiRollbackResult'))
        $rollback.IndexOf('Test-IbrGuiRollbackPreviewCurrent') | Should -BeLessThan $rollback.IndexOf('Invoke-IbrRestoreRollback')
        $rollback.IndexOf('Set-IbrGraphWritePolicy -AllowedPattern $Patterns') | Should -BeLessThan $rollback.IndexOf('Invoke-IbrRestoreRollback')
        $rollback | Should -Match 'finally \{ Set-IbrGraphWritePolicy -AllowedPattern \$null'
        $gui | Should -Match 'Get-IbrRollbackSelectionModel'
        $gui | Should -Match 'Test-IbrRollbackSelection'
        $gui | Should -Not -Match 'Get-IbrRollbackCandidate'
    }
}
Describe 'Settings Catalog campaign: setting definition compatibility (offline)' {
    BeforeAll {
        $script:S5Policy = @($script:Backup['S5'].Items | Where-Object TypeKey -eq 'SettingsCatalogPolicy')[0]
        $script:S5Plan = [pscustomobject]@{ items = @([pscustomobject]@{ action = 'Create'; key = $script:S5Policy.Key; displayName = $script:S5Policy.DisplayName; typeKey = 'SettingsCatalogPolicy' }) }
        $prefix = '#microsoft.graph.deviceManagementConfiguration'
        $script:NewDefinitions = {
            param([hashtable]$Change = @{})
            $definitions = @{
                device_vendor_msft_policy_config_experience_allowcortana = @{ '@odata.type' = $prefix + 'ChoiceSettingDefinition'; options = @(@{ itemId = 'device_vendor_msft_policy_config_experience_allowcortana_0' }, @{ itemId = 'device_vendor_msft_policy_config_experience_allowcortana_1' }) }
                device_vendor_msft_policy_config_localpoliciessecurityoptions_interactivelogon_messagetitleforusersattemptingtologon = @{ '@odata.type' = $prefix + 'SimpleSettingDefinition'; valueDefinition = @{ '@odata.type' = $prefix + 'StringSettingValueDefinition'; maximumLength = 1024 } }
                device_vendor_msft_policy_config_defender_avgcpuloadfactor = @{ '@odata.type' = $prefix + 'SimpleSettingDefinition'; valueDefinition = @{ '@odata.type' = $prefix + 'IntegerSettingValueDefinition'; minimumValue = 0; maximumValue = 100 } }
                device_vendor_msft_policy_config_privacy_letappsaccesscamera_forcedenytheseapps = @{ '@odata.type' = $prefix + 'SimpleSettingCollectionDefinition'; valueDefinition = @{ '@odata.type' = $prefix + 'StringSettingValueDefinition' } }
            }
            foreach ($key in $Change.Keys) { $definitions[$key] = $Change[$key] }
            return $definitions
        }.GetNewClosure()
        function Invoke-DefinitionCheck([hashtable]$Definitions) {
            $requests = [Collections.Generic.List[string]]::new()
            Set-IbrGraphTransport -Transport {
                param($Method, $Uri, $Body)
                $requests.Add(('{0} {1}' -f $Method, ([Uri]$Uri).AbsolutePath))
                $id = ([Uri]$Uri).AbsolutePath.Split('/')[-1]
                $definition = @{ id = $id } + $Definitions[$id]
                return (ConvertTo-Json -InputObject $definition -Depth 10 -Compress)
            }.GetNewClosure()
            try { $checks = @(Test-IbrSettingDefinitionAvailability -Plan $script:S5Plan -Source $script:Backup['S5']) }
            finally { Set-IbrGraphTransport -Transport $script:Transport }
            @($requests | Where-Object { $_ -notlike 'GET /beta/deviceManagement/configurationSettings/*' }).Count | Should -Be 0
            return $checks
        }
    }

    It 'recognizes the four S5 settings when kind, option, value type and range match their definitions' {
        $checks = Invoke-DefinitionCheck (& $script:NewDefinitions)
        $checks.Count | Should -Be 4
        @($checks.status | Select-Object -Unique) | Should -Be @('Recognized')
        @($checks.instanceType) | Should -Be @('ChoiceSettingInstance', 'SimpleSettingInstance', 'SimpleSettingInstance', 'SimpleSettingCollectionInstance')
        @($checks.definitionType) | Should -Be @('ChoiceSettingDefinition', 'SimpleSettingDefinition', 'SimpleSettingDefinition', 'SimpleSettingCollectionDefinition')
    }

    It 'reports Incompatible for an unknown option, a wrong kind, a wrong value type (simple and collection) and a value out of range' {
        $prefix = '#microsoft.graph.deviceManagementConfiguration'
        $cases = @(
            @{ id = 'device_vendor_msft_policy_config_experience_allowcortana'; definition = @{ '@odata.type' = $prefix + 'ChoiceSettingDefinition'; options = @(@{ itemId = 'device_vendor_msft_policy_config_experience_allowcortana_1' }) }; reason = '*option*allowcortana_0*' },
            @{ id = 'device_vendor_msft_policy_config_localpoliciessecurityoptions_interactivelogon_messagetitleforusersattemptingtologon'; definition = @{ '@odata.type' = $prefix + 'ChoiceSettingDefinition'; options = @() }; reason = '*SimpleSettingInstance does not match*ChoiceSettingDefinition*' },
            @{ id = 'device_vendor_msft_policy_config_defender_avgcpuloadfactor'; definition = @{ '@odata.type' = $prefix + 'SimpleSettingDefinition'; valueDefinition = @{ '@odata.type' = $prefix + 'StringSettingValueDefinition' } }; reason = '*IntegerSettingValue does not match*' },
            @{ id = 'device_vendor_msft_policy_config_defender_avgcpuloadfactor'; definition = @{ '@odata.type' = $prefix + 'SimpleSettingDefinition'; valueDefinition = @{ '@odata.type' = $prefix + 'IntegerSettingValueDefinition'; minimumValue = 5; maximumValue = 40 } }; reason = '*50 is outside 5..40*' },
            @{ id = 'device_vendor_msft_policy_config_privacy_letappsaccesscamera_forcedenytheseapps'; definition = @{ '@odata.type' = $prefix + 'SimpleSettingCollectionDefinition'; valueDefinition = @{ '@odata.type' = $prefix + 'IntegerSettingValueDefinition' } }; reason = '*StringSettingValue does not match*' }
        )
        foreach ($case in $cases) {
            $checks = Invoke-DefinitionCheck (& $script:NewDefinitions @{ $case.id = $case.definition })
            $bad = @($checks | Where-Object status -ne 'Recognized')
            $bad.Count | Should -Be 1
            $bad[0].definitionId | Should -Be $case.id
            $bad[0].status | Should -Be 'Incompatible'
            $bad[0].message | Should -BeLike $case.reason
        }
    }

    It 'stops the live dry run before any write when a setting is incompatible' {
        $definitions = & $script:NewDefinitions @{ device_vendor_msft_policy_config_experience_allowcortana = @{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationChoiceSettingDefinition'; options = @(@{ itemId = 'other' }) } }
        $inner = $script:Transport
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            $path = ([Uri]$Uri).AbsolutePath
            if ($Method -eq 'GET' -and $path -like '/beta/deviceManagement/configurationSettings/*') { $id = $path.Split('/')[-1]; return (ConvertTo-Json -InputObject (@{ id = $id } + $definitions[$id]) -Depth 10 -Compress) }
            & $inner $Method $Uri $Body
        }.GetNewClosure()
        $before = $script:IbrFakeStore.Writes.Count
        try { $result = Invoke-CampaignRestore -Scenario S5 -Arguments @{ Mode = 'MissingOnly'; ExpectedAction = @('Create:SettingsCatalogPolicy'); ExpectedWrite = @("POST $($script:Policies)", "POST $($script:Policies)/<new id>/assign"); Execute = $true } }
        finally { Set-IbrGraphTransport -Transport $script:Transport }
        $result.status | Should -Be 'Stopped'
        @($result.problems) -join ' ' | Should -BeLike '*allowcortana is Incompatible*'
        $script:IbrFakeStore.Writes.Count | Should -Be $before
        @($result.dryRun.settingDefinitions | Where-Object status -eq 'Incompatible').Count | Should -Be 1
    }
}

Describe 'Settings Catalog campaign: Graph permissions of a live restore' {
    It 'asks for write permissions of the selected types only, never for the referenced scope tag, filter or groups' {
        $source = $script:Backup['S5']
        $policyKey = @($source.Items | Where-Object TypeKey -eq 'SettingsCatalogPolicy')[0].Key
        $read = @(Get-IbrLiveInventoryType -Catalog $script:Catalog -Source $source)
        @(Get-IbrLiveWriteType -Catalog $script:Catalog -Source $source -IncludeType @('SettingsCatalogPolicy')).key | Should -Be @('SettingsCatalogPolicy')
        @(Get-IbrLiveWriteType -Catalog $script:Catalog -Source $source -IncludeKey @($policyKey)).key | Should -Be @('SettingsCatalogPolicy')
        @(Get-IbrLiveWriteType -Catalog $script:Catalog -Source $source -IncludeType @('SettingsCatalogPolicy') -IncludeKey @($policyKey)).key | Should -Be @('SettingsCatalogPolicy')
        @(Get-IbrLiveWriteType -Catalog $script:Catalog -Source $source -IncludeType @('CompliancePolicy')).Count | Should -Be 0
        @(Get-IbrLiveWriteType -Catalog $script:Catalog -Source $source).Count | Should -Be 3 -Because 'without a selection every object of the backup may be restored'
        $scopes = @(Get-IbrLiveScope -ReadType $read -WriteType @(Get-IbrLiveWriteType -Catalog $script:Catalog -Source $source -IncludeType @('SettingsCatalogPolicy')) -Prerequisites)
        $scopes | Should -Contain 'DeviceManagementConfiguration.ReadWrite.All'
        $scopes | Should -Not -Contain 'DeviceManagementRBAC.ReadWrite.All'
        @($scopes | Where-Object { $_ -like '*ReadWrite*' }) | Should -Be @('DeviceManagementConfiguration.ReadWrite.All')
        $all = @(Get-IbrLiveScope -ReadType $read -WriteType @(Get-IbrLiveWriteType -Catalog $script:Catalog -Source $source) -Prerequisites)
        $all | Should -Contain 'DeviceManagementRBAC.ReadWrite.All'
        # The live restore passes its selection to the shared preparation, which asks write scopes of the selected types only.
        $script = Get-Content -LiteralPath (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveRestore.ps1') -Raw
        $script | Should -Match 'Get-IbrLiveStepPreparation -Tool Restore .*-IncludeType \$IncludeType -IncludeKey \$IncludeKey'
        $module = Get-Content -LiteralPath (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveValidation.psm1') -Raw
        $module | Should -Match 'Get-IbrLiveWriteType -Catalog \$Catalog -Source \$source -IncludeType \$IncludeType -IncludeKey \$IncludeKey'
        $module | Should -Match '\$write = @\(if \(\$Execute\) \{ \$selected \}\)'
    }
}
# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAIaFmH+YggBUps
# hrPPbW4UG4fh/wBU9YD87IhOIMUXZaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDuSHAga6CrtAf+QwXmtW3Upem3aCiZipHt7RaW45dxzMA0GCSqG
# SIb3DQEBAQUABIIBgG/AlCe1g4EPDc++TLC0K7LEnHPoh/nppfFGcdOJbz0dgqfO
# 1X7MlByvTJx8fmglujrwdURq0dUd+njQ6peGg0VzxYKrRSn9lvR6iW7TmewPPaJg
# yfEx1h+A6ZqW6hfYJxtWv824W28H5hosdiA3J7rKu+JxfX4BBKJ1PltuPFpJ+2QM
# 2FSR6L5M0MNgM+BiQ3OEj1Q4zFQPf8/zGHaEK4R5w5BcASICybq0kZLoJqSRJJol
# ELnx9CzaZzlWWfUTvq9DTAKfPsSPyHW4Doo9UMWiWYe/txfehaVWs4GtGVsAjup/
# 6EGBrjznyfpIa0Z4xqEhwDa+WYI1Gu03Vgx6USXBARReuiwy34UBkIk41/Fi9SGe
# ClQF+HxWWMS5aldPWQRWb+jGrpH19xdL55jhKjepoMs4/6+0KXjTHwBpB26R/q6h
# OcjfSxZhgO3cnKV5FddKSjsORFimtA7AudXBGErFPnxvSXPajr4hEEFgje5bHwZq
# HY2JOmgRIuK1Ox2YCKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNjAw
# MzlaMC8GCSqGSIb3DQEJBDEiBCDVPIDRckrT4XeeTG8FrlyxcqD0Q8qgBhd/EJem
# iNROwzANBgkqhkiG9w0BAQEFAASCAgChAljqOWhCI1upehDlAGRZQWkM669urnE1
# V76atblPXWtTwlP+ZclsH30GZ6NbrmpnexyoywRVP7b915xPCKubKFNk7kNL3aqd
# oNiW8H29yEfNhMUwJ6WaXigFd7u9KXFeoIgR5Pt92yq7NvY3+fq0sFfSSHh3wL9x
# kvaQPqrSEJ8kpTznOcs+HVaj6n9f3gEYOh/7jIEUebQC6MAZTvImU4Et51ygUOqq
# qwAMaAFkErMSYAd22UW6+iNgdd1N3WTyWHUAGBAxGYEcK3y+ThgxWbwy/zMTzBcp
# 95OzzsKii4ME8qJuJF3H6juIF4qJPukjFAbIyRSmh6zk0y4QVWZEKOkdFoPZRHcy
# k9/8Z7wj+SVRGD8dNWj5637GYr6km9P5zdXY5T113SLrGu/dNYlloDDqKoBV2wkh
# H4k/l87aXrOp9JpAwJQQLIbHYpxf8bbcZ1/SdG2XipfMAzBT2s6mrAyq2sEUpXQw
# AHxGyCSpZ986r+WSe6+I9nOQeaROLTyi/46ezNIXvOm7/kjzfnBhCAIVx3agSbgl
# dBhApPJW3ie4VABIkF/NDdPRFJl1EuXDNkBzdQySqaM2zWLZ90bt8Nyz2TuQPTkA
# LNgPlOq18XHGcBrg9USXjO1mt3Fh5Eh977OftXP4dRmweQMslLkAh85Z7ZNBL+L7
# Mchh8rAy7g==
# SIG # End signature block
