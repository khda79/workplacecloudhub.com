#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the seal of the restore runs: any change of a run folder stops its resume and its
    rollback before a request, an interruption is not taken for a change. Simulated tenant, own key file.

.VERSION
    1.0.0
#>

BeforeDiscovery {
    $script:Changes = @(
        @{ Name = 'a changed plan'; Text = 'plan.json was changed'; Change = { param($Folder) Add-Content -LiteralPath (Join-Path $Folder 'plan.json') -Value ' ' } }
        @{ Name = 'a changed report'; Text = 'report.json was changed'; Change = { param($Folder) Add-Content -LiteralPath (Join-Path $Folder 'report.json') -Value ' ' } }
        @{ Name = 'a changed mapping'; Text = 'mapping.json was changed'; Change = { param($Folder) Add-Content -LiteralPath (Join-Path $Folder 'mapping.json') -Value ' ' } }
        @{ Name = 'a changed state file'; Text = 'snapshot*was changed'; Change = { param($Folder) Add-Content -LiteralPath (Get-ChildItem -LiteralPath (Join-Path $Folder 'snapshot') -File)[0].FullName -Value ' ' } }
        @{ Name = 'a missing state file'; Text = 'snapshot*is missing'; Change = { param($Folder) Remove-Item -LiteralPath (Get-ChildItem -LiteralPath (Join-Path $Folder 'snapshot') -File)[0].FullName } }
        @{ Name = 'a changed journal line'; Text = 'journal line 2 was changed'; Change = { param($Folder) Edit-TestJournal $Folder { param($Lines) $Lines[1] = $Lines[1].Replace('"status":"', '"status":"x'); $Lines } } }
        @{ Name = 'a removed journal line'; Text = 'a line before it is missing'; Change = { param($Folder) Edit-TestJournal $Folder { param($Lines) $Lines[0]; $Lines[2..($Lines.Count - 1)] } } }
        @{ Name = 'a journal cut at its end'; Text = 'the end is missing'; Change = { param($Folder) Edit-TestJournal $Folder { param($Lines) $Lines[0..($Lines.Count - 2)] } } }
        @{ Name = 'two lines exchanged'; Text = 'journal line 1 was changed'; Change = { param($Folder) Edit-TestJournal $Folder { param($Lines) $Lines[1]; $Lines[0]; $Lines[2..($Lines.Count - 1)] } } }
        @{ Name = 'a line added without a seal'; Text = 'is not sealed'; Change = { param($Folder) Edit-TestJournal $Folder { param($Lines) $Lines; ($Lines[-1] -replace ',"seal":"[0-9A-F]{64}"', '') } } }
        @{ Name = 'a line repeated with its seal'; Text = 'was changed, added or moved'; Change = { param($Folder) Edit-TestJournal $Folder { param($Lines) $Lines; $Lines[-1] } } }
        @{ Name = 'seal.json removed'; Text = 'seal.json is missing'; Change = { param($Folder) Remove-Item -LiteralPath (Join-Path $Folder 'seal.json') } }
        @{ Name = 'seal.json damaged'; Text = 'seal.json is damaged'; Change = { param($Folder) Set-Content -LiteralPath (Join-Path $Folder 'seal.json') -Value '{' } }
        @{ Name = 'a changed file with its new hash in seal.json'; Text = 'seal.json was changed'; Change = {
                param($Folder)
                $plan = Join-Path $Folder 'plan.json'
                Add-Content -LiteralPath $plan -Value ' '
                $path = Join-Path $Folder 'seal.json'
                $seal = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json -AsHashtable
                $seal.files['plan.json'] = (Get-FileHash -LiteralPath $plan -Algorithm SHA256).Hash
                $seal | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $path
            }
        }
    )
}

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in 'SmartM365.IntuneBackupRecovery.Core.psm1', 'SmartM365.IntuneBackupRecovery.Catalog.psm1', 'SmartM365.IntuneBackupRecovery.Graph.psm1', 'SmartM365.IntuneBackupRecovery.Seal.psm1', 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'SmartM365.IntuneBackupRecovery.Backup.psm1', 'SmartM365.IntuneBackupRecovery.Validate.psm1', 'SmartM365.IntuneBackupRecovery.Mapping.psm1', 'SmartM365.IntuneBackupRecovery.Restore.psm1') { Import-Module (Join-Path $script:AppRoot $module) -Force }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:Groups = @(@{ id = 'b2000001-0000-4000-8000-000000000001'; displayName = 'Contoso-Paris-Admins'; mailNickname = 'a'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }, @{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'b'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() })
    $script:KeyPath = Join-Path $TestDrive 'keys\run-seal.key'
    Initialize-IbrFakeWritableGraph
    $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog -Key AppCategory, PowerShellScript) -BackupRoot (Join-Path $TestDrive 'backup') -TenantId $script:SourceTenant
    $script:Source = Import-IbrRestoreSource -Path $backup.Path -Catalog $script:Catalog

    function Reset-TestTenant {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:Groups
        $fake = Get-IbrGraphTransport
        $script:Sent = [Collections.Generic.List[string]]::new()
        $sent = $script:Sent
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) $sent.Add($Method); & $fake $Method $Uri $Body }.GetNewClosure()
    }
    function Get-TestMap { return (New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types)) -TargetTenantId $script:TargetTenant -RunRoot $script:RunRoot) }
    function New-TestRun {
        Reset-TestTenant
        $script:RunRoot = Join-Path $TestDrive ('runs-' + [guid]::NewGuid().ToString('N'))
        $map = Get-TestMap
        $plan = New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -Mode MissingOnly -TargetEnvironment Test -AllowUnvalidatedTypes
        $run = Invoke-IbrRestorePlan -Plan $plan -Source $script:Source -Catalog $script:Catalog -Map $map -RunRoot $script:RunRoot -Confirm:$false
        $run.Report.counts.Failed | Should -Be 0
        $script:Sent.Clear()
        return $run
    }
    function Edit-TestJournal([string]$Folder, [scriptblock]$Change) {
        $path = Join-Path $Folder 'journal.jsonl'
        [IO.File]::WriteAllText($path, ((@(& $Change ([IO.File]::ReadAllLines($path))) -join "`n") + "`n"))
    }
    function Invoke-TestResume([string]$Folder) {
        return (Invoke-IbrRestorePlan -Plan (Read-IbrJsonFile -Path (Join-Path $Folder 'plan.json')) -Source $script:Source -Catalog $script:Catalog -Map (Get-TestMap) -RunRoot $script:RunRoot -ResumeRunFolder $Folder -Confirm:$false)
    }
}

Describe 'Seal of a run' {
    BeforeEach { Initialize-IbrRunSeal -KeyPath $script:KeyPath }
    AfterAll { Initialize-IbrRunSeal -KeyPath (Join-Path $TestDrive 'unused.key') }

    It 'is valid after a restore, a resume and a rollback, and holds no value' {
        $run = New-TestRun
        $check = Test-IbrRunSeal -RunFolder $run.RunFolder
        $check.State | Should -Be 'Valid' -Because $check.Message
        $check.Entries | Should -Be @(Read-IbrRestoreJournal -RunFolder $run.RunFolder).Count
        @($check.Files.Keys | Where-Object { $_ -like 'snapshot/*' }).Count | Should -BeGreaterThan 0
        (Invoke-TestResume $run.RunFolder).Report.counts.Failed | Should -Be 0
        (Test-IbrRunSeal -RunFolder $run.RunFolder).State | Should -Be 'Valid'
        (Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false).Status | Should -Be 'Completed'
        $after = Test-IbrRunSeal -RunFolder $run.RunFolder
        $after.State | Should -Be 'Valid' -Because $after.Message
        $after.Entries | Should -BeGreaterThan $check.Entries
        [IO.File]::ReadAllText((Join-Path $run.RunFolder 'seal.json')) | Should -Not -Match 'Contoso'
    }

    It 'stops the resume and the rollback before any request for <Name>' -ForEach $script:Changes {
        $run = New-TestRun
        & $Change $run.RunFolder
        $check = Test-IbrRunSeal -RunFolder $run.RunFolder
        $check.State | Should -Be 'Altered'
        $check.Message | Should -BeLike "*$Text*"
        { Get-IbrRollbackPreview -RunFolder $run.RunFolder -Catalog $script:Catalog } | Should -Throw '*changed after the tool wrote it*'
        { Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -Confirm:$false } | Should -Throw '*changed after the tool wrote it*'
        $script:Sent.Count | Should -Be 0
        { Invoke-TestResume $run.RunFolder } | Should -Throw '*changed after the tool wrote it*'
        @($script:Sent | Where-Object { $_ -ne 'GET' }).Count | Should -Be 0
    }

    It 'refuses a state file changed between the check of the seal and its use' {
        $run = New-TestRun
        $entry = @(Read-IbrRestoreJournal -RunFolder $run.RunFolder | Where-Object { $_.operation -eq 'ASSIGN' -and $_.status -eq 'Succeeded' })[0]
        $writerSeal = Open-IbrRunSeal -RunFolder $run.RunFolder
        Read-IbrRollbackSnapshot -RunFolder $run.RunFolder -Entry $entry -Seal $writerSeal | Should -Not -BeNullOrEmpty
        Add-Content -LiteralPath (Join-Path $run.RunFolder $entry.snapshotFile) -Value ' '
        { Read-IbrRollbackSnapshot -RunFolder $run.RunFolder -Entry $entry -Seal $writerSeal } | Should -Throw '*changed after the check of the seal*'
    }

    It 'refuses the seal of another run' {
        $first = New-TestRun; $second = New-TestRun
        Copy-Item -LiteralPath (Join-Path $first.RunFolder 'seal.json') -Destination $second.RunFolder -Force
        (Test-IbrRunSeal -RunFolder $second.RunFolder).Message | Should -BeLike '*another run*'
    }

    It 'does not use an altered run to match the objects of a next restore' {
        $run = New-TestRun
        Edit-TestJournal $run.RunFolder { param($Lines) $Lines[0..($Lines.Count - 3)]; $Lines[-1] }
        $problems = [Collections.Generic.List[object]]::new()
        [void](Read-IbrJournalCreateEvidence -RunRoot $script:RunRoot -TargetTenantId $script:TargetTenant -ProblemSink $problems)
        ($problems.Message -join ' ') | Should -BeLike '*seal*'
    }

    It 'does not take an interruption for a change' {
        $run = New-TestRun
        # seal.json one entry late, then a line cut in the middle of a write.
        $seal = Join-Path $run.RunFolder 'seal.json'
        $journal = Join-Path $run.RunFolder 'journal.jsonl'
        $writerSeal = Open-IbrRunSeal -RunFolder $run.RunFolder
        [IO.File]::AppendAllText($journal, (Protect-IbrSealedLine -Seal $writerSeal -Line '{"seq":99,"operation":"NOTE","status":"Started"}') + "`n")
        $late = Get-Content -LiteralPath $seal -Raw
        [IO.File]::AppendAllText($journal, '{"seq":100,"operation":"NO')
        $check = Test-IbrRunSeal -RunFolder $run.RunFolder
        $check.State | Should -Be 'Valid' -Because $check.Message
        Get-Content -LiteralPath $seal -Raw | Should -Be $late
        # The next operation starts on its own line.
        $before = @(Read-IbrRestoreJournal -RunFolder $run.RunFolder).Count
        (Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false).Status | Should -Be 'Completed'
        $lines = @([IO.File]::ReadAllLines($journal))
        @(Read-IbrRestoreJournal -RunFolder $run.RunFolder).Count | Should -Be ($lines.Count - 1) -Because 'only the interrupted line is lost'
        $lines.Count | Should -BeGreaterThan $before
        (Test-IbrRunSeal -RunFolder $run.RunFolder).State | Should -Be 'Valid'
    }

    It 'says that a file written during an interruption is not proved, without calling it altered' {
        $run = New-TestRun
        $writerSeal = Open-IbrRunSeal -RunFolder $run.RunFolder
        Remove-IbrSealedFile -Seal $writerSeal -Name 'report.json'
        $check = Test-IbrRunSeal -RunFolder $run.RunFolder
        $check.State | Should -Be 'Unsealed'
        $check.Message | Should -BeLike '*report.json*interrupted*'
    }
}

Describe 'Runs without a seal that can be checked' {
    It 'keeps an older run usable, and never seals it afterwards' {
        Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Seal.psm1') -Force
        Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Restore.psm1') -Force
        $run = New-TestRun
        Test-Path -LiteralPath (Join-Path $run.RunFolder 'seal.json') | Should -BeFalse -Because 'the seal is off'
        Initialize-IbrRunSeal -KeyPath $script:KeyPath
        (Test-IbrRunSeal -RunFolder $run.RunFolder).State | Should -Be 'Unsealed'
        { Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -Confirm:$false } | Should -Throw '*not accepted*'
        @($script:Sent | Where-Object { $_ -ne 'GET' }).Count | Should -Be 0
        Approve-IbrUnsealedRun -RunFolder $run.RunFolder
        (Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false).Status | Should -Be 'Completed'
        (Test-IbrRunSeal -RunFolder $run.RunFolder).State | Should -Be 'Unsealed'
    }

    It 'says that a run comes from another account, and ends its seal when it is continued' {
        Initialize-IbrRunSeal -KeyPath $script:KeyPath
        $run = New-TestRun
        Initialize-IbrRunSeal -KeyPath (Join-Path $TestDrive 'other\run-seal.key')
        (Test-IbrRunSeal -RunFolder $run.RunFolder).State | Should -Be 'OtherKey'
        Test-Path -LiteralPath (Join-Path $TestDrive 'other') | Should -BeFalse -Because 'a check never makes a key'
        { Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -Confirm:$false } | Should -Throw '*not accepted*'
        Approve-IbrUnsealedRun -RunFolder $run.RunFolder
        (Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false).Status | Should -Be 'Completed'
        Initialize-IbrRunSeal -KeyPath $script:KeyPath
        $check = Test-IbrRunSeal -RunFolder $run.RunFolder
        $check.State | Should -Be 'Unsealed' -Because 'the rollback of the colleague is not a change of the run'
        $check.Message | Should -BeLike '*ended*'
        # What was sealed before stays checked.
        Edit-TestJournal $run.RunFolder { param($Lines) $Lines[1] = $Lines[1].Replace('"status":"', '"status":"x'); $Lines }
        (Test-IbrRunSeal -RunFolder $run.RunFolder).State | Should -Be 'Altered'
    }

    It 'does not take a run sealed here for an unsealed one: <Name>' -ForEach @(
        @{ Name = 'every trace of the seal removed'; Change = { param($Folder) Edit-TestJournal $Folder { param($Lines) $Lines -replace ',"seal":"[0-9A-F]{64}"', '' }; Remove-Item -LiteralPath (Join-Path $Folder 'seal.json') } }
        @{ Name = 'a seal said to be ended'; Change = { param($Folder) Edit-TestJournal $Folder { param($Lines) $Lines -replace ',"seal":"[0-9A-F]{64}"', '' }; [IO.File]::WriteAllText((Join-Path $Folder 'seal.json'), '{"schema":1,"status":"Ended"}') } }
        @{ Name = 'a seal said to be of another key'; Change = { param($Folder) $path = Join-Path $Folder 'seal.json'; [IO.File]::WriteAllText($path, ([IO.File]::ReadAllText($path) -replace '("keyId":\s*")[0-9A-F]{16}', '${1}0000000000000000')) } }
        @{ Name = 'a seal said to be of a later version'; Change = { param($Folder) $path = Join-Path $Folder 'seal.json'; [IO.File]::WriteAllText($path, ([IO.File]::ReadAllText($path) -replace '("schema":\s*)1', '${1}9')) } }
    ) {
        Initialize-IbrRunSeal -KeyPath $script:KeyPath
        $run = New-TestRun
        & $Change $run.RunFolder
        (Test-IbrRunSeal -RunFolder $run.RunFolder).State | Should -Be 'Altered'
        Approve-IbrUnsealedRun -RunFolder $run.RunFolder
        { Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -Confirm:$false } | Should -Throw '*changed after the tool wrote it*'
    }
}

Describe 'Module of the seal' {
    It 'works with the modules it imports only' {
        $folder = Join-Path $TestDrive 'alone\run'
        [void][IO.Directory]::CreateDirectory((Join-Path $folder 'snapshot'))
        foreach ($name in 'plan.json', 'snapshot\1.json') { [IO.File]::WriteAllText((Join-Path $folder $name), '{}') }
        $code = {
            param($Module, $Folder, $Key)
            $ErrorActionPreference = 'Stop'
            Import-Module $Module
            Initialize-IbrRunSeal -KeyPath $Key
            $seal = Open-IbrRunSeal -RunFolder $Folder -New
            Add-IbrSealedFile -Seal $seal -Name 'snapshot/1.json'
            [IO.File]::WriteAllText((Join-Path $Folder 'journal.jsonl'), (Protect-IbrSealedLine -Seal $seal -Line '{"seq":1,"snapshotFile":"snapshot/1.json"}') + "`n")
            Save-IbrRunSeal -Seal $seal
            (Test-IbrRunSeal -RunFolder $Folder).State
        }
        $shell = [PowerShell]::Create()
        try {
            [void]$shell.AddScript($code.ToString()).AddArgument((Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Seal.psm1')).AddArgument($folder).AddArgument((Join-Path $TestDrive 'alone\run-seal.key'))
            $shell.Invoke() | Should -Be 'Valid'
        }
        finally { $shell.Dispose() }
    }
}

Describe 'Key of the seals' {
    It 'is protected by Windows, made once, and kept aside when it cannot be opened' {
        $path = Join-Path $TestDrive 'one\run-seal.key'
        Initialize-IbrRunSeal -KeyPath $path
        $run = New-TestRun
        $first = [IO.File]::ReadAllText($path)
        [Convert]::FromBase64String($first).Length | Should -BeGreaterThan 100 -Because 'the 32 bytes are not in clear'
        Initialize-IbrRunSeal -KeyPath $path
        [void](New-TestRun)
        [IO.File]::ReadAllText($path) | Should -Be $first
        (Test-IbrRunSeal -RunFolder $run.RunFolder).State | Should -Be 'Valid'
        [IO.File]::WriteAllText($path, 'AAAA')
        Initialize-IbrRunSeal -KeyPath $path
        (Test-IbrRunSeal -RunFolder $run.RunFolder).State | Should -Be 'OtherKey'
        (Test-IbrRunSeal -RunFolder (New-TestRun).RunFolder).State | Should -Be 'Valid'
        @(Get-ChildItem -LiteralPath (Split-Path $path) -Filter '*.unusable-*').Count | Should -Be 1
        @(Get-ChildItem -LiteralPath (Split-Path $path) -Filter '*.tmp').Count | Should -Be 0
    }
}
