#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the seal of the restore runs: any change of a run folder stops its resume and its
    rollback before a request, an interruption is not taken for a change. Simulated tenant, own key file.

.VERSION
    1.1.0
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
    foreach ($module in 'Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Seal.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1') { Import-Module (Join-Path $script:AppRoot $module) -Force }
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
        Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Seal.psm1') -Force
        Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1') -Force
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
            [void]$shell.AddScript($code.ToString()).AddArgument((Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Seal.psm1')).AddArgument($folder).AddArgument((Join-Path $TestDrive 'alone\run-seal.key'))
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDnBEsRE1CrBXi0
# HuVAco1ANiB3hQxXf+Vb4A9Rcnt2aqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIHcrLfPMdRLIqCQv8YPwuYvgs3ab+PILwU/vaMbwNWVAMA0GCSqG
# SIb3DQEBAQUABIIBgGRbvwoMNo0yUOTQ+v0P0xumGkeREeoMqX7uqmBfg7N0k/9H
# V5OXpmuLLE6vDwBMBN/EQ0yM3zwktjK4SLoodMrJLr6iFv4208oFDS9yL3QtFEaQ
# srBC8xnPO68vLCDumlzQ1eSibjLg3HkXYXBmTTXzcWyrCmV3HvsGIUkEcY21Mbua
# fuen8/WfaY9lZB8YYpWJB765Zb9u/lfQj6Ll3gWdjzEbRVHlAIlmd44hJlbmrNgB
# J5Pj4oeN3FX3UynGr5MnCpAvGNoqMZB+bplNxXqnqHCrQ0mu53xYirDxIXvZVAn8
# KE9507KrdS9nPbEgI4HlSmDL183ZuULYX9hohYLRNElquxun+CeqqvEldfDo/He2
# c7ilJ6Q9fpe/W3Z+98omfWk3vnXx4UwUQ6e7IZqv324OErg5m695J3Fo0INHYSoI
# n3lxYArLE3Tp0n9GNx2ImpKg+Bsuqk0pAaw21HaB0/v3buFNNzzBzwHWI/T/XRfJ
# hKHCUuhwE1uvhgdvc6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzNaMC8GCSqGSIb3DQEJBDEiBCCtnMLyjNLlC+6eCUHHTyXl4mIgI8ZQ61qOSx8c
# FOR8VDANBgkqhkiG9w0BAQEFAASCAgCPJ63ATGot2861o96R+RKLfxukrbnO4Iil
# SbmwhAPy48t0IRkSbQ6WLbcVZqRqL48iKYgBkJyFXonXne4DLYzrtpItAAmq65qS
# K9hxgAX5u+TNaSQOJaXAQoGH09FrNSQaC6kZqeDSpIc7mNKJ7yMFmqAcLrXnLN16
# 3YbW6sVo8gKtPxBbYu5S3gjLu5gbu1yLmLDOCbQepQPx7+HtWhLLU2SIreAzYwuU
# IxYepp810aEked0vZlhU0KZ3C3WgfEm4jQ0acupODrzbHJ0Ow1tj0jHMM+OEssuB
# WakTLo7SepeGIXoSqxw77kw59qJ7Ha0fhmTGrMbWKrikCxVIE5hopAiO4dsGXKDs
# iKN6uORYlMAzoKPi+sbVK3CNqHgWXsmRxuh2qLAmXyyy08Rs4zn7RUMk4zObCWE2
# CqZ4hEUVZHFLh7VQUbnw90HSI0K1TUzYFRqk5cavL4DD7m61EqgSQ/4ZSuQz/G+r
# yGGx8x7x8amV8b21ToHqBKI5AuK0VO9QV4Vl8M8ZkPEN51bHPDE7dpO8oud3rJ+e
# RCeGhelYdYhF4P5exEUwyeTzQAhz6/t0hxlMHX36p6UQ+AGheDfVSnwP4NIo8TYI
# P/5zVIHUwJEdGUwBHswtlDDKSN9nTsRP+++Ci/0ucyON+nXfXPtip1mtyQt+q1Up
# WNpVBEc74Q==
# SIG # End signature block
