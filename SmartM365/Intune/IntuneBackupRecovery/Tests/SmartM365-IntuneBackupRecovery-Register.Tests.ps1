#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the portable restore register: what the restores of one computer created is known on
    another one, and a register that is changed, damaged or made for another tenant is refused. Two run
    roots with two seal keys stand for the two computers. Simulated tenant: no network request is sent.

.VERSION
    1.0.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($name in 'Core', 'Catalog', 'Graph', 'Seal', 'Adapters', 'Protection', 'Backup', 'Validate', 'Mapping', 'Restore', 'Register') {
        $folder = if ($name -eq 'Adapters') { Join-Path $script:AppRoot 'Adapters' } else { $script:AppRoot }
        Import-Module (Join-Path $folder ('SmartM365.IntuneBackupRecovery.{0}.psm1' -f $name)) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    Initialize-IbrFakeWritableGraph
    $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog -Key AppCategory) -BackupRoot (Join-Path $TestDrive 'backup') -TenantId $script:SourceTenant
    $script:Source = Import-IbrRestoreSource -Path $backup.Path -Catalog $script:Catalog
    $script:Count = @($script:Source.Items).Count

    function New-TestPassword([string]$Text = 'Synthetic-Register-2026') { # secret-scan:allow
        $secure = [Security.SecureString]::new()
        foreach ($char in $Text.ToCharArray()) { $secure.AppendChar($char) }
        return (New-IbrPasswordProtection -Password $secure -Iterations 100000)
    }
    function Set-TestComputer([string]$Name) { $script:RunRoot = Join-Path $script:Folder "$Name\runs"; Initialize-IbrRunSeal -KeyPath (Join-Path $script:Folder "$Name\run-seal.key") }
    function Get-TestMap { return (New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types)) -TargetTenantId $script:TargetTenant -RunRoot $script:RunRoot) }
    function Get-TestPlan($Map = (Get-TestMap)) { return (New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $Map -Mode MissingOnly -TargetEnvironment Test -AllowUnvalidatedTypes) }
    # A restore whose objects the list of Intune does not show yet.
    function Invoke-TestRestore {
        $map = Get-TestMap
        $run = Invoke-IbrRestorePlan -Plan (Get-TestPlan $map) -Source $script:Source -Catalog $script:Catalog -Map $map -RunRoot $script:RunRoot -Confirm:$false
        foreach ($item in $run.Items) { if ($item.targetId) { [void]$script:IbrFakeStore.HiddenFromList.Add([string]$item.targetId) } }
        return $run
    }
    function Export-TestRegister([string]$Name = 'a.ibrreg') { return (Export-IbrRestoreRegister -RunRoot $script:RunRoot -TenantId $script:TargetTenant -Path (Join-Path $script:Folder $Name) -Protection (New-TestPassword) -Confirm:$false) }
    function Import-TestRegister([string]$Path, [string]$Tenant = $script:TargetTenant, $Protection = (New-TestPassword)) { return (Import-IbrRestoreRegister -Path $Path -RunRoot $script:RunRoot -TenantId $Tenant -Catalog $script:Catalog -Protection $Protection -Confirm:$false) }
    # A register with a content of the test, with the right password.
    function New-TestRegisterFile([scriptblock]$Change, [string]$Name = 'made.ibrreg') {
        $register = [pscustomobject]@{
            kind = 'IBR-RESTORE-REGISTER'; schema = 1; registerId = '11111111-1111-4111-8111-111111111111'; toolVersion = '1.0.0'; createdUtc = '2026-12-26T10:00:00Z'; targetTenantId = $script:TargetTenant
            runs = @([pscustomobject]@{ runId = '20261226-090000-abcdef'; sourceTenantId = $script:SourceTenant; copy = $false; stateUtc = '2026-12-26T09:00:00.000Z'; items = @([pscustomobject]@{ key = 'AppCategory|a1'; state = 'Created'; message = ''; seq = 2; targetId = 'b1'; displayName = 'X'; rollback = 'None'; createdUtc = '2026-12-26T09:00:00.000Z'; copySuffix = ''; endpoint = '/deviceAppManagement/mobileAppCategories' }) })
        }
        if ($Change) { & $Change $register }
        $work = Join-Path $script:Folder ([guid]::NewGuid().ToString('N'))
        Save-IbrJsonFile -Path (Join-Path $work 'register.json') -InputObject $register -Confirm:$false
        $path = Join-Path $script:Folder $Name
        [void](Protect-IbrBackupFolder -Path $work -Protection (New-TestPassword) -DestinationPath $path -Metadata @{ kind = 'IBR-RESTORE-REGISTER' } -Confirm:$false)
        return $path
    }
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Restore register from the command line' {
    It 'exports, then imports on another run root, without a connection' {
        $script:Folder = Join-Path $TestDrive 'cli'
        Set-TestComputer 'A'
        Initialize-IbrFakeWritableGraph -Empty
        [void](Invoke-TestRestore)
        $config = Join-Path $script:Folder 'cli.config.json'
        Save-IbrJsonFile -Path $config -Confirm:$false -InputObject ([pscustomobject]@{
                Tenants = [pscustomobject]@{ lab = [pscustomobject]@{ TenantId = $script:TargetTenant; AuthMode = 'Delegated'; DelegatedSignIn = 'Auto'; ClientId = ''; CertificateThumbprint = ''; Environment = 'Test'; Usage = 'BackupAndRestore' } }
                Paths   = [pscustomobject]@{ LogDirectory = (Join-Path $script:Folder 'logs'); BackupRoot = (Join-Path $script:Folder 'backups'); RunRoot = $script:RunRoot }
            })
        $file = Join-Path $script:Folder 'cli.ibrreg'
        $other = Join-Path $script:Folder 'B\runs'
        # In another process, with a seal key of the test instead of the one of this Windows account.
        $code = {
            param($Cli, $Config, $File, $Runs, $Other, $Tenant, $Key, $Folder)
            $secure = [Security.SecureString]::new(); foreach ($char in 'Synthetic-Register-2026'.ToCharArray()) { $secure.AppendChar($char) } # secret-scan:allow
            $common = @{ Tenant = 'lab'; ConfigPath = $Config; ArchivePassword = $secure }
            $text = [IO.File]::ReadAllText($Cli).Replace('    Initialize-IbrRunSeal' + "`r`n", "    Initialize-IbrRunSeal -KeyPath '$Key'`r`n").Replace('$appRoot = $PSScriptRoot', "`$appRoot = '$(Split-Path $Cli)'")
            $script = Join-Path $Folder 'cli-under-test.ps1'
            [IO.File]::WriteAllText($script, $text)
            & $script @common -Action ExportRegister -RegisterPath $File -RunRoot $Runs *>&1 | Out-String; "exit=$LASTEXITCODE"
            & $script @common -Action ImportRegister -RegisterPath $File -RunRoot $Other *>&1 | Out-String; "exit=$LASTEXITCODE"
            & $script @common -Action ImportRegister -RegisterPath $File -RunRoot $Other -ConfirmTenant '11111111-1111-4111-8111-111111111111' *>&1 | Out-String; "exit=$LASTEXITCODE"
        }
        $output = pwsh -NoProfile -Command $code -args (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.ps1'), $config, $file, $script:RunRoot, $other, $script:TargetTenant, (Join-Path $script:Folder 'A\run-seal.key'), $script:Folder | Out-String
        $output | Should -Match '(?s)exported: 1 run.*exit=0.*imported: 1 run.*exit=0.*not the tenant of the profile.*exit=1' -Because $output
        $output | Should -Not -Match 'Synthetic-Register'
        @(Get-ChildItem -LiteralPath (Join-Path $other $script:TargetTenant 'registers') -File).Count | Should -Be 1
    }
}

Describe 'Portable restore register' {
    BeforeEach {
        $script:Folder = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        [void][IO.Directory]::CreateDirectory($script:Folder)
        Initialize-IbrFakeWritableGraph -Empty
        Set-TestComputer 'A'
    }

    It 'keeps another computer from creating the same objects again' {
        $run = Invoke-TestRestore
        Set-TestComputer 'B'
        @((Get-TestPlan).items | Where-Object action -eq 'Create').Count | Should -Be $script:Count -Because 'without the register the computer B knows nothing'
        Set-TestComputer 'A'
        $register = Export-TestRegister
        $register.Objects | Should -Be $script:Count
        Set-TestComputer 'B'
        (Import-TestRegister $register.Path).Objects | Should -Be $script:Count
        $map = Get-TestMap
        @((Get-TestPlan $map).items | Where-Object action -eq 'Create').Count | Should -Be 0
        $entry = @($map.Entries.Values | Where-Object kind -eq 'AppCategory')[0]
        $entry.method | Should -Be 'Journal'
        $entry.targetId | Should -BeIn @($run.Items.targetId)
        @(Get-IbrRestoreRunList -RunRoot $script:RunRoot).Count | Should -Be 0 -Because 'a register is not a run: nothing to resume or roll back'
        @((Get-IbrRegistryExpectedObject -RunRoot $script:RunRoot -TenantId $script:TargetTenant).Objects).Count | Should -Be $script:Count -Because 'the backup knows them too'
    }

    It 'carries a rollback, also through a second computer, and the latest state wins' {
        $run = Invoke-TestRestore
        $old = Export-TestRegister 'old.ibrreg'
        Start-Sleep -Milliseconds 20
        (Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false).Status | Should -Be 'Completed'
        $new = Export-TestRegister 'new.ibrreg'
        Set-TestComputer 'B'
        [void](Import-TestRegister $new.Path)
        [void](Import-TestRegister $old.Path)
        $evidence = Read-IbrJournalCreateEvidence -RunRoot $script:RunRoot -TargetTenantId $script:TargetTenant
        @($evidence.Values.Succeeded.Rollback | Select-Object -Unique) | Should -Be 'Deleted'
        $second = Export-TestRegister 'second.ibrreg'
        Set-TestComputer 'C'
        (Import-TestRegister $second.Path).Objects | Should -Be $script:Count
        @((Get-TestPlan).items | Where-Object action -eq 'Create').Count | Should -Be $script:Count -Because 'the objects were deleted'
    }

    It 'does not replace what this computer knows better, nor count its own runs twice' {
        $run = Invoke-TestRestore
        $old = Export-TestRegister
        Start-Sleep -Milliseconds 20
        [void](Invoke-IbrRestoreRollback -RunFolder $run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false)
        [void](Import-TestRegister $old.Path)
        $evidence = Read-IbrJournalCreateEvidence -RunRoot $script:RunRoot -TargetTenantId $script:TargetTenant
        foreach ($entry in $evidence.Values) { @($entry.Succeeded).Count | Should -Be 1; $entry.Succeeded[0].Rollback | Should -Be 'Deleted' }
    }

    It 'carries a creation without outcome and a changed run: neither is created again' {
        $run = Invoke-TestRestore
        $path = Join-Path $run.RunFolder 'journal.jsonl'
        $lines = [IO.File]::ReadAllLines($path)
        [IO.File]::WriteAllText($path, (($lines[0].Replace('"typeKey"', '"note":"x","typeKey"'), $lines[1..($lines.Count - 1)] | ForEach-Object { $_ }) -join "`n") + "`n")
        $register = Export-TestRegister
        $register.Problems | Should -Be $script:Count
        Set-TestComputer 'B'
        [void](Import-TestRegister $register.Path)
        $plan = Get-TestPlan
        @($plan.items | Where-Object action -eq 'Create').Count | Should -Be 0
        (@($plan.items.reasons) -join ' ') | Should -BeLike '*imported register*'
        @((Get-IbrRegistryExpectedObject -RunRoot $script:RunRoot -TenantId $script:TargetTenant).Problems).Count | Should -BeGreaterThan 0

        Set-TestComputer 'C'
        [void](Import-TestRegister (New-TestRegisterFile { param($r) $key = 'AppCategory|' + $script:Source.Items[0].SourceId; $r.runs[0].items = @([pscustomobject]@{ key = $key; state = 'Unknown'; message = 'no outcome'; seq = 0; targetId = ''; displayName = ''; rollback = ''; createdUtc = ''; copySuffix = ''; endpoint = '' }) }))
        @((Get-TestPlan).items | Where-Object action -eq 'Create').Count | Should -Be ($script:Count - 1)
    }

    It 'holds no setting value, and says nothing in clear' {
        [void](Invoke-TestRestore)
        # Own temporary folder: other test processes use the common one.
        $temporary = $env:TMP
        $env:TMP = Join-Path $script:Folder 'tmp'
        [void][IO.Directory]::CreateDirectory($env:TMP)
        try { $register = Export-TestRegister; @(Get-ChildItem -LiteralPath $env:TMP -Force).Count | Should -Be 0 } finally { $env:TMP = $temporary }
        $name = [string]$script:Source.Items[0].DisplayName
        [Text.Encoding]::UTF8.GetString([IO.File]::ReadAllBytes($register.Path)) | Should -Not -Match ([regex]::Escape($name))
        $content = Open-IbrArchiveContent -Path $register.Path -Protection (New-TestPassword)
        try { $document = [IO.StreamReader]::new($content.Files['register.json'].Open()).ReadToEnd() | ConvertFrom-Json } finally { Close-IbrBackupContent -Content $content }
        @($document.runs[0].items[0].PSObject.Properties.Name) | Should -Be @('key', 'state', 'message', 'seq', 'targetId', 'displayName', 'rollback', 'createdUtc', 'copySuffix', 'endpoint')
    }

    It 'refuses a wrong password, a changed file and another tenant, and keeps nothing' {
        [void](Invoke-TestRestore)
        $register = Export-TestRegister
        Set-TestComputer 'B'
        { Import-TestRegister $register.Path -Protection (New-TestPassword 'Another-Synthetic-2026') } | Should -Throw # secret-scan:allow
        { Import-TestRegister $register.Path -Tenant $script:SourceTenant } | Should -Throw '*is for tenant*Nothing was imported*'
        $bytes = [IO.File]::ReadAllBytes($register.Path)
        $bytes[$bytes.Length - 40] = $bytes[$bytes.Length - 40] -bxor 1
        [IO.File]::WriteAllBytes($register.Path, $bytes)
        { Import-TestRegister $register.Path } | Should -Throw
        Test-Path -LiteralPath (Join-Path $script:RunRoot $script:TargetTenant) | Should -BeFalse
    }

    It 'refuses a register with <Name>' -ForEach @(
        @{ Name = 'an address that is not in the catalog'; Change = { param($r) $r.runs[0].items[0].endpoint = '/users' } }
        @{ Name = 'an id that is a path'; Change = { param($r) $r.runs[0].items[0].targetId = '../x' } }
        @{ Name = 'an unknown type'; Change = { param($r) $r.runs[0].items[0].key = 'Unknown|a1' } }
        @{ Name = 'an unknown state'; Change = { param($r) $r.runs[0].items[0].state = 'Fine' } }
        @{ Name = 'the same run twice'; Change = { param($r) $r.runs = @($r.runs[0], $r.runs[0]) } }
        @{ Name = 'an id used as a file name'; Change = { param($r) $r.registerId = '..\..\x' } }
        @{ Name = 'a later schema'; Change = { param($r) $r.schema = 2 } }
    ) {
        { Import-TestRegister (New-TestRegisterFile $Change) } | Should -Throw
        Test-Path -LiteralPath (Join-Path $script:RunRoot $script:TargetTenant) | Should -BeFalse
    }

    It 'accepts the same register without the change' { (Import-TestRegister (New-TestRegisterFile)).Objects | Should -Be 1 }

    It 'stops the plan when an imported register changed, and leaves out the one of another account' {
        $stored = (Import-TestRegister (New-TestRegisterFile)).Path
        $text = [IO.File]::ReadAllText($stored)
        [IO.File]::WriteAllText($stored, $text.Replace('Created', 'Unknown'))
        { Get-TestPlan } | Should -Throw '*import the register again*'
        @((Get-IbrRegistryExpectedObject -RunRoot $script:RunRoot -TenantId $script:TargetTenant).Problems).Count | Should -Be 1
        [IO.File]::WriteAllText($stored, $text)
        { Get-TestPlan } | Should -Not -Throw
        Initialize-IbrRunSeal -KeyPath (Join-Path $script:Folder 'other\run-seal.key')
        { Get-TestPlan } | Should -Not -Throw
        (Read-IbrJournalCreateEvidence -RunRoot $script:RunRoot -TargetTenantId $script:TargetTenant).Count | Should -Be 0
    }

    It 'never overwrites a file, needs a password, and says when there is nothing to export' {
        { Export-TestRegister } | Should -Throw '*nothing to export*'
        [void](Invoke-TestRestore)
        $register = Export-TestRegister
        { Export-TestRegister } | Should -Throw '*already exists*'
        { Export-IbrRestoreRegister -RunRoot $script:RunRoot -TenantId $script:TargetTenant -Path (Join-Path $script:Folder 'c.ibrreg') -Protection ([pscustomobject]@{ Kind = 'Certificate' }) -Confirm:$false } | Should -Throw '*password*'
        Test-Path -LiteralPath $register.Path | Should -BeTrue
    }
}
