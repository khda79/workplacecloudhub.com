#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the portable restore register: what the restores of one computer created is known on
    another one, and a register that is changed, damaged or made for another tenant is refused. Two run
    roots with two seal keys stand for the two computers. Simulated tenant: no network request is sent.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($name in 'Core', 'Catalog', 'Graph', 'Seal', 'Adapters', 'Protection', 'Backup', 'Validate', 'Mapping', 'Restore', 'Register') {
        $folder = if ($name -eq 'Adapters') { Join-Path $script:AppRoot 'Modules\Adapters' } else { Join-Path $script:AppRoot 'Modules' }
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBzH0q10FuDo7dA
# jjBkw1pXlUpQU3H22T8IGh0L0pP/MaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILyqSfo7PhUisf25/DpWpJMmya1agGrYJL7v+kY/HmPFMA0GCSqG
# SIb3DQEBAQUABIIBgBZEpewYOtTmcF9CYiJnWQVDxFeL2rf7xQI5WLLZ7cwL7WWn
# P9mM6tIpR2B9FUTON5+g+FwdrQq9erdgJLohwvDOOHZoXEcMzwdIt0EyB2azym28
# g/ZuGmmj9PBAXEdvjMUdRXbTFYO0dTTBUJxYx7suXa6BSwdWipYpofU4bH/U6BEd
# ondCPJ2WlzaMv8t2eo13jv+vmdSTCSJQQiRtuMc2puJjycO6QCekJwy6pgLJabe+
# dBaPzBHuNFbb+5bel5BrAhjU5LtP4yGuwM/zmPZNL6eNSSX3wuQ5iIgNygDLPSj+
# LHT7i1mLB4nengSx3MyjDxuN2m1eqaW9agstft8HKsDUdmBFqQe7Rq53B4kRYjFY
# 8O7TcZ8wfRWcHo1+k19WTgfoaldZTKw15bAcrA2a5oeF23u9xcsy2b6bP73tJ5DI
# gR+pl16hFcoGORYM6yWWI0U79OeW4AtdJEPBTiRoJOSwVY8/hX3vw577Cm9Q4mRC
# IiKI+iaHXVkG5v5D0aGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzFaMC8GCSqGSIb3DQEJBDEiBCBnQkauNWijZDsUiVS7wcBocft/B/YcpixQ9CCX
# pfezQTANBgkqhkiG9w0BAQEFAASCAgA/c72/n7/D9sFw+M9ajQ9qzXaPvAGQ0kKx
# bouOKzrYNXimdYzU1Y0WEemHYl/w/gURkdYZAQCFliO/K3z1D0kxXrGdGvVUEaIN
# 4gpIhtHvVEqBTUtWJPHfbWQK3uG9HthbLBbW2KuZMJOuQXU0SFIF6fbhpjuGh2wL
# dkrGOhCedUlKSztLZ5XprzgDbNW5gxBEqdv210wT3xI4rNpv6B91dC485cEgbDmi
# 6SWmtmmnHd99y1US8XCRog61wmcdGKUSLMia49urb4hStHYsJrQqQXzylZJB4+ZY
# qO3Ove8OFThA0v+zeQdRhaFZURuMCSbTGqFHBt4K06k3lMYk/PdjkkNyovrtNdvg
# A7fqjwCVcDcS89pPmHQcuXlev+kaMqDpEdTmGlBYfSUwfj+/V+Rh1i8UJdlaKQ9f
# rqfDF1wj86p5RV4WnFgTN9elNvC628Y7pUw43cQpKqNDbnaJUt459AK4NrU6yeWr
# EmNLYbxK5jaqHQ1SHvY42B5ykvXw7Mx0n8n++SldS8Ll2yRdzJucxqQBgx0XQkSY
# Ul1Jgh5AtezDp+Z2CjaMzchl4FSff5dVoe+8Bskz+S2b2QZhulMFLauyKESgAm1z
# qO3D/6M1ogWKgdeBgHufiOT0+g5Rc8GutadL1ciHjjM2dNeKRFXVc7bCaQ7zJz7n
# z5VuhOtdFg==
# SIG # End signature block
