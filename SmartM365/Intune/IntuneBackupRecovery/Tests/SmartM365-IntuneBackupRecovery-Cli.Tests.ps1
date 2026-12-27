#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the command line. No test connects to Microsoft Graph: the Backup action
    is only run with -ValidateOnly or with input that fails before the connection, and the
    Plan, Restore and Rollback actions only with -ValidateOnly or failing safety checks.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    $script:Cli = Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.ps1'
    $script:Pwsh = (Get-Process -Id $PID).Path

    function Invoke-Cli {
        param([string[]]$Arguments)
        $output = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $script:Cli @Arguments 2>&1
        return [pscustomobject]@{ ExitCode = $LASTEXITCODE; Text = (($output | ForEach-Object { [string]$_ }) -join "`n") }
    }

    function New-TestConfig {
        param([string]$TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64', [string]$BackupRoot = (Join-Path $TestDrive 'Backups'), [string]$RunRoot = (Join-Path $TestDrive 'Runs'), [string]$Environment = 'Test', [string]$AuthMode = 'Delegated', [string]$Thumbprint = 'D70ECB7B00377EBFB76B304C08DFC6620584E114', [string]$Usage = 'BackupAndRestore', [bool]$RequireEncryption = $false)
        $path = Join-Path $TestDrive ('config-{0}.json' -f [guid]::NewGuid().ToString('N'))
        $certificate = if ($AuthMode -eq 'Certificate') { $Thumbprint } else { '' }
        $clientId = if ($AuthMode -eq 'Certificate') { '11111111-2222-4333-8444-555555555555' } else { '' }
        $config = [ordered]@{
            Tenants = [ordered]@{ lab = [ordered]@{ TenantId = $TenantId; AuthMode = $AuthMode; DelegatedSignIn = 'Auto'; ClientId = $clientId; CertificateThumbprint = $certificate; Environment = $Environment; Usage = $Usage; RequireEncryption = $RequireEncryption } }
            Paths = [ordered]@{ LogDirectory = (Join-Path $TestDrive 'Logs'); BackupRoot = $BackupRoot; RunRoot = $RunRoot }
        }
        Set-Content -LiteralPath $path -Value (ConvertTo-Json $config -Depth 5) -Encoding utf8NoBOM
        return $path
    }
}

Describe 'Command line' {
    It 'ValidateCatalog succeeds' {
        $result = Invoke-Cli @('-Action', 'ValidateCatalog', '-ConfigPath', (New-TestConfig))
        $result.ExitCode | Should -Be 0
        $result.Text | Should -BeLike '*Catalog and adapters are valid*'
    }

    It 'ListTypes lists the 41 types with target and validated levels' {
        $result = Invoke-Cli @('-Action', 'ListTypes', '-ConfigPath', (New-TestConfig))
        $result.ExitCode | Should -Be 0
        ([regex]::Matches($result.Text, 'validated=None')).Count | Should -Be 0
        ([regex]::Matches($result.Text, 'validated=ExportOnly')).Count | Should -Be 3
        ([regex]::Matches($result.Text, 'validated=Partial')).Count | Should -Be 17
        ([regex]::Matches($result.Text, 'validated=Full')).Count | Should -Be 21
    }

    It 'Backup -ValidateOnly checks everything and does not connect' {
        $result = Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-Domain', 'Scripts', '-ConfigPath', (New-TestConfig), '-ValidateOnly')
        $result.ExitCode | Should -Be 0
        $result.Text | Should -BeLike '*No Graph connection*'
        $result.Text | Should -BeLike '*DeviceManagementScripts.Read.All*'
        $result.Text | Should -Not -BeLike '*ReadWrite*'
    }

    It 'refuses a backup folder inside the application folder' {
        $result = Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-ConfigPath', (New-TestConfig -BackupRoot (Join-Path $script:AppRoot 'Backups')), '-ValidateOnly')
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*inside the application folder*'
    }

    It 'refuses an unknown tenant profile, an invalid tenant and an unknown type' {
        (Invoke-Cli @('-Action', 'Backup', '-Tenant', 'missing', '-ConfigPath', (New-TestConfig), '-ValidateOnly')).ExitCode | Should -Be 1
        (Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-ConfigPath', (New-TestConfig -TenantId 'contoso.onmicrosoft.com'), '-ValidateOnly')).Text | Should -BeLike '*Configuration error*'
        (Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-Type', 'Nope', '-ConfigPath', (New-TestConfig), '-ValidateOnly')).Text | Should -BeLike '*Unknown type*'
    }

    It 'Verify requires -BackupPath and reports an invalid backup with exit code 2' {
        (Invoke-Cli @('-Action', 'Verify', '-ConfigPath', (New-TestConfig))).ExitCode | Should -Be 1
        $folder = Join-Path $TestDrive 'not-a-backup'
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        (Invoke-Cli @('-Action', 'Verify', '-BackupPath', $folder, '-ConfigPath', (New-TestConfig))).ExitCode | Should -Be 2
    }
}

Describe 'Restore command line safety' {
    BeforeAll {
        foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1')) {
            Import-Module (Join-Path $script:AppRoot $module) -Force
        }
        . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
        Set-IbrLogSink -Sink $null -Console $false
        Set-IbrLogPath -Path ''
        Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
        $catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
        Initialize-IbrFakeWritableGraph
        $script:Backup = (Invoke-IbrBackup -Catalog $catalog -Types @(Select-IbrCatalogType -Catalog $catalog -Domain Scripts) -BackupRoot (Join-Path $TestDrive 'cli-backups') -TenantId '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64').Path
        Clear-IbrFakeGraph
        $script:Target = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    }

    It 'refuses <Action> on a BackupOnly profile before any connection' -ForEach @(
        @{ Action = 'Plan' }
        @{ Action = 'Restore' }
        @{ Action = 'Rollback' }
    ) {
        $arguments = @('-Action', $Action, '-Tenant', 'lab', '-ConfigPath', (New-TestConfig -Environment 'Production' -Usage 'BackupOnly'), '-ConfirmTenant', $script:Target, '-ConfirmProductionTenant', $script:Target, '-ValidateOnly')
        if ($Action -eq 'Rollback') { $arguments += @('-RunFolder', (Join-Path $TestDrive 'no-run')) } else { $arguments += @('-BackupPath', $script:Backup) }
        $result = Invoke-Cli $arguments
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*BackupOnly*'
        $result.Text | Should -Not -BeLike '*Connecting to Microsoft Graph*'
    }

    It 'stops <Action> before any connection when the catalog lets an app with content be created' -ForEach @(
        @{ Action = 'Backup' }
        @{ Action = 'Plan' }
        @{ Action = 'Restore' }
        @{ Action = 'Rollback' }
    ) {
        $copy = Join-Path $TestDrive 'altered-catalog'
        if (-not (Test-Path -LiteralPath $copy)) {
            $null = New-Item -ItemType Directory -Path $copy
            Get-ChildItem -LiteralPath $script:AppRoot -File | Where-Object { $_.Extension -in @('.ps1', '.psm1', '.template') } | Copy-Item -Destination $copy
            foreach ($folder in @('Modules', 'Catalog')) { Copy-Item -LiteralPath (Join-Path $script:AppRoot $folder) -Destination $copy -Recurse }
            $catalogPath = Join-Path $copy 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json'
            $catalog = Get-Content -LiteralPath $catalogPath -Raw | ConvertFrom-Json -Depth 50 -DateKind String
            ($catalog.types | Where-Object key -eq 'AppWithContent').restore.allowedActions = @('Create', 'AssignOnly')
            Set-Content -LiteralPath $catalogPath -Value (ConvertTo-Json -InputObject $catalog -Depth 50) -Encoding utf8NoBOM
        }
        $arguments = @('-Action', $Action, '-Tenant', 'lab', '-ConfigPath', (New-TestConfig), '-ConfirmTenant', $script:Target, '-ValidateOnly')
        if ($Action -eq 'Rollback') { $arguments += @('-RunFolder', (Join-Path $TestDrive 'no-run')) } elseif ($Action -ne 'Backup') { $arguments += @('-BackupPath', $script:Backup) }
        $output = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $copy 'SmartM365-IntuneBackupRecovery.ps1') @arguments 2>&1
        $LASTEXITCODE | Should -Be 1
        $text = ($output | ForEach-Object { [string]$_ }) -join "`n"
        $text | Should -BeLike '*Type AppWithContent: the catalog may restore only the assignments of an app with content*'
        $text | Should -Not -BeLike '*Connecting to Microsoft Graph*'
    }

    It 'signs in interactively when it is asked, with the other rules of the profile' {
        $config = New-TestConfig -Environment 'Production' -Usage 'BackupOnly' -RequireEncryption $true
        $result = Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-Domain', 'Scripts', '-InteractiveSignIn', '-ConfigPath', $config, '-ValidateOnly')
        $result.ExitCode | Should -Be 0
        $result.Text | Should -BeLike '*app registration of tenant profile lab is not used*Usage=BackupOnly; AuthMode=Delegated*'
        $refused = Invoke-Cli @('-Action', 'Plan', '-Tenant', 'lab', '-InteractiveSignIn', '-ConfigPath', $config, '-BackupPath', $TestDrive, '-ValidateOnly')
        $refused.ExitCode | Should -Be 1
        $refused.Text | Should -BeLike '*BackupOnly*'
    }

    It 'refuses an unencrypted backup of a <Case> profile and encrypts it by default' -ForEach @(
        @{ Case = 'RequireEncryption'; Environment = 'Test'; RequireEncryption = $true; Text = '*requires encrypted backups*' }
        @{ Case = 'Production'; Environment = 'Production'; RequireEncryption = $false; Text = '*needs -AcceptUnencryptedBackup*Anyone who can open the backup folder*' }
    ) {
        $config = New-TestConfig -Environment $Environment -Usage 'BackupOnly' -RequireEncryption $RequireEncryption
        $result = Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-Domain', 'Scripts', '-Encryption', 'None', '-ConfigPath', $config, '-ValidateOnly')
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike $Text
        $accepted = Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-Domain', 'Scripts', '-Encryption', 'None', '-AcceptUnencryptedBackup', '-ConfigPath', $config, '-ValidateOnly')
        $accepted.ExitCode | Should -Be $(if ($RequireEncryption) { 1 } else { 0 })
        if (-not $RequireEncryption) { $accepted.Text | Should -BeLike '*risks accepted*Encryption=None*' }
        $default = Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-Domain', 'Scripts', '-ConfigPath', $config, '-ValidateOnly')
        $default.ExitCode | Should -Be 0
        $default.Text | Should -BeLike '*Usage=BackupOnly*Encryption=Password*'
    }

    It 'backs up a test profile without encryption by default' {
        $result = Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-Domain', 'Scripts', '-ConfigPath', (New-TestConfig), '-ValidateOnly')
        $result.ExitCode | Should -Be 0
        $result.Text | Should -BeLike '*Encryption=None*'
    }

    It 'Plan -ValidateOnly reads the backup and asks only for read permissions' {
        $result = Invoke-Cli @('-Action', 'Plan', '-Tenant', 'lab', '-BackupPath', $script:Backup, '-ConfigPath', (New-TestConfig), '-ValidateOnly')
        $result.ExitCode | Should -Be 0
        $result.Text | Should -BeLike '*No Graph connection*'
        $result.Text | Should -BeLike '*Group.Read.All*'
        $result.Text | Should -Not -BeLike '*ReadWrite*'
    }

    It 'Restore -ValidateOnly lists the write permissions' {
        $result = Invoke-Cli @('-Action', 'Restore', '-Tenant', 'lab', '-BackupPath', $script:Backup, '-ConfirmTenant', $script:Target, '-ConfigPath', (New-TestConfig), '-AcceptTermsOfUse', '-ValidateOnly')
        $result.ExitCode | Should -Be 0
        $result.Text | Should -BeLike '*DeviceManagementScripts.ReadWrite.All*'
    }

    It 'refuses a restore without the target tenant confirmation' {
        $result = Invoke-Cli @('-Action', 'Restore', '-Tenant', 'lab', '-BackupPath', $script:Backup, '-ConfigPath', (New-TestConfig), '-ValidateOnly')
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*-ConfirmTenant*'
    }

    It 'refuses a <Action> without the terms of use, even with every other confirmation' -ForEach @(@{ Action = 'Restore' }, @{ Action = 'Rollback' }) {
        $result = Invoke-Cli @('-Action', $Action, '-Tenant', 'lab', '-BackupPath', $script:Backup, '-RunFolder', (Join-Path $TestDrive 'no-run'), '-ConfirmTenant', $script:Target, '-ConfirmProductionTenant', $script:Target, '-ConfigPath', (New-TestConfig -Environment Production), '-ValidateOnly')
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*-AcceptTermsOfUse*'
        $result.Text | Should -Not -BeLike '*Connecting to Microsoft Graph*'
    }

    It 'does not ask the terms of use for the dry run of a rollback' {
        $result = Invoke-Cli @('-Action', 'Rollback', '-DryRun', '-Tenant', 'lab', '-ConfirmTenant', $script:Target, '-ConfigPath', (New-TestConfig), '-ValidateOnly')
        $result.Text | Should -Not -BeLike '*AcceptTermsOfUse*'
        $result.Text | Should -BeLike '*-RunFolder is required*'
    }

    It 'asks a second confirmation for a production tenant' {
        $config = New-TestConfig -Environment Production
        $result = Invoke-Cli @('-Action', 'Restore', '-Tenant', 'lab', '-BackupPath', $script:Backup, '-ConfirmTenant', $script:Target, '-ConfigPath', $config, '-AcceptTermsOfUse', '-ValidateOnly')
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*-ConfirmProductionTenant*'
        $result = Invoke-Cli @('-Action', 'Restore', '-Tenant', 'lab', '-BackupPath', $script:Backup, '-ConfirmTenant', $script:Target, '-ConfirmProductionTenant', $script:Target, '-ConfigPath', $config, '-AcceptTermsOfUse', '-ValidateOnly')
        $result.ExitCode | Should -Be 0
    }

    It 'allows validation mode only on a test tenant' {
        $result = Invoke-Cli @('-Action', 'Restore', '-Tenant', 'lab', '-BackupPath', $script:Backup, '-ConfirmTenant', $script:Target, '-ConfirmProductionTenant', $script:Target, '-AllowUnvalidatedTypes', '-ConfigPath', (New-TestConfig -Environment Production), '-AcceptTermsOfUse', '-ValidateOnly')
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*Environment=Test*'
    }

    It 'refuses to write with an application certificate' {
        $result = Invoke-Cli @('-Action', 'Restore', '-Tenant', 'lab', '-BackupPath', $script:Backup, '-ConfirmTenant', $script:Target, '-ConfigPath', (New-TestConfig -AuthMode Certificate), '-AcceptTermsOfUse', '-ValidateOnly')
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*AuthMode=Delegated*'
    }

    It 'refuses run folders inside the application folder and a rollback without a run folder' {
        $result = Invoke-Cli @('-Action', 'Plan', '-Tenant', 'lab', '-BackupPath', $script:Backup, '-ConfigPath', (New-TestConfig -RunRoot (Join-Path $script:AppRoot 'Runs')), '-ValidateOnly')
        $result.Text | Should -BeLike '*inside the application folder*'
        $result = Invoke-Cli @('-Action', 'Rollback', '-Tenant', 'lab', '-ConfirmTenant', $script:Target, '-ConfigPath', (New-TestConfig), '-AcceptTermsOfUse', '-ValidateOnly')
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*-RunFolder is required*'
    }
}

Describe 'GUI' {
    It 'builds the window without showing it (-ValidateOnly)' {
        $output = & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1') -ConfigPath (New-TestConfig) -ValidateOnly 2>&1
        $LASTEXITCODE | Should -Be 0 -Because (($output | ForEach-Object { [string]$_ }) -join "`n")
    }

    It 'builds the demonstration window without showing it' {
        & $script:Pwsh -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1') -ConfigPath (New-TestConfig) -Demo -ValidateOnly 2>&1 | Out-Null
        $LASTEXITCODE | Should -Be 0
    }
}

Describe 'Encryption, certificates and exit codes (L5)' {
    BeforeAll {
        foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Protection.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1')) {
            Import-Module (Join-Path $script:AppRoot $module) -Force
        }
        . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
        Set-IbrLogSink -Sink $null -Console $false
        Set-IbrLogPath -Path ''
        Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
        $catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
        $types = @(Select-IbrCatalogType -Catalog $catalog -Domain 'Scripts')
        Initialize-IbrFakeWritableGraph
        $script:BackupA = (Invoke-IbrBackup -Catalog $catalog -Types $types -BackupRoot (Join-Path $TestDrive 'cmp') -TenantId '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64' -Timestamp ([datetime]::new(2026, 12, 18, 9, 0, 0, [DateTimeKind]::Utc))).Path
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceManagementScripts')[0]['description'] = 'changed'
        $script:BackupB = (Invoke-IbrBackup -Catalog $catalog -Types $types -BackupRoot (Join-Path $TestDrive 'cmp') -TenantId '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64' -Timestamp ([datetime]::new(2026, 12, 18, 10, 0, 0, [DateTimeKind]::Utc))).Path
        Clear-IbrFakeGraph
        $folder = Join-Path $TestDrive 'archive-src'
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $folder 'manifest.json') -Value '{}'
        $password = [Security.SecureString]::new()
        foreach ($character in 'Correct-Horse-Battery-42'.ToCharArray()) { $password.AppendChar($character) }
        $protection = New-IbrPasswordProtection -Password $password -Iterations 100000
        $script:PasswordArchive = (Protect-IbrBackupFolder -Path $folder -Protection $protection -DestinationPath (Join-Path $TestDrive 'pw.ibrenc') -RemoveSource -Confirm:$false).Path
    }

    It 'exits 3 when the sign-in certificate of a scheduled profile is missing' {
        $result = Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-Domain', 'Scripts', '-ConfigPath', (New-TestConfig -AuthMode Certificate -Thumbprint ('00' * 20)), '-ValidateOnly')
        $result.ExitCode | Should -Be 3
        $result.Text | Should -BeLike '*not found*'
    }

    It 'refuses Include secrets without encryption before connecting' {
        $result = Invoke-Cli @('-Action', 'Backup', '-Tenant', 'lab', '-Domain', 'Scripts', '-ConfigPath', (New-TestConfig), '-IncludeSecrets', '-ValidateOnly')
        $result.ExitCode | Should -Be 1
        $result.Text | Should -BeLike '*needs an encrypted backup*'
    }

    It 'exits 4 for a file that is not an archive' {
        $path = Join-Path $TestDrive 'fake.ibrenc'
        Set-Content -LiteralPath $path -Value 'not an archive'
        $result = Invoke-Cli @('-Action', 'Verify', '-BackupPath', $path, '-ConfigPath', (New-TestConfig))
        $result.ExitCode | Should -Be 4
    }

    It 'exits 4 when a password archive is opened without a password in a non-interactive run' {
        $result = Invoke-Cli @('-Action', 'Verify', '-BackupPath', $script:PasswordArchive, '-ConfigPath', (New-TestConfig))
        $result.ExitCode | Should -Be 4
        $result.Text | Should -BeLike '*non-interactive*'
    }

    It 'Compare exits 0 for identical backups and 2 when they differ, with a report' {
        $same = Invoke-Cli @('-Action', 'Compare', '-BackupPath', $script:BackupA, '-CompareWith', $script:BackupA, '-ConfigPath', (New-TestConfig))
        $same.ExitCode | Should -Be 0
        $different = Invoke-Cli @('-Action', 'Compare', '-BackupPath', $script:BackupA, '-CompareWith', $script:BackupB, '-ConfigPath', (New-TestConfig))
        $different.ExitCode | Should -Be 2
        $different.Text | Should -BeLike '*changed=1*'
        @(Get-ChildItem -LiteralPath (Join-Path $TestDrive 'Runs') -Recurse -Filter 'compare.html').Count | Should -BeGreaterOrEqual 2
    }
}
# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAjrx/RRNjZMV0t
# VaX3dcxWvMe6BUXmHfh6ciYXcMtr9qCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINbrI9/Jt9LFStZ2VOD1u45nKR04ecqsu86vl2JublSwMA0GCSqG
# SIb3DQEBAQUABIIBgFWqgKeUw9uccUsnjxPkNYUHMSQJi6EZpz1JepKXBJW3nYrW
# gwVpsh1P3CbZBm+3QdU/9hPmhFlKWjtfaUKXKfCWKxDV80UdKbBrQ/8kHZKzKNd4
# fNwvPGl2ZRQYvIkgXnH0yFgXceR/5wGVmT+vXhEkS8vS38K8eRZb3gfJveSROWpv
# 8VH5re78yzDt4N1LGcVJnWXlKnI+0O0fSHho9yEiNE7WvyT53yC5wfUH9dGu5kDy
# /MAt9GoSF5gB5lj87xPF/l3T9yiSsnKzBvxX2bEmfmkmX/D7EkApqGRI/IebEOFm
# usWihoLtgm240TQVki15wJg3jeWRUidLJkiglHyMgsww1HyMbgIy2Yzu9jCOZ/w7
# llturCi9zFwMkphWy53q3W6KVRmQfb/OcpqSvHiyBE7aIb/IqllS8NxFy9I61BQw
# 3OGLwUMkNSa7l69MpRIHv6RsicRRoynbsZjcQi/IuK/GLPKAvoJBiikOvNLfsZpD
# mw3jfgaXIlVs+VsDGaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTVaMC8GCSqGSIb3DQEJBDEiBCD81jat8r1JgHOIxbul+OliychR/dJYSMklJNv9
# mFrqoDANBgkqhkiG9w0BAQEFAASCAgAmdGQLF74fD8jIUOQ8X/3l/zprfkQ0BYxC
# /5o0S0tbVZO4GDIC1NBDy7G2wvsXz4VEcJ8OFmrJvOxIJV7renCQFje/+R/sLyMB
# PXQtZc4qA7Mdy6KZSdQ1Dn62oPFRYTfnWieUws4MiHiCfZeAcNmZLoDucRmiZbbj
# tlaY2iDfnL1ugSQEDt5K2WxLILIO52aj/JMLR77jo68GjsIgsN4cq4HT/PKigryx
# fvzMcKN1RbPTMvMYqWlyJWx2E0Y5btfLjOsxqEDW1EkdMiVqjPNYvPo3zOxhuUfV
# vEHKzfE+1msElnomb5cNBRWlYVPG9nqoLie7tu2b++ARXkrBRuq+OcbbNGSbo2Pk
# 80vKdkQtEDOdcMST09eT3E1C0nu2iaK1zLhA9SR/wWVNl9wGM5of3eMbvk8s2PhU
# Kh6HswY3Q3voF7ZV3hFaLNsLLX4OeKi0Sn3eOUjWabRsBFi/6wSxuAj6sRNvkgeB
# RC71TTrOTXk39+bjOL/YPNYc+bgA51oRBXoVqJiWVwYtrKqPA+FNmVg6leix5kkS
# bao2qLQgWz/D+OowL65Yr7Ot310gbxhDgpk5WjmKEXPXtwIVm+HGhE2fStud7jH1
# JtJetVzcm0jiFEgwlzD2JHGL5FDthUZ43jLfWfuiSSYDVw+vDe4B/Q6LTRxAi1+H
# 3gHkCuqsLw==
# SIG # End signature block
