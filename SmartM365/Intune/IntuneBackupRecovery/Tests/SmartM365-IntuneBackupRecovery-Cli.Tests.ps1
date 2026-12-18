#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the command line. No test connects to Microsoft Graph: the Backup action
    is only run with -ValidateOnly or with input that fails before the connection.

.VERSION
    0.1.0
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
        param([string]$TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64', [string]$BackupRoot = (Join-Path $TestDrive 'Backups'))
        $path = Join-Path $TestDrive ('config-{0}.json' -f [guid]::NewGuid().ToString('N'))
        $config = [ordered]@{
            Tenants = [ordered]@{ lab = [ordered]@{ TenantId = $TenantId; AuthMode = 'Delegated'; DelegatedSignIn = 'Auto'; ClientId = ''; CertificateThumbprint = ''; Environment = 'Test' } }
            Paths = [ordered]@{ LogDirectory = (Join-Path $TestDrive 'Logs'); BackupRoot = $BackupRoot }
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

    It 'ListTypes lists the 32 types with target and validated levels' {
        $result = Invoke-Cli @('-Action', 'ListTypes', '-ConfigPath', (New-TestConfig))
        $result.ExitCode | Should -Be 0
        ([regex]::Matches($result.Text, 'validated=None')).Count | Should -Be 32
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
