#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for SmartM365.IntuneBackupRecovery.Core.psm1.

.VERSION
    0.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:AppRoot 'SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
}

Describe 'Object paths' {
    BeforeAll {
        $script:Sample = ConvertFrom-IbrJson -Json '{"@odata.type":"#microsoft.graph.x","id":"1","roleScopeTagIds":["0","1"],"rules":[{"actions":[{"id":"a"},{"id":"b"}]},{"actions":[{"id":"c"}]}],"empty":null}'
    }

    It 'keeps @odata.type as one segment' {
        $segments = @(Split-IbrObjectPath -Path '@odata.type')
        $segments.Count | Should -Be 1
        (Get-IbrPropertyText -InputObject $script:Sample -Path '@odata.type') | Should -Be '#microsoft.graph.x'
    }

    It 'returns concrete paths for nested arrays' {
        $values = @(Get-IbrPathValue -InputObject $script:Sample -Path 'rules[].actions[].id')
        ($values | ForEach-Object Value) | Should -Be @('a', 'b', 'c')
        $values[2].Path | Should -Be 'rules[1].actions[0].id'
    }

    It 'returns array elements for a terminal [] segment' {
        (@(Get-IbrPathValue -InputObject $script:Sample -Path 'roleScopeTagIds[]') | ForEach-Object Value) | Should -Be @('0', '1')
    }

    It 'returns nothing for a missing property and the null value for an existing null' {
        @(Get-IbrPathValue -InputObject $script:Sample -Path 'missing.child').Count | Should -Be 0
        $null = @(Get-IbrPathValue -InputObject $script:Sample -Path 'empty')
        @(Get-IbrPathValue -InputObject $script:Sample -Path 'empty').Count | Should -Be 1
    }

    It 'uses displayName, then name, then id as display name' {
        Get-IbrObjectDisplayName -InputObject (ConvertFrom-IbrJson '{"id":"x","name":"Policy"}') | Should -Be 'Policy'
        Get-IbrObjectDisplayName -InputObject (ConvertFrom-IbrJson '{"id":"x"}') | Should -Be 'x'
    }
}

Describe 'JSON fidelity' {
    It 'keeps ISO timestamps exactly as received' {
        $json = '{"lastModifiedDateTime":"2026-11-02T08:15:30.1234567Z","other":"2026-01-01T00:00:00+02:00"}'
        $object = ConvertFrom-IbrJson -Json $json
        $object.lastModifiedDateTime | Should -BeOfType [string]
        $object.lastModifiedDateTime | Should -Be '2026-11-02T08:15:30.1234567Z'
        (ConvertTo-IbrJson -InputObject $object -Compress) | Should -Be $json
    }

    It 'writes UTF-8 without BOM and no temporary file remains' {
        $path = Join-Path $TestDrive 'out.json'
        Save-IbrJsonFile -Path $path -InputObject ([pscustomobject]@{ name = 'Contoso' }) -Confirm:$false
        $bytes = [IO.File]::ReadAllBytes($path)
        $bytes[0] | Should -Not -Be 0xEF
        Test-Path ($path + '.tmp') | Should -BeFalse
        (Read-IbrJsonFile -Path $path).name | Should -Be 'Contoso'
    }
}

Describe 'File names' {
    It 'removes invalid characters and accents and limits the length' {
        $accented = 'Politique: S{0}curit{0} / Wi-Fi *test*' -f [char]0x00E9
        Get-IbrSafeFileName -Name $accented | Should -Be 'Politique_Securite_Wi-Fi_test'
        (Get-IbrSafeFileName -Name ('x' * 100) -MaxLength 20).Length | Should -Be 20
        Get-IbrSafeFileName -Name '' | Should -Be 'unnamed'
        Get-IbrSafeFileName -Name 'CON' | Should -Be '_CON'
    }

    It 'detects a path inside a parent folder' {
        Test-IbrPathInside -Path 'C:\Tool\Backups' -Parent 'C:\Tool' | Should -BeTrue
        Test-IbrPathInside -Path 'C:\Tool' -Parent 'C:\Tool' | Should -BeTrue
        Test-IbrPathInside -Path 'C:\ToolBackups' -Parent 'C:\Tool' | Should -BeFalse
    }
}

Describe 'Configuration' {
    It 'creates the local file from the template, then adds missing keys without overwriting values' {
        $template = Join-Path $TestDrive 'template.json'
        $config = Join-Path $TestDrive 'config.json'
        Set-Content -LiteralPath $template -Value '{"Tenants":{"test":{"TenantId":"","Environment":"Test"}},"Backup":{"MaxFileNameLength":60}}'
        $first = Import-IbrConfiguration -ConfigPath $config -TemplatePath $template
        $first.Backup.MaxFileNameLength | Should -Be 60

        Set-Content -LiteralPath $config -Value '{"Tenants":{"lab":{"TenantId":"keep-me"}},"Backup":{"MaxFileNameLength":40}}'
        Set-Content -LiteralPath $template -Value '{"Tenants":{"test":{"TenantId":"","Environment":"Test","ClientId":""}},"Backup":{"MaxFileNameLength":60,"WriteContentFiles":true}}'
        $merged = Import-IbrConfiguration -ConfigPath $config -TemplatePath $template
        $merged.Backup.MaxFileNameLength | Should -Be 40
        $merged.Backup.WriteContentFiles | Should -BeTrue
        $merged.Tenants.lab.TenantId | Should -Be 'keep-me'
        $merged.Tenants.lab.Environment | Should -Be 'Test'
        $merged.Tenants.PSObject.Properties['test'] | Should -BeNullOrEmpty
    }
}

Describe 'Tenant profiles' {
    BeforeAll {
        function New-Config([hashtable]$Settings) { [pscustomobject]@{ Tenants = [pscustomobject]@{ lab = [pscustomobject]$Settings } } }
        $script:TenantGuid = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    }

    It 'accepts a delegated profile and keeps its environment' {
        $tenantProfile = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Environment = 'Test' }) -Tenant 'lab'
        $tenantProfile.Environment | Should -Be 'Test'
        $tenantProfile.TenantIdKind | Should -Be 'Guid'
    }

    It 'treats a profile without Environment as Production' {
        (Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated' }) -Tenant 'lab').Environment | Should -Be 'Production'
    }

    It 'rejects <Case>' -ForEach @(
        @{ Case = 'an empty TenantId'; Settings = @{ TenantId = ''; AuthMode = 'Delegated' } }
        @{ Case = 'a placeholder TenantId'; Settings = @{ TenantId = '00000000-0000-0000-0000-000000000000'; AuthMode = 'Delegated' } }
        @{ Case = 'a documentation domain'; Settings = @{ TenantId = 'contoso.onmicrosoft.com'; AuthMode = 'Delegated' } }
        @{ Case = 'an unknown AuthMode'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Secret' } }
        @{ Case = 'a certificate profile without thumbprint'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Certificate'; ClientId = '7c2e9b14-5a3d-4f8e-b6c1-0d9a8e7f6b53' } }
        @{ Case = 'Browser sign-in without ClientId'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; DelegatedSignIn = 'Browser' } }
        @{ Case = 'an unknown Environment'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; Environment = 'Lab' } }
    ) {
        { Get-IbrTenantProfile -Config (New-Config $Settings) -Tenant 'lab' } | Should -Throw '*Configuration error*'
    }
}

Describe 'Logging' {
    It 'prefixes every line with a timestamp and the level' {
        $lines = Format-IbrLogLines -Message "one`ntwo" -Level WARN -Timestamp ([datetime]'2026-12-18T10:11:12')
        $lines | Should -Be @('2026-12-18 10:11:12 [WARN] one', '2026-12-18 10:11:12 [WARN] two')
    }
}
