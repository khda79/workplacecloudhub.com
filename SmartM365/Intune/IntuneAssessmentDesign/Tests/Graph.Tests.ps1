#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    function New-HttpError { param([int]$Status) $e = [InvalidOperationException]::new('secret value in the message'); $e.Data['StatusCode'] = $Status; return $e }
}
AfterAll { Set-IadGraphTransport -Transport $null; Set-IadGraphReadPath -Path @() }

Describe 'Requests' {
    BeforeEach { Clear-IadGraphJournal; Set-IadGraphReadPath -Path '/deviceManagement/intents' }
    It 'the reading function has no method and no body parameter' { $p = (Get-Command Invoke-IadGraphGet).Parameters.Keys; $p | Should -Not -Contain 'Method'; $p | Should -Not -Contain 'Body' }
    It 'refuses <Uri> before sending' -ForEach @(
        @{ Uri = 'https://example.com/beta/deviceManagement/intents' }, @{ Uri = 'http://graph.microsoft.com/beta/deviceManagement/intents' }, @{ Uri = 'https://graph.microsoft.com:8443/beta/deviceManagement/intents' }
        @{ Uri = 'https://user@graph.microsoft.com/beta/deviceManagement/intents' }, @{ Uri = '/deviceManagement/managedDevices' }, @{ Uri = '/deviceManagement/intentsOther' }, @{ Uri = '/deviceManagement/intents/../managedDevices' }
        @{ Uri = '/deviceManagement/intents/%2e%2e/managedDevices' }, @{ Uri = '/deviceManagement/intents/1/getOmaSettingPlainTextValue' }, @{ Uri = 'https://graph.microsoft.com/other/deviceManagement/intents' }
    ) { $script:sent = 0; Set-IadGraphTransport { $script:sent++; '{}' }; { Invoke-IadGraphGet -Path $Uri } | Should -Throw '*Nothing was sent*'; $sent | Should -Be 0; (Get-IadGraphJournal).Count | Should -Be 0 }
    It 'refuses everything without a list of paths' { Set-IadGraphReadPath -Path @(); Set-IadGraphTransport { '{}' }; { Invoke-IadGraphGet -Path '/deviceManagement/intents' } | Should -Throw }
    It 'reads every page and journals only GET, without query' {
        Set-IadGraphTransport { param($u) if ($u -match 'skip') { '{"value":[{"id":"3"}]}' } else { '{"value":[{"id":"1"},{"id":"2"}],"@odata.nextLink":"https://graph.microsoft.com/beta/deviceManagement/intents?$skip=2"}' } }
        (Get-IadGraphCollection -Path '/deviceManagement/intents').id | Should -Be '1', '2', '3'
        (Get-IadGraphJournal).method | Should -Be 'GET', 'GET'; (Get-IadGraphJournal).path | Should -Not -Match 'skip'
    }
    It 'refuses a next page on another server' { Set-IadGraphTransport { '{"value":[],"@odata.nextLink":"https://example.com/beta/deviceManagement/intents"}' }; { Get-IadGraphCollection -Path '/deviceManagement/intents' } | Should -Throw '*refused*' }
    It 'a success without content is an empty list, but not after a first page' { Set-IadGraphTransport { '' }; (Get-IadGraphCollection -Path '/deviceManagement/intents').Count | Should -Be 0; Set-IadGraphTransport { param($u) if ($u -match 'skip') { '' } else { '{"value":[],"@odata.nextLink":"https://graph.microsoft.com/beta/deviceManagement/intents?$skip=2"}' } }; { Get-IadGraphCollection -Path '/deviceManagement/intents' } | Should -Throw }
    It 'stops when a page comes twice' { Set-IadGraphTransport { '{"value":[],"@odata.nextLink":"https://graph.microsoft.com/beta/deviceManagement/intents?a"}' }; { Get-IadGraphCollection -Path '/deviceManagement/intents' } | Should -Throw '*twice*' }
    It 'retries 429, not 403, and never shows the message of Graph' {
        $script:n = 0; Set-IadGraphTransport { $script:n++; if ($script:n -lt 3) { throw (New-HttpError 429) }; '{"id":"1"}' } -SleepMultiplier 0
        (Invoke-IadGraphGet -Path '/deviceManagement/intents/1').id | Should -Be '1'; $script:n | Should -Be 3
        $script:n = 0; Set-IadGraphTransport { $script:n++; throw (New-HttpError 403) } -SleepMultiplier 0
        $e = $null; try { Invoke-IadGraphGet -Path '/deviceManagement/intents/1' } catch { $e = $_ }
        $script:n | Should -Be 1; Get-IadGraphStatus $e | Should -Be 403; $e.Exception.Message | Should -Not -Match 'secret value'
    }
}
Describe 'Rights' {
    It 'finds the rights that can write' { (Get-IadGraphWriteRight -Scope 'Group.Read.All', 'DeviceManagementApps.ReadWrite.All', 'DeviceManagementManagedDevices.PrivilegedOperations.All', 'Mail.Send').Count | Should -Be 3; (Get-IadGraphWriteRight -Scope 'Group.Read.All').Count | Should -Be 0; (Get-IadGraphWriteRight -Scope $null).Count | Should -Be 0 }
    It 'never asks for a write permission' { { Connect-IadGraph -TenantProfile ([pscustomobject]@{ Name = 'x' }) -Scope 'Group.ReadWrite.All' } | Should -Throw '*refused*' }
}
Describe 'Configuration' {
    BeforeEach { $config = Join-Path $TestDrive "$([guid]::NewGuid()).json"; $source = Join-Path $TestDrive 'source.json'; '{"Tenants":{"a":{"TenantId":"t","AuthMode":"Certificate","ClientId":"c","CertificateThumbprint":"x","Environment":"Test","Usage":"BackupAndRestore","AllowCertificateWrite":true},"b":{"TenantId":"t"}}}' | Set-Content $source }
    It 'is created without profile' { @((Get-IadConfiguration -Path $config).tenants.PSObject.Properties).Count | Should -Be 0 }
    It 'copies profiles once, without any write setting' {
        (Import-IadTenantProfile -SourcePath $source -Path $config) | Should -Be 'a', 'b'
        Get-Content $config -Raw | Should -Not -Match 'Usage|Write|source'
        Remove-Item $source; (Get-IadTenantProfile -Name a -Path $config).Environment | Should -Be 'Test'
    }
    It 'treats an unknown environment as production' { [void](Import-IadTenantProfile -SourcePath $source -Path $config -Name b); $p = Get-IadTenantProfile -Name b -Path $config; $p.Environment | Should -Be 'Production'; $p.RequireEncryption | Should -BeTrue }
    It 'does not replace a profile without -Force' { [void](Import-IadTenantProfile -SourcePath $source -Path $config -Name a); (Import-IadTenantProfile -SourcePath $source -Path $config -Name a).Count | Should -Be 0 }
}
