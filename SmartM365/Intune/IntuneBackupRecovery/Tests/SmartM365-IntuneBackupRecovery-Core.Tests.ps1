#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for SmartM365.IntuneBackupRecovery.Core.psm1.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Core.psm1') -Force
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

    It 'defaults to BackupAndRestore without required encryption' {
        $tenantProfile = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Environment = 'Test' }) -Tenant 'lab'
        $tenantProfile.Usage | Should -Be 'BackupAndRestore'
        $tenantProfile.RequireEncryption | Should -BeFalse
        Test-IbrTenantProfileWritable -TenantProfile $tenantProfile | Should -BeNullOrEmpty
    }

    It 'never lets a BackupOnly or certificate profile be written' {
        $source = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Usage = 'BackupOnly'; RequireEncryption = $true }) -Tenant 'lab'
        $source.Usage | Should -Be 'BackupOnly'
        $source.RequireEncryption | Should -BeTrue
        Test-IbrTenantProfileWritable -TenantProfile $source | Should -BeLike '*BackupOnly*'
        $certificate = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Certificate'; ClientId = '7c2e9b14-5a3d-4f8e-b6c1-0d9a8e7f6b53'; CertificateThumbprint = ('AB' * 20) }) -Tenant 'lab'
        Test-IbrTenantProfileWritable -TenantProfile $certificate | Should -BeLike '*read only*'
    }

    It 'signs in interactively without the app registration and keeps every other rule' {
        $app = @{ TenantId = $script:TenantGuid; AuthMode = 'Certificate'; ClientId = '7c2e9b14-5a3d-4f8e-b6c1-0d9a8e7f6b53'; CertificateThumbprint = ('AB' * 20); RequireEncryption = $true }
        $profileApp = Get-IbrTenantProfile -Config (New-Config $app) -Tenant 'lab'
        $interactive = ConvertTo-IbrInteractiveProfile -TenantProfile $profileApp
        @($interactive.AuthMode, $interactive.DelegatedSignIn, $interactive.ClientId, $interactive.CertificateThumbprint) | Should -Be @('Delegated', 'Wam', '', '')
        foreach ($name in 'Name', 'TenantId', 'TenantIdKind', 'Environment', 'Usage', 'RequireEncryption', 'BackupEncryption') { $interactive.$name | Should -Be $profileApp.$name -Because $name }
        $interactive.Environment | Should -Be 'Production'
        Test-IbrTenantProfileEncryptionRequired -TenantProfile $interactive | Should -BeTrue
        Test-IbrTenantProfileWritable -TenantProfile $interactive | Should -BeNullOrEmpty
        $profileApp.AuthMode | Should -Be 'Certificate' -Because 'the profile itself does not change'
        $backupOnly = Get-IbrTenantProfile -Config (New-Config ($app + @{ Usage = 'BackupOnly' })) -Tenant 'lab'
        Test-IbrTenantProfileWritable -TenantProfile (ConvertTo-IbrInteractiveProfile -TenantProfile $backupOnly) | Should -BeLike '*BackupOnly*'
        $optIn = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Certificate'; ClientId = $app.ClientId; CertificateThumbprint = $app.CertificateThumbprint; Environment = 'Test'; AllowCertificateWrite = $true }) -Tenant 'lab'
        (ConvertTo-IbrInteractiveProfile -TenantProfile $optIn).AllowCertificateWrite | Should -BeFalse
    }

    It 'treats a profile without Environment as Production' {
        (Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated' }) -Tenant 'lab').Environment | Should -Be 'Production'
    }

    It 'encrypts a Production profile by default, and forbids None only with RequireEncryption' {
        $production = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Environment = 'Production'; RequireEncryption = $false }) -Tenant 'lab'
        Test-IbrTenantProfileEncryptionRequired -TenantProfile $production | Should -BeFalse
        (Resolve-IbrBackupEncryption -Config $null -TenantProfile $production).Kind | Should -Be 'Password'
        $strict = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Environment = 'Production'; RequireEncryption = $true }) -Tenant 'lab'
        Test-IbrTenantProfileEncryptionRequired -TenantProfile $strict | Should -BeTrue
        { Resolve-IbrBackupEncryption -Config $null -TenantProfile $strict -Requested 'None' } | Should -Throw '*requires encrypted backups*'
        { Assert-IbrUnencryptedBackup -TenantProfile $strict -Accepted } | Should -Throw '*requires encrypted backups*'
    }

    It 'resolves the backup encryption: request, profile, configuration, then None' {
        $config = [pscustomobject]@{ Backup = [pscustomobject]@{ Encryption = 'Certificate' } }
        $test = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Environment = 'Test' }) -Tenant 'lab'
        (Resolve-IbrBackupEncryption -Config $null -TenantProfile $test).Kind | Should -Be 'None'
        (Resolve-IbrBackupEncryption -Config $config -TenantProfile $test).Kind | Should -Be 'Certificate'
        $quiet = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Environment = 'Test'; BackupEncryption = 'None' }) -Tenant 'lab'
        (Resolve-IbrBackupEncryption -Config $config -TenantProfile $quiet).Kind | Should -Be 'None'
        (Resolve-IbrBackupEncryption -Config $config -TenantProfile $quiet -Requested 'Password').Kind | Should -Be 'Password'
    }

    It 'gives None to a Production backup only when it is asked, and only once the risks are accepted' {
        $production = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Environment = 'Production' }) -Tenant 'lab'
        $resolved = Resolve-IbrBackupEncryption -Config ([pscustomobject]@{ Backup = [pscustomobject]@{ Encryption = 'None' } }) -TenantProfile $production
        $resolved.Kind | Should -Be 'Password'
        $resolved.Source | Should -Be 'Required'
        (Resolve-IbrBackupEncryption -Config $null -TenantProfile $production -Requested 'None').Kind | Should -Be 'None'
        { Assert-IbrUnencryptedBackup -TenantProfile $production } | Should -Throw '*-AcceptUnencryptedBackup*Anyone who can open*'
        { Assert-IbrUnencryptedBackup -TenantProfile ([pscustomobject]@{ Name = 'x' }) } | Should -Throw '*-AcceptUnencryptedBackup*' -Because 'a profile without an environment counts as Production'
        { Assert-IbrUnencryptedBackup -TenantProfile $production -Accepted } | Should -Not -Throw
        $chosen = Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Environment = 'Production'; BackupEncryption = 'None' }) -Tenant 'lab'
        (Resolve-IbrBackupEncryption -Config $null -TenantProfile $chosen).Kind | Should -Be 'None'
        { Assert-IbrUnencryptedBackup -TenantProfile (Get-IbrTenantProfile -Config (New-Config @{ TenantId = $script:TenantGuid; AuthMode = 'Delegated'; Environment = 'Test' }) -Tenant 'lab') } | Should -Not -Throw
    }

    It 'puts every folder in Documents by default, and keeps the folders of an existing configuration' {
        $template = Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'SmartM365-IntuneBackupRecovery.config.json.template'
        $paths = (Get-Content -LiteralPath $template -Raw | ConvertFrom-Json).Paths
        $documents = [Environment]::GetFolderPath('MyDocuments')
        foreach ($name in @{ BackupRoot = 'Backups'; RunRoot = 'Runs'; PackageStore = 'Packages'; LogDirectory = 'Logs' }.GetEnumerator()) {
            Resolve-IbrPath -Path $paths.($name.Key) -BaseDirectory 'C:\Tool' | Should -Be (Join-Path $documents ('SmartM365\IntuneBackupRecovery\' + $name.Value))
        }
        $own = Join-Path $TestDrive 'own-config.json'
        [IO.File]::WriteAllText($own, '{ "Paths": { "BackupRoot": "D:\\Mine", "RunRoot": "D:\\Runs" } }')
        $config = Import-IbrConfiguration -ConfigPath $own -TemplatePath $template
        $config.Paths.BackupRoot | Should -Be 'D:\Mine'
        $config.Paths.RunRoot | Should -Be 'D:\Runs'
    }

    It 'rejects <Case>' -ForEach @(
        @{ Case = 'an empty TenantId'; Settings = @{ TenantId = ''; AuthMode = 'Delegated' } }
        @{ Case = 'a placeholder TenantId'; Settings = @{ TenantId = '00000000-0000-0000-0000-000000000000'; AuthMode = 'Delegated' } }
        @{ Case = 'a documentation domain'; Settings = @{ TenantId = 'contoso.onmicrosoft.com'; AuthMode = 'Delegated' } }
        @{ Case = 'an unknown AuthMode'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Secret' } }
        @{ Case = 'a certificate profile without thumbprint'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Certificate'; ClientId = '7c2e9b14-5a3d-4f8e-b6c1-0d9a8e7f6b53' } }
        @{ Case = 'Browser sign-in without ClientId'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; DelegatedSignIn = 'Browser' } }
        @{ Case = 'an unknown Environment'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; Environment = 'Lab' } }
        @{ Case = 'an unknown Usage'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; Usage = 'RestoreOnly' } }
        @{ Case = 'a RequireEncryption that is not a boolean'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; RequireEncryption = 'yes' } }
        @{ Case = 'an unknown BackupEncryption'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; Environment = 'Test'; BackupEncryption = 'Zip' } }
        @{ Case = 'BackupEncryption None with RequireEncryption'; Settings = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; Environment = 'Production'; RequireEncryption = $true; BackupEncryption = 'None' } }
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCD/VLqLjDUs1bhB
# VQRcMJzk5npCDQIyD46gy9zV6YOX3aCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIMQVmujh2+htiJfawH2lSVyqEIoRsgZM7NWZrqthCBD0MA0GCSqG
# SIb3DQEBAQUABIIBgDuNwN2AlXIT32KcUiZWriSyYgUIXVF/XQsH+y7QsbapIR+j
# eKZVO80oBZOYWIJx2CE5hku6dGXfjmDmfAGEenq36Nyc0mo3kVEF2pFSgtCMkNFJ
# VnFrvN/2dXFTexzC+KMF9iQUA1wffPC948SUl2byxvdOHUFVtWgJCBk/HPu0whCu
# zGlXLvZX2U95+09J8h5UhfMiUWXLCSGu5h7jSMiPB6NGOJ7hegneRwqpxdG3GL4p
# hiRqJNJ7ZiSo7rimnCyTafigYIIsbEJNiBojvgYDD2oR0zRjQ8dLBLbypA1CBPF7
# iP7a9siJcD3D9yzhW51D5cyFstU5WYM7/ta4cVxOuuR74a8F3w1dDOlwKZUFrFdS
# jexiiKw0e2xMLdXi7xh5kxPyjHdWeiVkMiRtQRkb4TJ+u8X2l9ZIJ5YtUtC1RI5c
# NoC4i5A6HtGeHsz3fO+pBoOmJnXU7I0Pvp2yj40sDl1bIieEmxZ2c39IYbzinK0M
# pCgdnjZilrGE5iVJ3KGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTBaMC8GCSqGSIb3DQEJBDEiBCDVnYAM5lKv0OuM4QayY0drZB93WUL3Hw+VlucH
# 6SQrRzANBgkqhkiG9w0BAQEFAASCAgBDky3DFRy9Map1qy03heHuXgjsnx/AAsSr
# 2vxFZWeyYSs1BT2jzGKFix8x6Mg906vUKj5A8Ivsia0v23awsK4DEolN24T+PY8z
# w9pvxqQbKDieMoPjjltWmn1UjW/pJgHrWMxPkARRdz1SChspVW7dzoCDAU1pwtzG
# YMypCVKdxI6JjAFWYVQghbdz9j8FL07LSbIkWJQ4AuC//jak/G2FEu/bkBMDmoiD
# K148BEivGflwdGQaqN5uGePnBOhx1da6nTXxbUav7q04L7n8sxlI1ukJPbShpdqe
# hk8h49ViN1GH3Cs2DRjlo0gD1HuoiI7LmSlub3rl0+lJa7hDbk2cyUoICRsasqLi
# mrCOE18TSDLIyJPrsreWspMVPuP4DVhDQtDa1Qj6u+VgZ1B7Xy4tqEEc4NbVziXf
# HJQ69vBKBKa7rAfKtd7upKVr6p5/eZr9tCh0grdFOBpnYDDmKKE4k6NfR41E2nXh
# Avoq9cECQe0nMu4jGuaMsCnU0ObrRJEh+Rd9OBlVOjkSgRl77oMa+yl7kflBLY2x
# FP1lVRHpikJWI7A+FFdXt1XkFRLhzk4qA3uwD7j3eqMicXxI0K0FGpZzzA+6grHD
# yrkCngMVpob4hviU60nTnP69Q5Zl/wa8eapFqxIW+DEc2nIwEF52oRZxi/3RVRJZ
# X5H2qf1E/A==
# SIG # End signature block
