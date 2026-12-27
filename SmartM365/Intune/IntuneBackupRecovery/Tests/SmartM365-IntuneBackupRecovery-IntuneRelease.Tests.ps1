#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the Intune service release metadata: manifest fields, manual entry (CLI,
    profile, GUI), Unknown by default, integrity checks and the non-blocking comparison of a
    restore. No documented Graph API returns the release: no request is sent for it.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:FilterType = @($script:Catalog.types | Where-Object key -eq 'AssignmentFilter')[0]
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:When = [datetime]::new(2026, 12, 20, 9, 0, 0, [DateTimeKind]::Utc)
    function New-Backup($Release, [string]$Folder) {
        $arguments = @{ Catalog = $script:Catalog; Types = @($script:FilterType); BackupRoot = (Join-Path $TestDrive $Folder); TenantId = $script:SourceTenant; Timestamp = $script:When }
        if ($null -ne $Release) { $arguments['IntuneServiceRelease'] = $Release }
        return Invoke-IbrBackup @arguments
    }
    function New-Plan([string]$BackupPath, $TargetRelease) {
        $source = Import-IbrRestoreSource -Path $BackupPath -Catalog $script:Catalog
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:FilterType)
        $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant
        $arguments = @{ Source = $source; Catalog = $script:Catalog; Map = $map; Mode = 'MissingOnly'; TargetEnvironment = 'Test'; AllowUnvalidatedTypes = $true; Timestamp = $script:When }
        if ($null -ne $TargetRelease) { $arguments['TargetIntuneServiceRelease'] = $TargetRelease }
        return [pscustomobject]@{ Plan = (New-IbrRestorePlan @arguments); Source = $source; Map = $map }
    }
    function Get-Profile([hashtable]$Extra) {
        $tenant = [ordered]@{ TenantId = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'; AuthMode = 'Delegated'; Environment = 'Test'; BackupEncryption = 'None' }
        foreach ($key in $Extra.Keys) { $tenant[$key] = $Extra[$key] }
        $config = [pscustomobject]@{ Tenants = [pscustomobject]@{ lab = [pscustomobject]$tenant } }
        return Get-IbrTenantProfile -Config $config -Tenant lab
    }
    Initialize-IbrFakeWritableGraph
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Intune service release values' {
    It 'is Unknown with no value, no source and no date when nothing is entered' {
        $value = New-IbrIntuneServiceRelease -Release ''
        $value.intuneServiceRelease | Should -BeNullOrEmpty
        $value.intuneServiceReleaseSource | Should -Be 'Unknown'
        $value.intuneServiceReleaseDetectedAtUtc | Should -BeNullOrEmpty
        $value.intuneServiceReleaseStatus | Should -Be 'Unknown'
        @(Test-IbrIntuneServiceRelease -InputObject $value).Count | Should -Be 0
    }

    It 'keeps a manual value with its source and the UTC date it was taken' {
        $value = New-IbrIntuneServiceRelease -Release ' 2611 ' -Source Manual -DetectedAtUtc $script:When
        $value.intuneServiceRelease | Should -Be '2611'
        $value.intuneServiceReleaseSource | Should -Be 'Manual'
        $value.intuneServiceReleaseDetectedAtUtc | Should -Be '2026-12-20T09:00:00Z'
        $value.intuneServiceReleaseStatus | Should -Be 'Available'
        @(Test-IbrIntuneServiceRelease -InputObject $value).Count | Should -Be 0
    }

    It 'rejects a value that is not 4 digits: <value>' -ForEach @(@{ value = '26.11' }, @{ value = '261' }, @{ value = '26111' }, @{ value = 'abcd' }) {
        { New-IbrIntuneServiceRelease -Release $value } | Should -Throw '*4 digits*'
    }

    It 'finds inconsistent metadata' {
        @(Test-IbrIntuneServiceRelease -InputObject $null) | Should -Be @('Intune service release metadata is missing.')
        @(Test-IbrIntuneServiceRelease -InputObject ([pscustomobject]@{ intuneServiceRelease = '2611' })).Count | Should -Be 3
        $available = [pscustomobject]@{ intuneServiceRelease = $null; intuneServiceReleaseSource = 'Manual'; intuneServiceReleaseDetectedAtUtc = '2026-12-20T09:00:00Z'; intuneServiceReleaseStatus = 'Available' }
        @(Test-IbrIntuneServiceRelease -InputObject $available) | Should -Contain 'intuneServiceRelease must have 4 digits when its status is Available.'
        $unknown = [pscustomobject]@{ intuneServiceRelease = '2611'; intuneServiceReleaseSource = 'Unknown'; intuneServiceReleaseDetectedAtUtc = $null; intuneServiceReleaseStatus = 'Unknown' }
        @(Test-IbrIntuneServiceRelease -InputObject $unknown).Count | Should -Be 1
        $badSource = [pscustomobject]@{ intuneServiceRelease = '2611'; intuneServiceReleaseSource = 'Portal'; intuneServiceReleaseDetectedAtUtc = '2026-12-20T09:00:00Z'; intuneServiceReleaseStatus = 'Available' }
        @(Test-IbrIntuneServiceRelease -InputObject $badSource) | Should -Contain "intuneServiceReleaseSource 'Portal' must be Graph, Manual or Unknown."
    }
}

Describe 'Where the release comes from' {
    It 'uses the value given now first, dated now' {
        $value = Resolve-IbrIntuneServiceRelease -Release '2612' -TenantProfile (Get-Profile @{ IntuneServiceRelease = '2611' }) -Now $script:When
        $value.intuneServiceRelease | Should -Be '2612'
        $value.intuneServiceReleaseSource | Should -Be 'Manual'
        $value.intuneServiceReleaseDetectedAtUtc | Should -Be '2026-12-20T09:00:00Z'
    }

    It 'uses the tenant profile value with the date it was checked' {
        $value = Resolve-IbrIntuneServiceRelease -TenantProfile (Get-Profile @{ IntuneServiceRelease = '2611'; IntuneServiceReleaseCheckedUtc = '2026-12-19' }) -Now $script:When
        $value.intuneServiceRelease | Should -Be '2611'
        $value.intuneServiceReleaseSource | Should -Be 'Manual'
        $value.intuneServiceReleaseDetectedAtUtc | Should -Be '2026-12-19T00:00:00Z'
    }

    It 'is Unknown without a value, and sends no Graph request for it' {
        $before = $script:IbrFakeStore.Requests.Count
        (Resolve-IbrIntuneServiceRelease -TenantProfile (Get-Profile @{})).intuneServiceReleaseStatus | Should -Be 'Unknown'
        $script:IbrFakeStore.Requests.Count | Should -Be $before
        Get-IbrIntuneServiceReleaseFromGraph | Should -BeNullOrEmpty
    }

    It 'takes a Graph value when the Graph reader returns one (none is documented today)' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Backup Get-IbrIntuneServiceReleaseFromGraph { New-IbrIntuneServiceRelease -Release '2611' -Source Graph -DetectedAtUtc ([datetime]::new(2026, 12, 20, 9, 0, 0, [DateTimeKind]::Utc)) }
        $value = Resolve-IbrIntuneServiceRelease -TenantProfile (Get-Profile @{})
        $value.intuneServiceReleaseSource | Should -Be 'Graph'
        $value.intuneServiceRelease | Should -Be '2611'
    }

    It 'rejects a bad profile value: <name>' -ForEach @(
        @{ name = 'not 4 digits'; extra = @{ IntuneServiceRelease = '26-11' }; message = '*IntuneServiceRelease must have 4 digits*' }
        @{ name = 'date without release'; extra = @{ IntuneServiceReleaseCheckedUtc = '2026-12-19' }; message = '*needs IntuneServiceRelease*' }
        @{ name = 'bad date'; extra = @{ IntuneServiceRelease = '2611'; IntuneServiceReleaseCheckedUtc = 'yesterday' }; message = '*must be a date*' }
    ) {
        { Get-Profile $extra } | Should -Throw $message
    }
}

Describe 'Manifest of a backup' {
    It 'writes the four fields as Unknown when no release is given' {
        $result = New-Backup $null 'unknown'
        $manifest = Read-IbrJsonFile -Path (Join-Path $result.Path 'manifest.json')
        $manifest.backupSchemaVersion | Should -Be 3
        $manifest.intuneServiceReleaseStatus | Should -Be 'Unknown'
        $manifest.intuneServiceReleaseSource | Should -Be 'Unknown'
        $manifest.PSObject.Properties['intuneServiceRelease'] | Should -Not -BeNullOrEmpty
        $manifest.intuneServiceRelease | Should -BeNullOrEmpty
        $manifest.intuneServiceReleaseDetectedAtUtc | Should -BeNullOrEmpty
        (Test-IbrBackupIntegrity -Path $result.Path).Valid | Should -BeTrue
    }

    It 'writes a given release and shows it in the backup list' {
        $result = New-Backup (New-IbrIntuneServiceRelease -Release '2611' -Source Manual -DetectedAtUtc $script:When) 'manual'
        $manifest = Read-IbrJsonFile -Path (Join-Path $result.Path 'manifest.json')
        $manifest.intuneServiceRelease | Should -Be '2611'
        $manifest.intuneServiceReleaseSource | Should -Be 'Manual'
        $manifest.intuneServiceReleaseDetectedAtUtc | Should -Be '2026-12-20T09:00:00Z'
        $manifest.intuneServiceReleaseStatus | Should -Be 'Available'
        (Test-IbrBackupIntegrity -Path $result.Path).Valid | Should -BeTrue
        @(Get-IbrBackupList -BackupRoot (Join-Path $TestDrive 'manual'))[0].IntuneRelease | Should -Be '2611'
    }

    It 'refuses inconsistent metadata before the backup starts' {
        $bad = [pscustomobject]@{ intuneServiceRelease = $null; intuneServiceReleaseSource = 'Manual'; intuneServiceReleaseDetectedAtUtc = '2026-12-20T09:00:00Z'; intuneServiceReleaseStatus = 'Available' }
        { New-Backup $bad 'bad' } | Should -Throw '*Intune service release*'
        Test-Path (Join-Path $TestDrive 'bad') | Should -BeFalse
    }

    It 'makes a backup invalid when its release metadata is changed by hand' {
        $result = New-Backup (New-IbrIntuneServiceRelease -Release '2611' -DetectedAtUtc $script:When) 'tampered'
        $path = Join-Path $result.Path 'manifest.json'
        $manifest = Read-IbrJsonFile -Path $path
        $manifest.intuneServiceRelease = $null
        Save-IbrJsonFile -Path $path -InputObject $manifest -Confirm:$false
        $check = Test-IbrBackupIntegrity -Path $result.Path
        $check.Valid | Should -BeFalse
        @($check.Errors) | Should -Contain 'Manifest: intuneServiceRelease must have 4 digits when its status is Available.'
    }

    It 'reads an older schema 2 manifest as Unknown in memory' {
        $manifest = [pscustomobject]@{ backupSchemaVersion = 2; secretsIncluded = $false; secretValues = 0; encryption = $null }
        Update-IbrBackupSchema -Manifest $manifest | Should -Be 2
        $manifest.backupSchemaVersion | Should -Be 3
        $manifest.intuneServiceReleaseStatus | Should -Be 'Unknown'
        @(Test-IbrIntuneServiceRelease -InputObject $manifest).Count | Should -Be 0
    }
}

Describe 'Restore comparison (warning, never a block)' {
    BeforeAll {
        $script:Backup2611 = (New-Backup (New-IbrIntuneServiceRelease -Release '2611' -DetectedAtUtc $script:When) 'compare').Path
        $script:BackupUnknown = (New-Backup $null 'compare-unknown').Path
    }

    It 'reports Same when both releases are equal' {
        $planned = New-Plan $script:Backup2611 (New-IbrIntuneServiceRelease -Release '2611')
        $planned.Plan.intuneServiceRelease.comparison | Should -Be 'Same'
    }

    It 'reports Different with a warning and keeps the same plan' {
        $different = New-Plan $script:Backup2611 (New-IbrIntuneServiceRelease -Release '2612')
        $same = New-Plan $script:Backup2611 (New-IbrIntuneServiceRelease -Release '2611')
        $check = $different.Plan.intuneServiceRelease
        $check.comparison | Should -Be 'Different'
        $check.source.release | Should -Be '2611'
        $check.target.release | Should -Be '2612'
        $check.message | Should -BeLike '*backup 2611, target 2612*not blocked*'
        @($different.Plan.items | ForEach-Object { '{0}|{1}' -f $_.key, $_.action }) | Should -Be @($same.Plan.items | ForEach-Object { '{0}|{1}' -f $_.key, $_.action })
        @($different.Plan.items | Where-Object action -eq 'Blocked').Count | Should -Be @($same.Plan.items | Where-Object action -eq 'Blocked').Count
    }

    It 'reports Unknown when either side is not known' {
        (New-Plan $script:BackupUnknown (New-IbrIntuneServiceRelease -Release '2611')).Plan.intuneServiceRelease.comparison | Should -Be 'Unknown'
        (New-Plan $script:Backup2611 $null).Plan.intuneServiceRelease.comparison | Should -Be 'Unknown'
    }

    It 'runs a restore with different releases and writes the warning in both reports' {
        Initialize-IbrFakeWritableGraph -Empty -Groups @()
        $planned = New-Plan $script:Backup2611 (New-IbrIntuneServiceRelease -Release '2612')
        @($planned.Plan.items | Where-Object action -eq 'Create').Count | Should -BeGreaterThan 0
        $run = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $planned.Source -Catalog $script:Catalog -Map $planned.Map -RunRoot (Join-Path $TestDrive 'runs') -Confirm:$false
        @($run.Report.items | Where-Object status -eq 'Succeeded').Count | Should -BeGreaterThan 0
        $run.Report.intuneServiceRelease.comparison | Should -Be 'Different'
        (Read-IbrJsonFile -Path (Join-Path $run.RunFolder 'report.json')).intuneServiceRelease.comparison | Should -Be 'Different'
        $html = Get-ChildItem -LiteralPath $run.RunFolder -Filter *.html | Select-Object -First 1
        [IO.File]::ReadAllText($html.FullName) | Should -BeLike '*release-warning*backup 2611, target 2612*'
    }

    It 'sends no write in WhatIf with different releases' {
        Initialize-IbrFakeWritableGraph -Empty -Groups @()
        $planned = New-Plan $script:Backup2611 (New-IbrIntuneServiceRelease -Release '2612')
        $null = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $planned.Source -Catalog $script:Catalog -Map $planned.Map -RunRoot (Join-Path $TestDrive 'runs-whatif') -WhatIf
        $script:IbrFakeStore.Writes.Count | Should -Be 0
    }
}

Describe 'Entry points' {
    It 'has the optional fields in the GUI and the parameter in the command line' {
        $gui = [IO.File]::ReadAllText((Join-Path $script:AppRoot 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1'))
        foreach ($name in @('IntuneReleaseBox', 'TargetIntuneReleaseBox')) { $gui | Should -Match ('x:Name="{0}"' -f $name) }
        $gui | Should -Match 'Binding="\{Binding IntuneRelease\}"'
        $cli = (Get-Command (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.ps1')).Parameters
        $cli.ContainsKey('IntuneServiceRelease') | Should -BeTrue
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA1D375NrkUPPEK
# fH++qhQAU6opjCzoqRXx7u9jkeI0qKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDAuU2fM6P0YG1zfDV6yiw9gDnn3gvcOG8woHY6JOZtvMA0GCSqG
# SIb3DQEBAQUABIIBgHV13+1RA3sBpRfW+7d57rNFmjISHpwUPGc748A0Gn5wkrwg
# 3preBZehTbo2YQdf9DHH72txQXi+cdWTuJjnkag2eqSIg084BtV/cgT3jsO66fT4
# xXzsD55kXGzaU6CRX6xeN3+cOXWRD/7aeRBmHsue/LZ7BCvegEV3l315Qim9AnTY
# ONEizKH0lALqgf86pZkg+NKccRRJFCqbnOWBwzDwJCGbi3DXWH5eBofAhk5Txz65
# g44SEF+GsiwhsCfHtn9GEV9PUaSlxnO1zN27Pc0FLjDjvofrLzS0c9U6IgJhlwGE
# swcrgGKFzAsyKMgmyb6tIGwX6Dujrdb+yJNeJ33vy/aaptLUVYpSt3MYE+7SM0OY
# 8KXHQg6cjhOzR6uVY6NhL+uz74HJTwoeBCZmXCPHzRzre0lI1nXD0UM+/o148/sT
# WnwXc1oz7zfCFlzwJxjVh5qmLLDnZG8Efg6UVHwV5lIiTZk75hgyxZIo9TDsUHjz
# fbgoZmulMtF24cHRkKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTJaMC8GCSqGSIb3DQEJBDEiBCDReAkakuqoo1KhtU8fkr0L38tQ3EALN7LrBdiO
# pgBKqzANBgkqhkiG9w0BAQEFAASCAgB+x8xSuABjbWyT81lCw2QwbOV31o5Z81e9
# cOE9Et8lelqWXBq1mEv/i1n/RGBFmNt6r44QJWBWV4TvbUfAXOSvLkh9Pxn3kXs4
# hJzRzr1b+TeE9e1WP5Cu43MovGDwJXeM9pK7knLahshObYJexLXaBODQaSbRbHM9
# j5FokGKjvpAhU5ZNsT5MoGvPcL4VJcB/6hC32YZNuGI/D4lta8rmTl1JXY+gOKSL
# vc2+q8d0CKU8xzPZNazkAcdwKgxoPP7TtQv8mCjoPzHBKxPlMw3xacWbm+9TGEa5
# F/PjaIqI5bA7TMNRUX9xGjIECZQRpbYL9B+7kpEGSiLpAWAJTt1+AvKxxaG45HDt
# OUVg+lNEIOBp7XhBxEyOgiI4Z4WXc0ZIY5VjXPfMALpIv3rgfbCrRbeKsR/NFKeB
# 5NfcfgWr6nNNhFyaCRB82z4gMsza7Vmc2K3B6ui14axVHIcAsHgqCnNPPchaeEhj
# j+nexrafHvXoUL7MKcHpr0r41/7HLduiPLGUP2CbyOdx7f/0yr9eLMUVkpMr5vGt
# p8NEl0BRIi40KalqClYLnpvRr+3XHa7syWiTcHDaaKjIWBSmnShZGkM8wrMv57+R
# rXz9N2UbRGfSGGAxNCpaSG1vugwWRWxswOLT/wDwNpcTsBq+DGdhTqv5DhFeNdKo
# /KXdCD/l3Q==
# SIG # End signature block
