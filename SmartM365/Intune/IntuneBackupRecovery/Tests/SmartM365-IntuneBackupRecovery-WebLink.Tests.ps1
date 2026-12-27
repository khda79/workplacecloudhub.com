#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the create-only rule of web links (AppWithoutContent, webApp): appUrl is
    sent on create and never in an update (Intune answers "The property 'AppUrl' cannot be
    patched"); a different URL is reported as needing a new object, never recreated.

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
    $script:AppType = @($script:Catalog.types | Where-Object key -eq 'AppWithoutContent')[0]
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:AppsKey = 'beta /deviceAppManagement/mobileApps'
    $script:WebId = 'c0000026-0000-4000-8000-00000000a026'
    $script:Url = 'https://contoso.example/portal'

    function Initialize-WebTenant {
        Initialize-IbrFakeWritableGraph -Empty -Groups @() -Mutate {
            param($store)
            $store.Collections[$script:AppsKey] = [ordered]@{}
            $store.Collections[$script:AppsKey][$script:WebId] = [ordered]@{
                '@odata.type' = '#microsoft.graph.webApp'; id = $script:WebId; displayName = 'Contoso web link'; description = 'Fictitious web link.'
                publisher = 'Contoso'; appUrl = $script:Url; useManagedBrowser = $false; isFeatured = $false; roleScopeTagIds = @('0')
                publishingState = 'published'; isAssigned = $false; createdDateTime = '2026-12-18T09:00:00Z'; lastModifiedDateTime = '2026-12-18T09:00:00Z'
            }
        }
    }
    function Get-WebSource([scriptblock]$Change) {
        $source = Import-IbrRestoreSource -Path $script:BackupPath -Catalog $script:Catalog
        $item = @($source.Items | Where-Object { $_.TypeKey -eq 'AppWithoutContent' })[0]
        if ($Change) { & $Change $item.Envelope.object }
        return $source
    }
    function New-WebPlan($Source, [string]$Mode = 'MissingAndUpdate') {
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:AppType)
        $map = New-IbrReferenceMap -Source $Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant
        $plan = New-IbrRestorePlan -Source $Source -Catalog $script:Catalog -Map $map -Mode $Mode -TargetEnvironment Test -AllowUnvalidatedTypes
        return [pscustomobject]@{ Plan = $plan; Map = $map }
    }
    function Invoke-WebRun($Planned, $Source) {
        $preview = @(Get-IbrPlanChangePreview -Plan $Planned.Plan -Source $Source -Map $Planned.Map)
        $writes = Get-IbrPlanWritePattern -Plan $Planned.Plan -Source $Source -Preview $preview
        $allowed = @($writes.Allowed); if ($allowed.Count -eq 0) { $allowed = @('^$') }
        $before = $script:IbrFakeStore.Writes.Count
        Set-IbrGraphWritePolicy -AllowedPattern $allowed -CreatePattern $writes.Create -Confirm:$false
        try { $run = Invoke-IbrRestorePlan -Plan $Planned.Plan -Source $Source -Catalog $script:Catalog -Map $Planned.Map -RunRoot (Join-Path $TestDrive 'runs') -Confirm:$false; $tripped = (Get-IbrGraphWritePolicyState).Tripped }
        finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
        return [pscustomobject]@{ Preview = $preview; Run = $run; Item = @($run.Report.items)[0]; Tripped = $tripped; Writes = @($script:IbrFakeStore.Writes | Select-Object -Skip $before) }
    }

    Initialize-WebTenant
    $script:BackupPath = (Invoke-IbrBackup -Catalog $script:Catalog -Types @($script:AppType) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 20, 9, 0, 0, [DateTimeKind]::Utc))).Path
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Web link: appUrl is create-only' {
    BeforeEach { Initialize-WebTenant }

    It 'declares the rules in the catalog: webApp appUrl, iosStoreApp appStoreUrl and windowsMicrosoftEdgeApp channel, officeSuiteApp publisher, officeSuiteApp owner, officeSuiteApp developer, officeSuiteApp officePlatformArchitecture, nothing else' {
        $rules = @(Get-IbrObjectPropertyOrDefault $script:AppType.restore 'createOnly' @())
        @($rules | ForEach-Object { '{0} {1}' -f $_.odataType, $_.path }) | Should -Be @('#microsoft.graph.webApp appUrl', '#microsoft.graph.iosStoreApp appStoreUrl', '#microsoft.graph.windowsMicrosoftEdgeApp channel', '#microsoft.graph.officeSuiteApp publisher', '#microsoft.graph.officeSuiteApp owner', '#microsoft.graph.officeSuiteApp developer', '#microsoft.graph.officeSuiteApp officePlatformArchitecture')
        @(Test-IbrRestoreSpec -Type $script:AppType).Count | Should -Be 0
    }

    It 'keeps appUrl in a create body and leaves it out of an update body' {
        $object = [pscustomobject][ordered]@{ '@odata.type' = '#microsoft.graph.webApp'; displayName = 'Contoso web link'; appUrl = $script:Url; publisher = 'Contoso' }
        (ConvertTo-IbrWriteBody -InputObject $object -Type $script:AppType -Operation Create).appUrl | Should -Be $script:Url
        $update = ConvertTo-IbrWriteBody -InputObject $object -Type $script:AppType -Operation Update
        $update.PSObject.Properties['appUrl'] | Should -BeNullOrEmpty
        $update.displayName | Should -Be 'Contoso web link'
    }

    It 'sends the channel of a Microsoft Edge app on create, never in an update (rr-edge)' {
        $object = [pscustomobject][ordered]@{ '@odata.type' = '#microsoft.graph.windowsMicrosoftEdgeApp'; displayName = 'Contoso Edge'; channel = 'stable' }
        (ConvertTo-IbrWriteBody -InputObject $object -Type $script:AppType -Operation Create).channel | Should -Be 'stable'
        $update = ConvertTo-IbrWriteBody -InputObject $object -Type $script:AppType -Operation Update
        $update.PSObject.Properties['channel'] | Should -BeNullOrEmpty
        $update.displayName | Should -Be 'Contoso Edge'
    }

    It 'does not touch appUrl of other app types (the refusal was seen on webApp only)' {
        $object = [pscustomobject][ordered]@{ '@odata.type' = '#microsoft.graph.windowsWebApp'; displayName = 'Contoso Windows web link'; appUrl = $script:Url }
        (ConvertTo-IbrWriteBody -InputObject $object -Type $script:AppType -Operation Update).appUrl | Should -Be $script:Url
    }

    It 'keeps appStoreUrl of an iOS store app in a create body and leaves it out of an update body; other store apps are untouched' {
        $object = [pscustomobject][ordered]@{ '@odata.type' = '#microsoft.graph.iosStoreApp'; displayName = 'Contoso iOS app'; description = 'Changed'; bundleId = 'com.contoso.app'; appStoreUrl = $script:Url }
        (ConvertTo-IbrWriteBody -InputObject $object -Type $script:AppType -Operation Create).appStoreUrl | Should -Be $script:Url
        $update = ConvertTo-IbrWriteBody -InputObject $object -Type $script:AppType -Operation Update
        $update.PSObject.Properties['appStoreUrl'] | Should -BeNullOrEmpty
        $update.description | Should -Be 'Changed'
        $update.bundleId | Should -Be 'com.contoso.app' -Because 'only appStoreUrl was named in the refusal'
        $object.'@odata.type' = '#microsoft.graph.androidStoreApp'
        (ConvertTo-IbrWriteBody -InputObject $object -Type $script:AppType -Operation Update).appStoreUrl | Should -Be $script:Url
    }

    It 'sends no write when the backup and the target are identical' {
        $source = Get-WebSource
        $result = Invoke-WebRun (New-WebPlan $source) $source
        $result.Preview.status | Should -Be @('NoChange')
        $result.Writes.Count | Should -Be 0
        $result.Item.operations | Should -Contain 'UPDATE (already up to date)'
        @($result.Item.limitations).Count | Should -Be 0
    }

    It 'updates another property with a PATCH that has no appUrl' {
        $source = Get-WebSource { param($o) $o.description = 'Fictitious web link (changed).' }
        $result = Invoke-WebRun (New-WebPlan $source) $source
        $result.Tripped | Should -BeFalse
        @($result.Writes | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) | Should -Be @("PATCH /deviceAppManagement/mobileApps/$($script:WebId)")
        $body = $result.Writes[0].Body
        $body.Contains('appUrl') | Should -BeFalse
        $body['description'] | Should -Be 'Fictitious web link (changed).'
        $result.Item.validation.status | Should -Be 'Verified'
    }

    It 'reports a different URL as needing a new object and sends no write when nothing else differs' {
        $source = Get-WebSource { param($o) $o.appUrl = 'https://contoso.example/other' }
        $result = Invoke-WebRun (New-WebPlan $source) $source
        $result.Preview.status | Should -Be @('NoChange')
        @($result.Preview[0].limitations).Count | Should -Be 1
        $result.Preview[0].limitations[0] | Should -BeLike 'appUrl differs between the backup and the target*delete the object and create it again*never recreates it automatically.'
        $result.Writes.Count | Should -Be 0 -Because 'the object is never deleted or recreated to change its URL'
        @($result.Item.limitations | Where-Object { $_ -like 'appUrl differs*' }).Count | Should -Be 1
        $result.Item.validation.status | Should -Be 'Partial'
        $script:IbrFakeStore.Collections[$script:AppsKey][$script:WebId]['appUrl'] | Should -Be $script:Url
    }

    It 'updates the other properties, keeps the target URL and reports the difference' {
        $source = Get-WebSource { param($o) $o.appUrl = 'https://contoso.example/other'; $o.publisher = 'Contoso IT' }
        $result = Invoke-WebRun (New-WebPlan $source) $source
        $result.Tripped | Should -BeFalse
        @($result.Preview[0].objectChanges) | Should -Be @('publisher (Changed)')
        @($result.Writes | ForEach-Object { $_.Method }) | Should -Be @('PATCH')
        $result.Writes[0].Body.Contains('appUrl') | Should -BeFalse
        $result.Writes[0].Body['publisher'] | Should -Be 'Contoso IT'
        @($result.Writes | Where-Object { $_.Method -in @('POST', 'DELETE') }).Count | Should -Be 0
        $result.Item.status | Should -Be 'Succeeded'
        $result.Item.validation.status | Should -Be 'Partial'
        $script:IbrFakeStore.Collections[$script:AppsKey][$script:WebId]['appUrl'] | Should -Be $script:Url
    }

    It 'keeps appUrl when the web link is created' {
        Initialize-IbrFakeWritableGraph -Empty -Groups @()
        $source = Get-WebSource
        $result = Invoke-WebRun (New-WebPlan $source 'MissingOnly') $source
        $post = @($result.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Path -eq '/deviceAppManagement/mobileApps' })
        $post.Count | Should -Be 1
        $post[0].Body['appUrl'] | Should -Be $script:Url
        $result.Item.validation.status | Should -Be 'Verified'
    }

    It 'leaves appUrl out of the PATCH of an update rollback' {
        $source = Get-WebSource { param($o) $o.description = 'Fictitious web link (changed).' }
        $result = Invoke-WebRun (New-WebPlan $source) $source
        $before = $script:IbrFakeStore.Writes.Count
        $null = Invoke-IbrRestoreRollback -RunFolder $result.Run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        $writes = @($script:IbrFakeStore.Writes | Select-Object -Skip $before)
        @($writes | ForEach-Object { $_.Method }) | Should -Be @('PATCH')
        $writes[0].Body.Contains('appUrl') | Should -BeFalse
        $script:IbrFakeStore.Collections[$script:AppsKey][$script:WebId]['description'] | Should -Be 'Fictitious web link.'
    }

    It 'rejects a create-only rule on a nested path or without a reason' {
        $type = $script:AppType | ConvertTo-Json -Depth 30 | ConvertFrom-Json
        $type.restore.createOnly = @([pscustomobject]@{ odataType = '#microsoft.graph.webApp'; path = 'a.b'; reason = '' })
        $problems = @(Test-IbrRestoreSpec -Type $type)
        @($problems | Where-Object { $_ -like '*top-level property name*' }).Count | Should -Be 1
        @($problems | Where-Object { $_ -like '*needs a reason*' }).Count | Should -Be 1
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBQIpI/w7hePGyZ
# 4md37iaDifaAMUwCy3a80r490yKcgKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEINOsw/PLVVfdxJXSZt4u5jmBLDWq8tGdESyqJOhBnZ9QMA0GCSqG
# SIb3DQEBAQUABIIBgCrWqYF3FKyAqoQjatF8bp3AJzQT09b+BJXAb5r4XHPXtdey
# o8aaZVox8zCXnjaaqDtYfyaIdQCNjTKS1EzZZdzF4uFjvZgk9ILG1zqgG6BPyqBG
# Me4SM3bMfU/mcD3w0JANBxjF+4oPI2Ylk3Rdx2nxvuzkn2Y4DnTPHwkLt2q073tZ
# GD2M2xSJn9gkrMugTtbb6HuHWiJBH0EAO7uFiHez8H20XDPhlRvTn8QwfDKRXktm
# w2/v9v/BiVscI6iv5mWL+2yCpJHTzrwacAdiK+PjP5RNxD4LoYn0cXeXe62FRMQ8
# z4k1o9UzHN7Hyav4/JPHa6RH7fCH5cL/fgdfRXy/yIGq5urVj/7GSOLVg29btp59
# FeLyiFJs245hrqRjFM78MbC7v8pP+EDARHjOAYQl/p8jEbr//cZVNdZ07Ed9dqiE
# 7Ql73XClIEgUQvc0gANMf9AgMXqyimoIbJB8TPYktIXt9zk59TaZI3yc54klw3/z
# jRF4Wk7Ym45zA+7B/KGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzhaMC8GCSqGSIb3DQEJBDEiBCDHLYhEovmurU0Qm7WZZfJGWtXg7UJrYuYd/YYE
# D2f2gTANBgkqhkiG9w0BAQEFAASCAgA/2dJ493Sx7FXGXIlLhSLsr1O7Rv/A1HnC
# O5Vg3MVPi61qDEpkCQFUchO+/t3nkoalPyT/96ua+F/MHx6jbZzQEY26BO7D+/IX
# vpitcQjJzBsOjjjCz9/pkcgNMeSEt65hHD3j94iopSUcmVCS76OKg77/I198GpFk
# s/aZdrtovFmY4Nhh60L9jUTswaIw7sWSlqSzqkBDBc1DlLYvEF/QFPg/zVJ+K+ai
# kTIYaopiuxTnuq9rNCR9VF5U8wYxUTHgOi41+KCEz+sgjrcoIJqf31/JuH2i+Vyu
# prFVLV6o4lUgDiUK0L7aBbuiT1sQ6uFCQ5NpuGaH/YzKQOYen7tOEDSSxaWkNADh
# qJ86lWrzdhyyTeQ0xYkVvlm7R6IQ/xi6lX6v+yrye/Mmxw5exILVYVP0Mm1TWw6k
# JU9nawbg+pvvYpSYbRWWt4yHyyuzaOCPvi0bBAw5Q8TXVPIaZdjhpMHoakpcj9fZ
# 3VQ68+IDzfHjKeNS7ZV+zTjCRXOl8Cw76enz5boRg2rlfzmW7Okgtdu4jRVBQjh+
# 1cs8csQt0rtls3SqGy7qMh/RdoXLX8Q0Hf1WJBhOO3CXp5h9l3v4MEUUGnBvvstB
# j9r1rsbUf7cgliIPpDSg+OlSoQFsGYX7ArmwvHNZvF3BhO8erhu84LDxcOq+LBCZ
# hi6jk/WJEg==
# SIG # End signature block
