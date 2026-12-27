#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the app relationships (dependencies, supersedence): the preview announces the
    write only when the target differs, the run sends exactly that write, a relationship that is
    only in the target is kept, and an app with relationships never stops the rest of the restore.
    No network request is sent.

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
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:Tenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:Apps = '/deviceAppManagement/mobileApps'

    function New-RelApp([string]$Name) {
        return [string](Invoke-IbrGraphRequest -Method POST -Uri $script:Apps -Body @{ '@odata.type' = '#microsoft.graph.webApp'; displayName = $Name; description = 'Before'; publisher = 'Contoso'; appUrl = 'https://www.contoso.com'; roleScopeTagIds = @('0') }).id
    }
    function New-RelLink([string]$Target, [string]$Kind = 'autoInstall', [string]$Direction = 'child') {
        return [ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppDependency'; id = ('x_' + $Target); targetId = $Target; targetDisplayName = ('name of ' + $Target); targetType = $Direction; dependencyType = $Kind }
    }
    # The links are set as Intune holds them, without a request of the tool.
    function Set-RelLink([string]$App, [object[]]$Link) { Set-IbrFakeChildList -ItemKey ('beta {0}/{1}' -f $script:Apps, $App) -Suffix 'relationships' -Values @($Link) }
    function Get-RelLink([string]$App) { @((Invoke-IbrGraphRequest -Method GET -Uri ('{0}/{1}/relationships' -f $script:Apps, $App)).value) }
    function New-RelBackup {
        $root = Join-Path $TestDrive ('b-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
        return Import-IbrRestoreSource -Path (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog -Key 'AppWithoutContent') -BackupRoot $root -TenantId $script:Tenant).Path -Catalog $script:Catalog
    }
    function New-RelPlan($Source, [string]$Mode = 'MissingAndUpdate') {
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object { $_.referenceKind -in @('App', 'ScopeTag', 'AppCategory') })
        $map = New-IbrReferenceMap -Source $Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:Tenant
        $plan = New-IbrRestorePlan -Source $Source -Catalog $script:Catalog -Map $map -Mode $Mode -IncludeType 'AppWithoutContent' -TargetEnvironment Test -AllowUnvalidatedTypes
        $script:IbrFakeStore.Writes.Clear()
        $preview = @(Get-IbrPlanChangePreview -Plan $plan -Source $Source -Map $map)
        $script:IbrFakeStore.Writes.Count | Should -Be 0 -Because 'a preview only reads'
        return [pscustomobject]@{ Source = $Source; Map = $map; Plan = $plan; Preview = $preview }
    }
    # Like the command line: only the writes of the preview are allowed, the first other one stops the run.
    function Invoke-RelRun($Planned, [string]$Resume = '', $Writes = $null) {
        if ($null -eq $Writes) { $Writes = Get-IbrPlanWritePattern -Plan $Planned.Plan -Source $Planned.Source -Preview $Planned.Preview }
        $allowed = @($Writes.Allowed); if ($allowed.Count -eq 0) { $allowed = @('^$') }
        Set-IbrGraphWritePolicy -AllowedPattern $allowed -CreatePattern $Writes.Create -Confirm:$false
        try {
            $arguments = @{ Plan = $Planned.Plan; Source = $Planned.Source; Catalog = $script:Catalog; Map = $Planned.Map; RunRoot = (Join-Path $TestDrive 'runs'); Confirm = $false }
            if ($Resume) { $arguments.ResumeRunFolder = $Resume }
            $run = Invoke-IbrRestorePlan @arguments
            return [pscustomobject]@{ Run = $run; Policy = (Get-IbrGraphWritePolicyState) }
        }
        finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
    }
    function Get-RelWrite { @($script:IbrFakeStore.Writes | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) }
    function Get-RelPreview($Planned, [string]$Name) { @($Planned.Preview | Where-Object displayName -eq $Name)[0] }
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Relationships of an existing app' {
    BeforeEach {
        Initialize-IbrFakeWritableGraph -Empty
        $script:A = New-RelApp 'Contoso A'
        $script:B = New-RelApp 'Contoso B'
        $script:C = New-RelApp 'Contoso C'
        Set-RelLink $script:A @(New-RelLink $script:B)
        $script:Source = New-RelBackup
        $script:Link = 'POST /beta{0}/{1}/updateRelationships' -f $script:Apps, $script:A
    }

    It 'sends nothing when they are already right' {
        $planned = New-RelPlan $script:Source
        @($planned.Preview | ForEach-Object status | Select-Object -Unique) | Should -Be @('NoChange')
        $result = Invoke-RelRun $planned
        $result.Policy.Tripped | Should -BeFalse
        $script:IbrFakeStore.Writes.Count | Should -Be 0
        $result.Run.Status | Should -Be 'Completed'
        @($result.Run.Items | ForEach-Object { $_.validation.status } | Select-Object -Unique) | Should -Be @('Verified')
    }

    It 'updates the app and the later apps when only their properties changed (this stopped the whole run)' {
        foreach ($id in @($script:A, $script:B, $script:C)) { [void](Invoke-IbrGraphRequest -Method PATCH -Uri ('{0}/{1}' -f $script:Apps, $id) -Body @{ '@odata.type' = '#microsoft.graph.webApp'; description = 'After' }) }
        $planned = New-RelPlan $script:Source
        $result = Invoke-RelRun $planned
        $result.Policy.Tripped | Should -BeFalse
        @(Get-RelWrite | Where-Object { $_ -like 'PATCH*' }).Count | Should -Be 3
        @(Get-RelWrite).Count | Should -Be 3
        @($result.Run.Items | ForEach-Object { $_.validation.status } | Select-Object -Unique) | Should -Be @('Verified')
    }

    It 'announces the write and restores a relationship that was removed' {
        Set-RelLink $script:A @()
        $planned = New-RelPlan $script:Source
        $preview = Get-RelPreview $planned 'Contoso A'
        $preview.status | Should -Be 'WillWrite'
        @($preview.writes) | Should -Be @($script:Link)
        $result = Invoke-RelRun $planned
        $result.Policy.Tripped | Should -BeFalse
        @(Get-RelWrite).Count | Should -Be 1
        @(Get-RelLink $script:A | ForEach-Object targetId) | Should -Be @($script:B)
        @(@($result.Run.Items | Where-Object displayName -eq 'Contoso A')[0].operations) | Should -Contain 'RELATIONSHIP'
        @((New-RelPlan $script:Source).Preview | ForEach-Object status | Select-Object -Unique) | Should -Be @('NoChange')
    }

    It 'restores the dependency type when it changed' {
        Set-RelLink $script:A @(New-RelLink $script:B 'detect')
        [void](Invoke-RelRun (New-RelPlan $script:Source))
        @(Get-RelLink $script:A | ForEach-Object dependencyType) | Should -Be @('autoInstall')
    }

    It 'keeps a relationship that is only in the target, and says so' {
        Set-RelLink $script:A @(New-RelLink $script:C)
        $planned = New-RelPlan $script:Source
        @((Get-RelPreview $planned 'Contoso A').limitations) -join ' ' | Should -BeLike '*not in the backup: kept in the target*'
        [void](Invoke-RelRun $planned)
        @(Get-RelLink $script:A | ForEach-Object targetId | Sort-Object) | Should -Be @(@($script:B, $script:C) | Sort-Object)
    }

    It 'never sends a link that belongs to the other app' {
        Set-RelLink $script:A @()
        Set-RelLink $script:B @(New-RelLink $script:A 'autoInstall' 'parent')
        $source = New-RelBackup
        Set-RelLink $script:B @()
        $planned = New-RelPlan $source
        @(Get-RelPreview $planned 'Contoso B').writes.Count | Should -Be 0
        $result = Invoke-RelRun $planned
        $script:IbrFakeStore.Writes.Count | Should -Be 0
        @(@($result.Run.Items | Where-Object displayName -eq 'Contoso B')[0].limitations) -join ' ' | Should -BeLike '*belongs to the other app*'
    }

    It 'stops at the preview when the relationships of the target cannot be read' {
        $script:IbrFakeStore.Errors['GET beta {0}/{1}/relationships' -f $script:Apps, $script:A] = 500
        $planned = New-RelPlan $script:Source
        (Get-RelPreview $planned 'Contoso A').status | Should -Be 'Error'
    }

    It 'announces the write to an existing app when the app it depends on is created by the run' {
        Set-RelLink $script:A @()
        [void]$script:IbrFakeStore.Collections['beta ' + $script:Apps].Remove($script:B)
        $planned = New-RelPlan $script:Source
        @((Get-RelPreview $planned 'Contoso A').writes) | Should -Be @($script:Link)
        $result = Invoke-RelRun $planned
        $result.Policy.Tripped | Should -BeFalse
        $new = [string]@($result.Run.Items | Where-Object displayName -eq 'Contoso B')[0].targetId
        @(Get-RelLink $script:A | ForEach-Object targetId) | Should -Be @($new)
    }
}

Describe 'Relationships of an app the run creates' {
    BeforeEach {
        Initialize-IbrFakeWritableGraph -Empty
        $script:A = New-RelApp 'Contoso A'
        $script:B = New-RelApp 'Contoso B'
        Set-RelLink $script:A @(New-RelLink $script:B)
        $script:Source = New-RelBackup
        Initialize-IbrFakeWritableGraph -Empty
    }

    It 'are listed in the preview and restored' {
        $planned = New-RelPlan $script:Source
        @((Get-RelPreview $planned 'Contoso A').writes) | Should -Contain ('POST /beta{0}/<new id>/updateRelationships' -f $script:Apps)
        @((Get-RelPreview $planned 'Contoso B').writes | Where-Object { $_ -like '*updateRelationships' }).Count | Should -Be 0
        $result = Invoke-RelRun $planned
        $result.Policy.Tripped | Should -BeFalse
        $ids = @{}; foreach ($item in $result.Run.Items) { $ids[$item.displayName] = [string]$item.targetId }
        @(Get-RelLink $ids['Contoso A'] | ForEach-Object targetId) | Should -Be @($ids['Contoso B'])
        @(Get-RelWrite | Where-Object { $_ -like '*updateRelationships' }).Count | Should -Be 1
    }

    It 'are restored from a real backup, where Intune shows the link on both apps' {
        Initialize-IbrFakeWritableGraph -Empty
        $a = New-RelApp 'Contoso A'; $b = New-RelApp 'Contoso B'
        [void](Invoke-IbrGraphRequest -Method POST -Uri ('{0}/{1}/updateRelationships' -f $script:Apps, $a) -Body @{ relationships = @(@{ '@odata.type' = '#microsoft.graph.mobileAppDependency'; targetId = $b; dependencyType = 'autoInstall' }) })
        @(Get-RelLink $b | ForEach-Object targetType) | Should -Be @('parent')
        $source = New-RelBackup
        Initialize-IbrFakeWritableGraph -Empty
        $planned = New-RelPlan $source
        @($planned.Plan.items | ForEach-Object action) | Should -Be @('Create', 'Create') -Because (@($planned.Plan.items.reasons) -join ' ')
        $result = Invoke-RelRun $planned
        $result.Policy.Tripped | Should -BeFalse
        $result.Run.Status | Should -Be 'Completed' -Because (@($result.Run.Items.limitations) -join ' ')
        @(Get-RelWrite | Where-Object { $_ -like '*updateRelationships' }).Count | Should -Be 1
        $ids = @{}; foreach ($item in $result.Run.Items) { $ids[$item.displayName] = [string]$item.targetId }
        @(Get-RelLink $ids['Contoso B'] | ForEach-Object targetId) | Should -Be @($ids['Contoso A'])
    }

    It 'are listed and restored by a resume, then not sent again' {
        $planned = New-RelPlan $script:Source
        $script:IbrFakeStore.ErrorPatterns['^POST beta /deviceAppManagement/mobileApps/[^/]+/updateRelationships$'] = 500
        $first = Invoke-RelRun $planned
        $script:IbrFakeStore.ErrorPatterns.Clear()
        $folder = $first.Run.RunFolder
        $new = [string]@($first.Run.Items | Where-Object displayName -eq 'Contoso A')[0].targetId
        $resume = Get-IbrResumePreview -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunFolder $folder -TargetEnvironment Test
        $script:IbrFakeStore.Writes.Clear()
        @($resume.Items | ForEach-Object { @($_.writes) }) | Should -Be @('POST /beta{0}/{1}/updateRelationships' -f $script:Apps, $new)
        $second = Invoke-RelRun $planned $folder $resume.Writes
        $second.Policy.Tripped | Should -BeFalse
        @(Get-RelWrite).Count | Should -Be 1
        $again = Get-IbrResumePreview -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunFolder $folder -TargetEnvironment Test
        @($again.Items | ForEach-Object { @($_.writes) }).Count | Should -Be 0
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAqB+U7oq/leobO
# XSpuBwKU4WZ5+B8coQaTV43/JbILg6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDBst9NQ6NGeWHo2XSnvuZjXSJBQhFZbI4PBb7bDL4RBMA0GCSqG
# SIb3DQEBAQUABIIBgILItihWGGbQrF7+WhTvFSu1BrZDGC+H9Cj653ds6MAhtEhy
# 5KvCWaBlicJzljG/s+AiykTtVPaPFghAwpqmZwG63e0o6KiH26LdJSv2vtBSUtUN
# JeVowlsWYbkVMkq20M3+9R4Jp1FSEM9/lQlh2zyAHQHcGrkm/qwiqDRFtpytOmCJ
# viPehFXCDSRFxNhS2N3GfW0jILx+bpV8dWXVZL7sDXd0QwLlWbkiuNOn6q3yt9Za
# AGwU5q4k+rGEm/gnw5v/u5fVblDjAPqir+WfMDYSHAroYeaeGowsBd3taRgiUurW
# iKt1cAIqBvews5aVbx2gSoC/PJ2qyXdHqoVvBrYpcNe56FXJ414a1xbOdnKjStA6
# 3DLjd0OaeC2UU8RQb7tz4hJPp1k0tpnVQANQIJmC+ixiA9pB6hC/uJaaUhY6M5kV
# WmhDfkrlsZ7KjVAY8OXTAXQR6xJ1JAd2vFCxiamxiInqAMnfwOP2BoOsElSSmEaS
# Vw/YZvvhU7GLsRFy3qGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MjJaMC8GCSqGSIb3DQEJBDEiBCCaKnX8zRSTgpihml9dAr1vpipl/LNJcyJIc0lW
# cLW96TANBgkqhkiG9w0BAQEFAASCAgCXh7FxtQcTYdCflPxsc3fq/m1bOS8UsMFu
# PMn8ma39WgBQDq6Vgm6MLkvJCZiS48YRrktA4wP+ZPaiOk7nJqsts0cyohU3Eb1/
# kybbBaRXE2la8IhPWm1IKQ/a1eu767Zo7SRVX2BzHpT2C69gEXzSsn8yjZuvwhoA
# 3roR4VWXq03Rzohpl3OOrlbzwyRqNlIVuG6rLs8SV7dbsr1W1HFq12te8ZroiEY4
# IFUD/R2S2BYoqcXamaJYKWlv5JMp0AHT1OtGtBDbCGsicUCTaxSl9Eknr7UoDOPB
# uvypvUhG0lqSgyaMesm2YJ4XPpdMebbNkwL4CUw4GKIpXNLGX0QRRS/3uqOTSon6
# xFwVY6awbgK0uqZ4G9l+3TTprm6PNVF2RFbBPkbt9ve+n3SBAHGe07Qw1sV4755Q
# vHWR5yfihlIsZmUpDXZpkivBVoAUSmfMJyVOvO4CNMbzFgijiJbF2w/RHEe7L+tG
# +/P+x2Gt6kiyX8PBQGnct0KWsuQCix3RoGPOTrV6BE/uZCa7jHWYxouLRIS+eTBv
# 8LnKvjifmEqgSbs61hR1UXCEeLdH6EBgjKifBDEGLs18sfgb0KxyZszybVXDsFoV
# YZEQj+Ad9SGCOGfQ1IpJ8jE1t9m38hoozzvrfhlHPmFNyLDos8Cs3oKDULOqukBm
# mkeJxMw4Mw==
# SIG # End signature block
