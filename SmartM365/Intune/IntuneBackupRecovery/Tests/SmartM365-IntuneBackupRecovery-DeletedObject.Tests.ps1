#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of an object that Intune still lists after its deletion: it is read by its id
    before the plan says that it exists. Absent: created again. Read not conclusive: kept as
    existing, never created. Present: nothing changes.

.VERSION
    0.3.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Compare.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:Tenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:Old = 'c0000099-0000-4000-8000-00000000a001'
    $script:Tag = '41'
    $script:NotFound = '404|{"error":{"code":"ResourceNotFound","message":"gone"}}'
    $script:Case = @{
        PowerShellScript = [ordered]@{ displayName = 'Contoso script'; description = 'd'; scriptContent = 'ZQ=='; runAsAccount = 'system'; enforceSignatureCheck = $false; fileName = 'a.ps1'; runAs32Bit = $false; roleScopeTagIds = @('0', '41') }
        AppCategory      = [ordered]@{ displayName = 'Contoso category' }
        Remediation      = [ordered]@{ displayName = 'Contoso fix'; description = 'd'; publisher = 'Contoso'; runAsAccount = 'system'; enforceSignatureCheck = $false; runAs32Bit = $false; roleScopeTagIds = @('0'); isGlobalScript = $false; detectionScriptContent = 'ZQ=='; remediationScriptContent = 'ZQ==' }
    }

    function Get-CaseType([string]$Key) { return @($script:Catalog.types | Where-Object key -eq $Key)[0] }
    function Get-CasePath([string]$Key) { return [string]@((Get-CaseType $Key).endpoints)[0].path }
    # Fake tenant: the objects of the type (id -> name) and the scope tags.
    function Set-CaseTenant([string]$Key, [Collections.IDictionary]$Object) {
        $script:Rows = [ordered]@{}
        foreach ($id in $Object.Keys) {
            $body = [ordered]@{ id = $id }
            foreach ($name in $script:Case[$Key].Keys) { $body[$name] = $script:Case[$Key][$name] }
            $body.displayName = $Object[$id]
            $script:Rows[$id] = $body
        }
        $script:Collection = 'beta ' + (Get-CasePath $Key)
        Initialize-IbrFakeWritableGraph -Empty -Mutate {
            param($store)
            $store.Collections['beta /deviceManagement/roleScopeTags'] = [ordered]@{ '0' = [ordered]@{ id = '0'; displayName = 'Default'; description = ''; isBuiltIn = $true }; '41' = [ordered]@{ id = '41'; displayName = 'Contoso tag'; description = ''; isBuiltIn = $false } }
            $store.Collections[$script:Collection] = $script:Rows
        }
    }
    # The object stays in the list but its reads by id answer the given error (default: not found).
    function Set-Listed([string]$Path, [string]$Id, $Answer = $script:NotFound) { $script:IbrFakeStore.ErrorPatterns['^GET beta ' + [regex]::Escape($Path + '/' + $Id) + '($|[/?])'] = $Answer }
    function New-CaseBackup([string]$Key, [string]$TenantId = $script:Tenant) {
        return (Invoke-IbrBackup -Catalog $script:Catalog -Types @((Get-CaseType 'ScopeTag'), (Get-CaseType $Key)) -BackupRoot (Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))) -TenantId $TenantId).Path
    }
    function New-CasePlan([string]$Key, [string]$Path, [string]$Mode = 'MissingOnly', [psobject]$MappingFile = $null, [string[]]$Include = @($Key)) {
        $source = Import-IbrRestoreSource -Path $Path -Catalog $script:Catalog
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @((Get-CaseType 'ScopeTag'), (Get-CaseType $Key))
        $before = $script:IbrFakeStore.Requests.Count
        $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:Tenant -MappingFile $MappingFile
        $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode $Mode -IncludeType $Include -TargetEnvironment Test -AllowUnvalidatedTypes
        return [pscustomobject]@{ Plan = $plan; Item = @($plan.items | Where-Object typeKey -eq $Key)[0]; Source = $source; Map = $map; Reads = @($script:IbrFakeStore.Requests | Select-Object -Skip $before) }
    }
    function Invoke-CaseRun($Planned, [string]$Resume = '') {
        return Invoke-IbrRestorePlan -Plan $Planned.Plan -Source $Planned.Source -Catalog $script:Catalog -Map $Planned.Map -RunRoot (Join-Path $TestDrive 'runs') -ResumeRunFolder $Resume -AssignmentVerifyDelaySeconds 0 -Confirm:$false
    }
    $script:Other = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
}

AfterAll { Clear-IbrFakeGraph }

Describe 'An object still listed after its deletion: <Key>, source tenant <Where>' -ForEach @(
    @{ Key = 'PowerShellScript'; Where = 'same' }, @{ Key = 'PowerShellScript'; Where = 'other' }
    @{ Key = 'AppCategory'; Where = 'same' }, @{ Key = 'AppCategory'; Where = 'other' }
    @{ Key = 'Remediation'; Where = 'same' }, @{ Key = 'Remediation'; Where = 'other' }
) {
    BeforeEach {
        Set-CaseTenant $Key @{ $script:Old = $script:Case[$Key].displayName }
        $script:Backup = New-CaseBackup $Key $(if ($Where -eq 'same') { $script:Tenant } else { $script:Other })
    }

    It 'is created again, once, with a new id' {
        Set-Listed (Get-CasePath $Key) $script:Old
        $planned = New-CasePlan $Key $script:Backup
        $planned.Item.action | Should -Be 'Create'
        $planned.Item.targetId | Should -BeNullOrEmpty
        @($planned.Item.reasons) -join ' ' | Should -BeLike '*still lists a deleted object*'
        $run = Invoke-CaseRun $planned
        $run.Report.items[0].status | Should -Be 'Succeeded'
        $run.Report.items[0].targetId | Should -Not -Be $script:Old
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' }).Count | Should -Be 1
    }

    It 'is skipped when its read by id finds it, with one read' {
        $planned = New-CasePlan $Key $script:Backup
        $planned.Item.action | Should -Be 'Skip'
        @($planned.Item.reasons) | Should -Be @('The object already exists in the target.')
        @($planned.Reads | Where-Object { $_ -match [regex]::Escape($script:Old) }).Count | Should -Be 1
    }

    It 'is never created when its read by id fails with <_>' -ForEach @(403, 500, '400|{"error":{"code":"BadRequest","message":"x"}}') {
        Set-Listed (Get-CasePath $Key) $script:Old $_
        $planned = New-CasePlan $Key $script:Backup
        $planned.Item.action | Should -Be 'Skip'
        @($planned.Item.reasons) -join ' ' | Should -BeLike '*already exists*Taken as existing from the list*read by id failed*'
    }

    It 'leaves the place to the real object of the same name' {
        $script:IbrFakeStore.Collections[$script:Collection]['c0000099-0000-4000-8000-00000000b002'] = [ordered]@{} + $script:Rows[$script:Old]
        $script:IbrFakeStore.Collections[$script:Collection]['c0000099-0000-4000-8000-00000000b002'].id = 'c0000099-0000-4000-8000-00000000b002'
        Set-Listed (Get-CasePath $Key) $script:Old
        $planned = New-CasePlan $Key $script:Backup
        $planned.Item.action | Should -Be 'Skip'
        $planned.Item.targetId | Should -Be 'c0000099-0000-4000-8000-00000000b002'
    }

    It 'the update mode creates it instead of failing on the missing object' {
        Set-Listed (Get-CasePath $Key) $script:Old
        (New-CasePlan $Key $script:Backup 'MissingAndUpdate').Item.action | Should -Be 'Create'
    }

    It 'the copy mode does not read it' {
        @((New-CasePlan $Key $script:Backup 'Copy').Reads | Where-Object { $_ -match [regex]::Escape($script:Old) }).Count | Should -Be 0
    }
}

Describe 'An object still listed after its deletion: references, mapping file, second read, resume' {
    BeforeEach {
        Set-CaseTenant 'PowerShellScript' @{ $script:Old = 'Contoso script' }
        $script:Backup = New-CaseBackup 'PowerShellScript' $script:Other
        $script:IbrFakeStore.Collections[$script:Collection].Clear()
    }

    It 'the id of a deleted scope tag is not used: the object is blocked' {
        Set-Listed '/deviceManagement/roleScopeTags' '41'
        $planned = New-CasePlan 'PowerShellScript' $script:Backup
        $planned.Item.action | Should -Be 'Blocked'
        Resolve-IbrMappedId -Map $planned.Map -Kind 'ScopeTag' -Id '41' | Should -BeNullOrEmpty
    }

    It 'a deleted scope tag of the plan is created again and the object uses the new one' {
        Set-Listed '/deviceManagement/roleScopeTags' '41'
        $planned = New-CasePlan 'PowerShellScript' $script:Backup 'MissingOnly' $null @('ScopeTag', 'PowerShellScript')
        @($planned.Plan.items | Where-Object { $_.typeKey -eq 'ScopeTag' -and $_.displayName -eq 'Contoso tag' })[0].action | Should -Be 'Create'
        [void](Invoke-CaseRun $planned)
        $sent = @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like '*deviceManagementScripts' })[0].Body
        @($sent.roleScopeTagIds) | Should -Not -Contain '41'
        @($sent.roleScopeTagIds).Count | Should -Be 2
    }

    It 'a deleted object chosen in the mapping file is not used as the target' {
        $script:IbrFakeStore.Collections[$script:Collection][$script:Old] = $script:Rows[$script:Old] ?? ([ordered]@{ id = $script:Old; displayName = 'Contoso script' })
        Set-Listed '/deviceManagement/deviceManagementScripts' $script:Old
        $file = [pscustomobject]@{ entries = @([pscustomobject]@{ kind = [string](Get-CaseType 'PowerShellScript').referenceKind; sourceId = $script:Old; targetId = $script:Old }) }
        $planned = New-CasePlan 'PowerShellScript' $script:Backup 'MissingAndUpdate' $file
        $planned.Item.action | Should -Not -Be 'Update'
        @($planned.Map.Entries.Values | Where-Object sourceId -eq $script:Old)[0].status | Should -Not -Be 'Mapped'
    }

    It 'one not found is not enough: the second read decides' {
        $row = [pscustomobject]@{ id = $script:Old; displayName = 'Contoso script'; __ibrEndpoint = '/deviceManagement/deviceManagementScripts' }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Mapping Get-IbrTargetObjectState { return [pscustomobject]@{ Body = 'x' } }
        (Test-IbrListedObject -Type (Get-CaseType 'PowerShellScript') -Object $row).state | Should -Be 'Present'
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Mapping Get-IbrTargetObjectState { throw 'network' }
        (Test-IbrListedObject -Type (Get-CaseType 'PowerShellScript') -Object $row).state | Should -Be 'Unknown'
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Mapping Get-IbrTargetObjectState { return $null }
        (Test-IbrListedObject -Type (Get-CaseType 'PowerShellScript') -Object $row).state | Should -Be 'Deleted'
    }

    It 'a resumed run does not adopt a deleted object as the one it was creating' {
        $planned = New-CasePlan 'PowerShellScript' $script:Backup
        $script:IbrFakeStore.ErrorPatterns['^POST beta /deviceManagement/deviceManagementScripts$'] = 500
        $first = Invoke-CaseRun $planned
        $first.Report.items[0].status | Should -Be 'Failed'
        $script:IbrFakeStore.ErrorPatterns.Clear()
        $script:IbrFakeStore.Collections[$script:Collection][$script:Old] = [ordered]@{ id = $script:Old; displayName = 'Contoso script'; roleScopeTagIds = @('0', '41') }
        Set-Listed '/deviceManagement/deviceManagementScripts' $script:Old
        $second = Invoke-CaseRun $planned $first.RunFolder
        $second.Report.items[0].status | Should -Be 'Failed'
        $second.Report.items[0].error | Should -BeLike '*outcome is unknown*'
        $second.Report.items[0].targetId | Should -Not -Be $script:Old
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDoJ2AjLd1Ob6oJ
# fa1RLvzR7DK7nd7SYXFSKWRZJHscBaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIGnyQT+r1CzwymPJHvW6LiIFv+8uPBysQcZiTWQbLf6lMA0GCSqG
# SIb3DQEBAQUABIIBgIk/ToN/yciHE6N41V/jBlGoS/EoR2T6IP8pdc7nChm71Rqj
# sa7FmFLrB+A7aXGm4jCzjRKpxeLKO3IPEMFoAoWs3dNAkWIcwEZZnkUx5vgIZEyJ
# VZ7S3EvORbmkGz1dtbeWaMLWqo9biLQT7MBS3Rnt5CfNJ5OzUt+p+sn11d1tkESE
# mYBIpUhzeO4Ji6J9M5g3OQTQKlNISUAAIygddDM5NXN2fBJ9E8VO0cYSRA/2D5fr
# A1Yb0/GYcJrXzecrvJkBNZ2EKak4pFPfyLypnWkcAyQdcV+QGlJgvnjsh4cZwDVG
# SA40gkPfzIrsp5D56caMvTlPQ14YHREcCCVYHA2mynqPw2SRMBE+nMzBN7l2VrW1
# J03Yfo0KtuU6Pbsr6/oU3DIw5XJf/cOVW05AAYrnM8Jxza7LWHniGV0EWz0/Q14h
# f0wP/Ou0+P2olNPYBEB925MSxSs2NKAX2V0iehYpSsXMLdBhUNMHbPeyGnM9+2ie
# ulshySqQXLmxg2sx+6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTBaMC8GCSqGSIb3DQEJBDEiBCAS5AZH4f2iGTyEtxlWPVnWQ87CYgk5qAbb8Nsv
# YJYgEjANBgkqhkiG9w0BAQEFAASCAgB+ykDd6KfQmMIhrPa/VZh1mc93Zy0TntTA
# C0Zyp7gWbLC+bI4c8h6NdtKwIi/4ltzuZ/7l5zoCdwsDzvIebhfhEW3h3Vdd8wG3
# Hq81kxDsQU+pYLjaixswhA9s7mjfb5mkmZvDixirg3+eTz0F+P2POY3GAiqV+byx
# yqV3Rb4tKpGwXm/pLNH2772vwkWbzhS8yZsgsp0i8spOeSBMvkVZGDGUJAXDKude
# 8z9BAo95+hbh4gPcIMyI0uC+7R+y/URGHeW9ViSV8UcbHT9OhUwv7gWf1xL8jsKL
# yjzYGR/KNk6RJDMJMPPoivVVN+J/9256ReOTSLFYp9MxoDLNb2FBSAyPZ6Qo+f1B
# texWqpKgMhWsCRYx2JWz0nZKVXq2vj0zci8Ez3CJ4JBO3LOKgFCALblrANDoOQwE
# qxryOixPT/6U3ZqaQc11BDrsOjekoHRCM7woAGq4BeJYqnMwgxyAr9s7lRhxnO0U
# ZZkN3pNBr2WoafbUfz+mv7Z+lmXSUJ3Up/vfE9KYGHAAEsbnsuhePBjAb93jPyb0
# gBSKf8Zq5aiddVhmmi8NRBGeYr0oKa2XpbjFm5z/3CsumUDDpa1D3uiX5eFXQGlD
# /bGsD3coxMfB62KVztpFk8nrbXssrjgTb081YbNEA7VR3T7liPcc9NePUU5kEA7I
# POAGPHdVcg==
# SIG # End signature block
