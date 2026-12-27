#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the F2 campaigns (second objects with a richer parameter set, synthetic backups G5
    to G8): data set, generator, campaign checks, revalidation of G types in the same session, and both
    waves on the stateful fake tenant (one sign-in each): every scenario passes, the planned writes only,
    rollbacks and final comparison with the baseline.
    The sign-in, the Graph context and the sign-out are test seams; no network request is sent.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Protection.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Compare.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    Import-Module (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveValidation.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveCampaign.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Tools\GlobalCampaign\SmartM365.IntuneBackupRecovery.GlobalCampaign.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Join-Path $script:AppRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:Config = Join-Path $TestDrive 'config.json'
    $config = [ordered]@{
        Tenants = [ordered]@{ test = [ordered]@{ TenantId = $script:TargetTenant; AuthMode = 'Delegated'; DelegatedSignIn = 'Auto'; ClientId = ''; CertificateThumbprint = ''; Environment = 'Test'; Usage = 'BackupAndRestore'; RequireEncryption = $false } }
        Paths   = [ordered]@{ LogDirectory = (Join-Path $TestDrive 'Logs'); BackupRoot = (Join-Path $TestDrive 'Backups'); RunRoot = (Join-Path $TestDrive 'runs') }
    }
    Set-Content -LiteralPath $script:Config -Value (ConvertTo-Json $config -Depth 5) -Encoding utf8NoBOM
    $tool = Join-Path $script:AppRoot 'Tools\SyntheticBackups\SmartM365-IntuneBackupRecovery-New-SyntheticBackup.ps1'
    $script:Backups = @{}
    foreach ($variant in @('G1', 'G2', 'G3', 'G4', 'G5', 'G6', 'G7', 'G8')) {
        $root = Join-Path $TestDrive ('synthetic-' + $variant)
        $null = & pwsh -NoProfile -File $tool -Scenario $variant -OutputRoot $root 2>&1
        if ($LASTEXITCODE -ne 0) { throw "Synthetic backup $variant failed (exit $LASTEXITCODE)." }
        $script:Backups[$variant] = @(Get-ChildItem -LiteralPath $root -Directory | Get-ChildItem -Directory)[0].FullName
    }
    $script:Groups = @(
        [ordered]@{ id = '1d0c0000-0000-4000-8000-00000000d001'; displayName = 'IBR-TEST - Devices'; mailNickname = 'ibr-test-devices'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }
        [ordered]@{ id = '1d0c0000-0000-4000-8000-00000000d002'; displayName = 'IBR-TEST - Users'; mailNickname = 'ibr-test-users'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }
        [ordered]@{ id = '1d0c0000-0000-4000-8000-00000000d003'; displayName = 'IBR-TEST - Exclusion'; mailNickname = 'ibr-test-exclusion'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }
    )
    $script:Families = @{ '804339ad-1553-4478-a742-138fb5807418_1' = 'endpointSecurityAntivirus'; '80d33118-b7b4-40d8-b15f-81be745e053f_1' = 'enrollmentConfiguration' }

    function Reset-GlobalFake([object[]]$ExtraGroups = @()) {
        $groups = @($script:Groups) + @($ExtraGroups)
        Initialize-IbrFakeWritableGraph -Empty -Groups $groups
        # A new empty fake tenant: the restore journals of the previous tests describe a tenant that no longer exists.
        Remove-Item -LiteralPath (Join-Path $TestDrive 'runs') -Recurse -Force -ErrorAction SilentlyContinue
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
        $tag = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/roleScopeTags' -Api beta -Body @{ displayName = 'IBR-TEST - Tag'; description = ''; isBuiltIn = $false }).id
        $filter = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/assignmentFilters' -Api beta -Body @{ displayName = 'IBR-TEST - Windows'; description = ''; platform = 'windows10AndLater'; rule = '(device.deviceName -startsWith "IBR-TEST")'; roleScopeTags = @('0') }).id
        $null = Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/roleScopeTags' -Api beta -Body @{ displayName = 'Default'; description = 'Built-in scope tag'; isBuiltIn = $true }
        $script:IbrFakeStore.Writes.Clear()
        $script:TagId = $tag; $script:FilterId = $filter
        $script:Inventory = Join-Path $TestDrive 'prerequisites.json'
        $objects = @([pscustomobject]@{ key = 'scopetag-tag'; kind = 'ScopeTag'; id = $tag; displayName = 'IBR-TEST - Tag' }, [pscustomobject]@{ key = 'filter-windows'; kind = 'AssignmentFilter'; id = $filter; displayName = 'IBR-TEST - Windows' })
        $objects += @($script:Groups | ForEach-Object { [pscustomobject]@{ key = $_.mailNickname; kind = 'Group'; id = $_.id; displayName = $_.displayName } })
        Save-IbrJsonFile -Path $script:Inventory -Confirm:$false -InputObject ([pscustomobject]@{ tenantId = $script:TargetTenant; objects = $objects })
        $fake = Get-IbrGraphTransport
        $byId = @{}; foreach ($group in $groups) { $byId['/v1.0/groups/' + $group.id] = $group }
        $hook = [pscustomobject]@{ Script = $null }
        $script:Hook = $hook
        $families = $script:Families
        $store = $script:IbrFakeStore
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            $path = ([Uri]$Uri).AbsolutePath
            if ($null -ne $hook.Script) { $hooked = & $hook.Script $Method $path $Body; if ($null -ne $hooked) { return $hooked } }
            if ($Method -eq 'GET' -and $byId.ContainsKey($path)) { return (ConvertTo-Json -InputObject $byId[$path] -Depth 5 -Compress) }
            # Setting definitions are Microsoft data known by every tenant (the live dry run reads them for real).
            if ($Method -eq 'GET' -and $path -match '^/beta/deviceManagement/(configuration|compliance)Settings/') { return ('{"id":"' + $path.Split('/')[-1] + '"}') }
            $response = & $fake $Method $Uri $Body
            # Graph computes templateFamily from the template id; the fake keeps what was written.
            if ($Method -in @('POST', 'PUT', 'PATCH') -and $path -like '/beta/deviceManagement/configurationPolicies*') {
                foreach ($item in @($store.Collections['beta /deviceManagement/configurationPolicies'].Values)) {
                    $reference = $item['templateReference']
                    if ($reference -is [Collections.IDictionary] -and $families.ContainsKey([string]$reference['templateId']) -and -not $reference['templateFamily']) { $reference['templateFamily'] = $families[[string]$reference['templateId']] }
                }
            }
            return $response
        }.GetNewClosure()
        $script:Seams = [pscustomobject]@{ Connects = 0; Disconnects = 0; ContextCalls = 0; ContextAfter = 100000; ContextTenant = $script:TargetTenant }
    }
    function New-GlobalDocument([string[]]$Only = @(), [switch]$PreflightOnly, [string]$Name = 'global') {
        $exclude = @(if ($Only.Count) { @((Get-IbrGlobalTypeDefinition).Key | Where-Object { $_ -notin $Only }) })
        New-IbrGlobalCampaign -Catalog $script:Catalog -Tenant 'test' -ConfirmTenant $script:TargetTenant -Backups $script:Backups -PrerequisiteInventory $script:Inventory -ExcludeType $exclude -PreflightOnly:$PreflightOnly -VerifyDelaySeconds 0 -Name $Name
    }
    function Save-GlobalDocument($Document, [string]$Name) {
        $path = Join-Path $TestDrive ($Name + '.campaign.json')
        Set-Content -LiteralPath $path -Value (ConvertTo-Json $Document -Depth 12) -Encoding utf8NoBOM
        return $path
    }
    function Invoke-Global([string]$CampaignFile, [string]$Run, [string]$Resume = '', [string]$ResumeFrom = '') {
        $seams = $script:Seams
        $connect = { param($Config, $TenantProfile, $ConfirmTenant, $Scopes) [void]$Config; [void]$TenantProfile; $seams.Connects++; [pscustomobject]@{ TenantId = $ConfirmTenant; Scopes = @($Scopes) } }.GetNewClosure()
        $disconnect = { $seams.Disconnects++ }.GetNewClosure()
        $context = { $seams.ContextCalls++; if ($seams.ContextCalls -gt $seams.ContextAfter) { return $null }; [pscustomobject]@{ TenantId = $seams.ContextTenant } }.GetNewClosure()
        Invoke-IbrLiveCampaign -Campaign (Import-IbrLiveCampaign -Path $CampaignFile) -AppRoot $script:AppRoot -ConfigPath $script:Config -OutputRoot (Join-Path $TestDrive ('live-' + $Run)) -AllowWrite -Resume $Resume -ResumeFrom $ResumeFrom -Connect $connect -Disconnect $disconnect -Context $context -Confirm:$false
    }
    function Get-FakeWrite { @($script:IbrFakeStore.Writes | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) }
    function Get-PlannedWriteCount($Document) { (@(Get-IbrGlobalWritePlan -Document $Document) | Measure-Object writeCount -Sum).Sum }
}

AfterAll {
    Set-IbrGraphTransport -Transport $null
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
    Set-IbrLiveCampaignWriteFilter -Filter $null -Confirm:$false
    Set-IbrLogPath -Path ''
    Clear-IbrFakeGraph
}


Describe 'F2 data set and synthetic backups G5 to G8' {
    It 'gives each wave type a second object with its own name and scenario prefix, and keeps the G data set by default' {
        Get-IbrGlobalDataSet | Should -Be 'G'
        $f2 = @(Get-IbrGlobalF2Definition | Where-Object { $_.ContainsKey('Build') })
        $f2.Count | Should -Be 17
        @($f2 | Where-Object Wave -eq 'A').Count | Should -Be 12
        @($f2 | Where-Object Wave -eq 'B').Count | Should -Be 5
        foreach ($item in $f2) { $item.Covers | Should -Not -BeNullOrEmpty -Because $item.Key }
        foreach ($item in @(Get-IbrGlobalF2Definition | Where-Object { -not $_.ContainsKey('Build') })) { $item.Gap | Should -Not -BeNullOrEmpty -Because $item.Key }
    }

    It 'writes the F2 objects in G5 and the G objects in G1, with the same source ids' {
        foreach ($pair in @(@{ Variant = 'G1'; Name = 'IBR-TEST - G Settings Catalog' }, @{ Variant = 'G5'; Name = 'IBR-TEST - G F2 Settings Catalog' })) {
            $file = @(Get-ChildItem -LiteralPath (Join-Path $script:Backups[$pair.Variant] 'SettingsCatalogPolicy') -Filter '*.json' | Where-Object Name -notlike '*.assignments.json')[0]
            $document = Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json
            $document.object.name | Should -Be $pair.Name
            $document.object.id | Should -Be (Get-IbrGlobalObjectId -MatrixId 4)
        }
        $f2 = Get-Content -LiteralPath @(Get-ChildItem -LiteralPath (Join-Path $script:Backups.G5 'SettingsCatalogPolicy') -Filter '*.json' | Where-Object Name -notlike '*.assignments.json')[0].FullName -Raw | ConvertFrom-Json
        @($f2.object.settings).Count | Should -Be 4
        @($f2.object.settings | Where-Object { @($_.settingInstance.choiceSettingValue.children).Count -gt 0 }).Count | Should -Be 3
    }

    It 'uses the Graph property name of the iOS restrictions profile (an unknown name is dropped by Intune without an error)' {
        $file = @(Get-ChildItem -LiteralPath (Join-Path $script:Backups.G5 'DeviceConfiguration') -Filter '*F2_iOS_restrictions*.json' -Recurse | Where-Object Name -NotLike '*.assignments.json')[0]
        $names = @((Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json).object.PSObject.Properties.Name)
        $names | Should -Contain 'gamingBlockMultiplayer'
        $names | Should -Not -Contain 'multiplayerGamingBlocked'
    }
    It 'changes the updated properties of the F2 objects between G5 and G6' {
        $read = { param($Variant, $Type) Get-Content -LiteralPath @(Get-ChildItem -LiteralPath (Join-Path $script:Backups[$Variant] $Type) -Filter '*.json' | Where-Object Name -notlike '*.assignments.json')[0].FullName -Raw | ConvertFrom-Json }
        (& $read 'G5' 'DriverUpdateProfile').object.deploymentDeferralInDays | Should -Be 7
        (& $read 'G6' 'DriverUpdateProfile').object.deploymentDeferralInDays | Should -Be 14
        (& $read 'G5' 'QualityUpdatePolicy').object.hotpatchEnabled | Should -BeFalse
        (& $read 'G6' 'QualityUpdatePolicy').object.hotpatchEnabled | Should -BeTrue
    }
}

Describe 'F2 campaign generator and checks' {
    BeforeAll {
        Reset-GlobalFake
        $script:WaveA = New-IbrGlobalF2Campaign -Catalog $script:Catalog -Tenant 'test' -ConfirmTenant $script:TargetTenant -Backups $script:Backups -PrerequisiteInventory $script:Inventory -Wave A -RevalidateType @('CustomAttributeScript', 'EnrollmentStatusPage', 'AppProtectionPolicy') -VerifyDelaySeconds 0 -Name 'f2-wavea'
        $script:WaveB = New-IbrGlobalF2Campaign -Catalog $script:Catalog -Tenant 'test' -ConfirmTenant $script:TargetTenant -Backups $script:Backups -PrerequisiteInventory $script:Inventory -Wave B -VerifyDelaySeconds 0 -Name 'f2-waveb'
    }

    It 'passes the campaign checks with -AllowWrite for both waves' {
        @(Test-IbrLiveCampaign -Campaign (Import-IbrLiveCampaign -Path (Save-GlobalDocument $script:WaveA 'f2a-check')) -AllowWrite) | Should -BeNullOrEmpty
        @(Test-IbrLiveCampaign -Campaign (Import-IbrLiveCampaign -Path (Save-GlobalDocument $script:WaveB 'f2b-check')) -AllowWrite) | Should -BeNullOrEmpty
    }

    It 'restores the wave types from the F2 backups and the revalidated types from the G backups' {
        $restores = @($script:WaveA.steps | Where-Object { $_.execute -and $_.tool -eq 'Restore' })
        foreach ($prefix in @('21-attr-', '24-esp-', '29-mam-')) { @($restores | Where-Object { $_.scenario -like "$prefix*" }).Count | Should -BeGreaterThan 0 -Because $prefix }
        @($restores | Where-Object { $_.scenario -like '*-f2*' -and $_.backupPath -notin @($script:Backups.G5, $script:Backups.G6, $script:Backups.G7, $script:Backups.G8) }) | Should -BeNullOrEmpty
        @($restores | Where-Object { $_.scenario -notlike '*-f2*' -and $_.backupPath -notin @($script:Backups.G1, $script:Backups.G2, $script:Backups.G3, $script:Backups.G4) }) | Should -BeNullOrEmpty
        @($script:WaveA.steps)[0].scenario | Should -Be '00-baseline'
        @($script:WaveA.steps)[-1].scenario | Should -Be '99-final'
        @($script:WaveA.steps | Where-Object scenario -in @('00-baseline', '99-final')).Count | Should -Be 2
        Get-IbrGlobalDataSet | Should -Be 'G'
    }

    It 'takes the F2 category into wave B for the F2 app, and refuses a type both in the wave and revalidated' {
        @($script:WaveB.steps | Where-Object { $_.execute -and $_.scenario -like '25-f2category-*' }).Count | Should -BeGreaterThan 0
        @($script:WaveB.steps | Where-Object { $_.execute -and $_.scenario -like '26-f2webapp-*' }).Count | Should -BeGreaterThan 0
        { New-IbrGlobalF2Campaign -Catalog $script:Catalog -Tenant 'test' -ConfirmTenant $script:TargetTenant -Backups $script:Backups -PrerequisiteInventory $script:Inventory -Wave A -RevalidateType @('ShellScript') } | Should -Throw '*both in wave A*'
        $missing = $script:Backups.Clone(); $missing.Remove('G7')
        { New-IbrGlobalF2Campaign -Catalog $script:Catalog -Tenant 'test' -ConfirmTenant $script:TargetTenant -Backups $missing -PrerequisiteInventory $script:Inventory -Wave B } | Should -Throw '*G7 is missing*'
    }
}

Describe 'F2 campaigns on the fake tenant in one session' -ForEach @(@{ Wave = 'A'; Revalidate = @('CustomAttributeScript', 'EnrollmentStatusPage', 'AppProtectionPolicy') }, @{ Wave = 'B'; Revalidate = @() }) {
    BeforeAll {
        Reset-GlobalFake
        $script:Seams.Connects = 0; $script:Seams.Disconnects = 0; $script:Seams.ContextCalls = 0
        $script:F2Doc = New-IbrGlobalF2Campaign -Catalog $script:Catalog -Tenant 'test' -ConfirmTenant $script:TargetTenant -Backups $script:Backups -PrerequisiteInventory $script:Inventory -Wave $Wave -RevalidateType $Revalidate -VerifyDelaySeconds 0 -Name ('f2-wave' + $Wave.ToLower())
        $script:F2Run = Invoke-Global -CampaignFile (Save-GlobalDocument $script:F2Doc ('f2-run-' + $Wave)) -Run ('f2-' + $Wave)
    }

    It 'passes every step of wave <Wave> with one sign-in and one sign-out' {
        @($script:F2Run.steps | Where-Object { $_.status -notin @('Passed', 'DryRunPassed') } | ForEach-Object { '{0} {1}' -f $_.scenario, $_.status }) | Should -BeNullOrEmpty
        $script:F2Run.status | Should -Be 'Passed'
        $script:Seams.Connects | Should -Be 1
        $script:Seams.Disconnects | Should -Be 1
    }

    It 'sends exactly the planned writes in wave <Wave>' {
        @(Get-FakeWrite).Count | Should -Be (Get-PlannedWriteCount $script:F2Doc)
    }

    It 'leaves no campaign object after wave <Wave> and compares the final backup with the baseline' {
        @($script:F2Run.objectsLeft).Count | Should -Be 0
        $final = @($script:F2Run.steps | Where-Object scenario -eq '99-final')[0]
        $summary = Get-Content -LiteralPath $final.summaryFile -Raw | ConvertFrom-Json
        $summary.compare.changed | Should -Be 0
        @($summary.presence | Where-Object expected -eq 'Absent')[0].found | Should -Be 0
    }
}
# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDCtcRyOEHutlSs
# Fv8++f/MQATegDgtnS9nZFPha1UnoaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILir4WXJF7h00dpHjLNW2bCTB6cDXsBPYYLg1hXHliWUMA0GCSqG
# SIb3DQEBAQUABIIBgIihUjaz0qPt+F3bwNAyD6SedNGiWgESjUfFDb3jmOT94dRz
# QgJ7BFfx0+v7g/PV2TXZHEhGuk4gHe/sy284pXd4qbPp3H9PzyNNfwglUrp0Y4lK
# ML8fnI8Khk5sazLJ/KsVAJE9JnSvBgfrk68GaEaqlFVwKJ4jFjy3S0wOZ9qpGMjU
# pPDCs1WAczk8MVuwaBy/3MzmwGtQj1ML6LOTh54lg4WoidGi30H9NwuI6/4kK1Uz
# zDbcqNQkEqooYto0BWqNBQQquqfIRb39weW+Ppo2bcGVG3Ppy/ZxOyTIuzXC60Fr
# DiYED11oZDP6YToGPepaLeyljn0Jd1S9NKIjuJUvE9DCzM3Y5Sdw5u55jZ6xwMLk
# ia4hRh/qObkMujDUxAQ15pmJI5595oSnWoAzBurfDBe2xtqQMf12ilsxEsYnC1ox
# PTYlzoxzYF3UWklRaND2gVlXN/mn86Fj6GfXxLy33OmryHYEvqNdijmoCkKtX4nx
# mKuMll5Sfp2yK7UbTaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTBaMC8GCSqGSIb3DQEJBDEiBCDndeSnayi149JYSFnDAywlM1eB9BJTcLmYXBMD
# DldfGDANBgkqhkiG9w0BAQEFAASCAgA7hOy0W4j3FYPPvp05iCjv63g9GaVqkQ9N
# P9ktvBgSlqqcqsYjGSAf6G9EvGjHOzS/M6H2mbpn3FJu2HVfFg5f15syEbsGhwHy
# ItkAuUMkifyOEybbpnouKrIsKDlF6xp8OcCurOiVtT0db1jXjky/xvpxYA+/cocK
# hTu/LoYAtB8U+mplAF/WIRFI4EMM6c+/5Xqqmo8RJ1pp4L/DVZzWd7ObbzDoS8d4
# 8btS17Z0cRLhbWWCFhuOpboiiY8AB9W3N9H3pg4epraW1f5pnqDnbEFVRjoMPhmR
# bXk34m5DhPQVwv6iwXGOpBpObOjHnjOsDrwPv+zR52ojZ9hNPwPRZ1eXDv546DXw
# oiGHMAI7xL/WHuSgZF4uNpfHg6SP98IEvTJUWeBWD4rmAFUzBDKdJNlbIl3ZsT0O
# JELzEIZwnJWN0S8Sqd9rq93/SV10MhAvIEhsloFc+TvRyUIKGPY/LZK3ysrnE469
# mvzM60e5c3/qCEQzrqafVECsW4uqJ8xCvblDn5A49j5oUV/TNp4ZWNffl3IMHlzw
# jF4b9bY4uh5qdNdBhZNb3dmdDIQlSVi3s5XOkLiLC3jjv/+6XIkCpDLwirZ9VT9I
# StkCD2TH5rsYeeloWGkhtxpfSlyTUHbQ7TRWLrheYpyxAmjOXGyTOck1/aIvesj8
# orD3tPzAyw==
# SIG # End signature block
