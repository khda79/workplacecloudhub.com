#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the interrupted and resumed restore scenarios of the live validation tools
    (criterion F5): the engine write policy stops the run at a creation POST (nothing sent), the
    resume continues the saved plan and creates only what is missing, never a second copy. The
    engine is not changed. No network request is sent.

.VERSION
    0.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    $script:ToolFolder = Join-Path $script:AppRoot 'Tools\LiveValidation'
    Import-Module (Join-Path $script:ToolFolder 'SmartM365.IntuneBackupRecovery.LiveValidation.psm1') -Force
    Import-Module (Join-Path $script:ToolFolder 'SmartM365.IntuneBackupRecovery.LiveCampaign.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:TargetGroups = @(
        @{ id = 'b2000001-0000-4000-8000-000000000001'; displayName = 'Contoso-Paris-Admins'; mailNickname = 'contoso-paris-admins'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() },
        @{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership') }
    )
    $script:LiveRoot = Join-Path $TestDrive 'live'
    $script:RunRoot = Join-Path $TestDrive 'runs'
    $script:RunCounter = 0
    function New-TestLiveRun([string]$Name) { $script:RunCounter++; New-IbrLiveRun -OutputRoot $script:LiveRoot -TenantId $script:TargetTenant -Scenario ('{0}-{1}' -f $Name, $script:RunCounter) -Confirm:$false }

    Initialize-IbrFakeWritableGraph
    $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 21, 9, 0, 0, [DateTimeKind]::Utc))
    $script:Source = Import-IbrRestoreSource -Path $backup.Path -Catalog $script:Catalog
    # Two objects of two adapter families (Generic, then Scripts with its assignments).
    $script:Keys = @(
        @($script:Source.Items | Where-Object { $_.TypeKey -eq 'AppCategory' })[0].Key
        @($script:Source.Items | Where-Object { $_.TypeKey -eq 'PowerShellScript' })[0].Key
    )
    function Reset-TestTenant {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $fake = Get-IbrGraphTransport
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
        $transport = {
            param($Method, $Uri, $Body)
            $path = ([Uri]$Uri).AbsolutePath
            if ($Method -eq 'GET' -and $path -match '^/beta/deviceManagement/(configuration|compliance)Settings/') { return ('{"id":"' + $path.Split('/')[-1] + '"}') }
            & $fake $Method $Uri $Body
        }.GetNewClosure()
        Set-IbrGraphTransport -Transport $transport
    }
    function Invoke-TestRestore([hashtable]$Change = @{}) {
        $arguments = @{
            Run = (New-TestLiveRun -Name 'restore'); Catalog = $script:Catalog; Source = $script:Source; TargetTenantId = $script:TargetTenant; RunRoot = $script:RunRoot
            Mode = 'MissingOnly'; IncludeKey = @($script:Keys); ExpectedAction = @('Create:AppCategory', 'Create:PowerShellScript'); ExpectedWrite = @(); AcceptPartial = $true
        }
        foreach ($key in $Change.Keys) { $arguments[$key] = $Change[$key] }
        return @(Invoke-IbrLiveRestoreScenario @arguments -Confirm:$false)[-1]
    }
    # Writes of each object in plan order, from a dry run of the two creations.
    function Get-TestWriteSplit {
        Reset-TestTenant
        $dry = Invoke-TestRestore -Change @{ ExpectedWrite = @('POST /none') }
        $order = @($dry.dryRun.plan | ForEach-Object { '{0}|{1}' -f $_.typeKey, $_.displayName })
        $first = @($dry.dryRun.preview | Where-Object { ('{0}|{1}' -f $_.typeKey, $_.displayName) -eq $order[0] })[0]
        $second = @($dry.dryRun.preview | Where-Object { ('{0}|{1}' -f $_.typeKey, $_.displayName) -eq $order[1] })[0]
        return [pscustomobject]@{ First = @($first.writes); Second = @($second.writes); FirstType = $first.typeKey; SecondType = $second.typeKey }
    }
}

Describe 'Interrupted restore stopped by the engine write policy (F5)' {
    BeforeAll { $script:Split = Get-TestWriteSplit }
    AfterEach {
        Get-IbrGraphSessionMode | Should -Be 'ReadWrite' -Because 'the guard restores the session mode'
        Get-IbrGraphWritePolicyState | Should -BeNullOrEmpty -Because 'the guard removes its write policy'
    }

    It 'sends the writes of the first object only, refuses the second creation before it is sent, records no unknown result' {
        Reset-TestTenant
        $result = Invoke-TestRestore -Change @{ Execute = $true; ExpectedWrite = $script:Split.First; ExpectedNotSent = $script:Split.Second }
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        @($script:IbrFakeStore.Writes).Count | Should -Be $script:Split.First.Count
        @($result.write.interrupted.refused)[0] | Should -BeLike ($script:Split.Second[0] + '*')
        @($result.write.items | Where-Object status -eq 'Succeeded').typeKey | Should -Be $script:Split.FirstType
        @($result.write.items | Where-Object typeKey -eq $script:Split.SecondType).status | Should -Be 'Failed'
        $journal = @(Read-IbrRestoreJournal -RunFolder $result.write.runFolder)
        @($journal | Where-Object { $_.PSObject.Properties['createResult'] -and $_.createResult -eq 'Unknown' }).Count | Should -Be 0
        @(Get-IbrLiveCampaignUncertainWrite -SummaryFile (Join-Path $result.folder 'summary.json')).Count | Should -Be 0 -Because 'a write refused by the policy is a known result'
        $script:Interrupted = $result
    }

    It 'resumes the saved plan: only the missing object is created, the first one is never created again' {
        $before = @($script:IbrFakeStore.Writes).Count
        $result = Invoke-TestRestore -Change @{ Execute = $true; ExpectedWrite = $script:Split.Second; ResumeRunFolder = $script:Interrupted.write.runFolder; ExpectedAction = @("Create:$($script:Split.SecondType)") }
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        $result.write.runFolder | Should -Be $script:Interrupted.write.runFolder
        @($script:IbrFakeStore.Writes | Select-Object -Skip $before).Count | Should -Be $script:Split.Second.Count
        $result.idempotence.result | Should -Be 'NoChange'
        $journal = @(Read-IbrRestoreJournal -RunFolder $result.write.runFolder)
        @($journal | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Succeeded' } | Group-Object itemKey | Where-Object Count -gt 1).Count | Should -Be 0
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceAppManagement/mobileAppCategories').Count | Should -Be 1
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceManagementScripts').Count | Should -Be 1
    }

    It 'stops before any write when the interruption write is not a creation of the plan' {
        Reset-TestTenant
        $result = Invoke-TestRestore -Change @{ Execute = $true; ExpectedWrite = @($script:Split.First + $script:Split.Second); ExpectedNotSent = @('POST /beta/deviceManagement/roleScopeTags'); MaxWrites = @($script:Split.First + $script:Split.Second).Count }
        $result.status | Should -Be 'Stopped'
        @($script:IbrFakeStore.Writes).Count | Should -Be 0
    }

    It 'fails when the run is not interrupted where it was planned' {
        Reset-TestTenant
        # The first creation is refused instead of the second: the writes sent do not match.
        $result = Invoke-TestRestore -Change @{ Execute = $true; ExpectedWrite = $script:Split.Second; ExpectedNotSent = $script:Split.First }
        $result.status | Should -Not -Be 'Passed'
    }

    It 'refuses a resume of a run folder of another tenant and a step that is interrupted and resumed at once' {
        Reset-TestTenant
        $plan = Read-IbrJsonFile -Path (Join-Path $script:Interrupted.write.runFolder 'plan.json')
        $other = Join-Path $TestDrive 'other-run'
        New-Item -ItemType Directory -Path $other -Force | Out-Null
        $plan.targetTenantId = '11111111-1111-4111-8111-111111111111'
        Save-IbrJsonFile -Path (Join-Path $other 'plan.json') -InputObject $plan -Confirm:$false
        [IO.File]::WriteAllText((Join-Path $other 'journal.jsonl'), '')
        { Invoke-TestRestore -Change @{ Execute = $true; ExpectedWrite = $script:Split.Second; ResumeRunFolder = $other } } | Should -Throw '*belongs to tenant*'
        { Invoke-TestRestore -Change @{ Execute = $true; ExpectedWrite = $script:Split.First; ExpectedNotSent = $script:Split.Second; ResumeRunFolder = $script:Interrupted.write.runFolder } } | Should -Throw '*either interrupted*'
        { Invoke-TestRestore -Change @{ Execute = $true; ExpectedWrite = $script:Split.First; ExpectedNotSent = @('PATCH /beta/x') } } | Should -Throw '*creation POST*'
        @($script:IbrFakeStore.Writes).Count | Should -Be 0
    }
}

Describe 'Campaign checks of interrupted and resumed steps' {
    BeforeAll {
        function New-TestCampaign([object[]]$Steps) {
            ConvertTo-IbrLiveCampaign -Document ([pscustomobject]@{ name = 'f5-test'; tenant = 'test'; confirmTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'; steps = $Steps })
        }
        $script:Base = [ordered]@{ backupPath = 'C:\backup'; mode = 'MissingOnly'; includeKey = @('A|1', 'B|2'); expectedAction = @('Create:A', 'Create:B') }
        function New-TestStep([string]$Scenario, [hashtable]$Change, [string]$AfterDryRun = '') {
            $step = [ordered]@{ tool = 'Restore'; scenario = $Scenario }
            foreach ($k in $script:Base.Keys) { $step[$k] = $script:Base[$k] }
            foreach ($k in $Change.Keys) { $step[$k] = $Change[$k] }
            if ($AfterDryRun) { $step['afterDryRun'] = $AfterDryRun }
            return [pscustomobject]$step
        }
        $script:Interrupt = @{ expectedWrite = @('POST /beta/a'); expectedNotSent = @('POST /beta/b'); maxWrites = 1 }
        $script:Resume = @{ expectedWrite = @('POST /beta/b'); resumeRunFolder = '{{runFolder:i}}'; maxWrites = 1 }
    }

    It 'accepts an interrupted step and its resume' {
        $campaign = New-TestCampaign @(
            (New-TestStep 'i-dry' $script:Interrupt), (New-TestStep 'i' ($script:Interrupt + @{ execute = $true }) 'i-dry'),
            (New-TestStep 'r-dry' $script:Resume), (New-TestStep 'r' ($script:Resume + @{ execute = $true }) 'r-dry'))
        @(Test-IbrLiveCampaign -Campaign $campaign -AllowWrite) | Should -BeNullOrEmpty
    }

    It 'refuses a resume of a step that was not interrupted, or of another backup' {
        $plain = @{ expectedWrite = @('POST /beta/a', 'POST /beta/b'); maxWrites = 2 }
        $campaign = New-TestCampaign @(
            (New-TestStep 'i-dry' $plain), (New-TestStep 'i' ($plain + @{ execute = $true }) 'i-dry'),
            (New-TestStep 'r-dry' ($script:Resume + @{ backupPath = 'C:\other' })), (New-TestStep 'r' ($script:Resume + @{ execute = $true; backupPath = 'C:\other' }) 'r-dry'))
        $problems = @(Test-IbrLiveCampaign -Campaign $campaign -AllowWrite)
        ($problems -join ' ') | Should -Match 'not an interrupted restore'
        ($problems -join ' ') | Should -Match 'differs from the interrupted step on BackupPath'
    }

    It 'refuses an interrupted step whose first write not sent is not a POST, or whose MaxWrites differs' {
        $bad = @{ expectedWrite = @('POST /beta/a'); expectedNotSent = @('PATCH /beta/b'); maxWrites = 2 }
        $campaign = New-TestCampaign @((New-TestStep 'i-dry' $bad), (New-TestStep 'i' ($bad + @{ execute = $true }) 'i-dry'))
        $problems = @(Test-IbrLiveCampaign -Campaign $campaign -AllowWrite)
        ($problems -join ' ') | Should -Match 'creation POST'
        ($problems -join ' ') | Should -Match 'MaxWrites'
    }
}

Describe 'Resume of a Settings Catalog policy created before the interruption' {
    It 'validates the policy done before the resume as it was sent (adapter BeforeWrite applied again, nothing sent)' {
        # Found by these tests (2026-12-21), corrected in the engine: on resume an object created before the
        # interruption was validated against the mapped object without the adapter BeforeWrite hook.
        $keys = @(@($script:Source.Items | Where-Object { $_.TypeKey -eq 'SettingsCatalogPolicy' -and @($_.Assignments).Count -gt 0 })[0].Key, @($script:Source.Items | Where-Object { $_.TypeKey -eq 'PowerShellScript' })[0].Key)
        Reset-TestTenant
        $actions = @('Create:SettingsCatalogPolicy', 'Create:PowerShellScript')
        $dry = Invoke-TestRestore -Change @{ IncludeKey = $keys; ExpectedAction = $actions; ExpectedWrite = @('POST /none') }
        $order = @($dry.dryRun.plan | ForEach-Object { '{0}|{1}' -f $_.typeKey, $_.displayName })
        $first = @(@($dry.dryRun.preview | Where-Object { ('{0}|{1}' -f $_.typeKey, $_.displayName) -eq $order[0] })[0].writes)
        $second = @(@($dry.dryRun.preview | Where-Object { ('{0}|{1}' -f $_.typeKey, $_.displayName) -eq $order[1] })[0].writes)
        $firstType = @($dry.dryRun.plan)[0].typeKey
        if ($firstType -ne 'SettingsCatalogPolicy') { Set-ItResult -Skipped -Because 'the plan creates the script first'; return }
        $interrupted = Invoke-TestRestore -Change @{ IncludeKey = $keys; ExpectedAction = $actions; Execute = $true; ExpectedWrite = $first; ExpectedNotSent = $second }
        $interrupted.status | Should -Be 'Passed' -Because (@($interrupted.problems) -join '; ')
        $resumed = Invoke-TestRestore -Change @{ IncludeKey = $keys; ExpectedAction = @('Create:PowerShellScript'); Execute = $true; ExpectedWrite = $second; ResumeRunFolder = $interrupted.write.runFolder }
        $resumed.status | Should -Be 'Passed' -Because (@($resumed.problems) -join '; ')
        # Same validation as right after the creation (Partial: documented limitation of the fixture), no difference.
        $before = @($interrupted.write.items | Where-Object typeKey -eq 'SettingsCatalogPolicy')[0]
        $after = @($resumed.write.items | Where-Object typeKey -eq 'SettingsCatalogPolicy')[0]
        $after.validation | Should -Be $before.validation
        $after.validation | Should -BeIn @('Verified', 'Partial')
        @($after.differences) | Should -BeNullOrEmpty
        $resumed.idempotence.result | Should -Be 'NoChange'
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/configurationPolicies').Count | Should -Be 1 -Because 'the policy is never created again'
        @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceManagementScripts').Count | Should -Be 1
    }
}

Describe 'Engine resume after an update done before the interruption (Settings Catalog)' {
    It 'validates the policy updated before the resume without sending the update again (non-regression)' {
        $key = @($script:Source.Items | Where-Object { $_.TypeKey -eq 'SettingsCatalogPolicy' -and @($_.Assignments).Count -gt 0 })[0].Key
        $sourceItem = @($script:Source.Items | Where-Object Key -eq $key)[0]
        # Same tenant as the backup, the target policy changed: the run updates it, then its assign fails (HTTP 503).
        Initialize-IbrFakeWritableGraph
        $collection = @($script:IbrFakeStore.Collections.Keys | Where-Object { $_ -like '* /deviceManagement/configurationPolicies' })[0]
        $script:IbrFakeStore.Collections[$collection][[string]$sourceItem.SourceId]['description'] = 'Changed on the target.'
        Set-IbrFakeChildList -ItemKey ('{0}/{1}' -f $collection, [string]$sourceItem.SourceId) -Suffix 'assignments' -Values @()
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
        $plan = {
            $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:Catalog.types | Where-Object { $_.key -eq 'SettingsCatalogPolicy' -or $_.referenceKind -in @('Group', 'AssignmentFilter', 'ScopeTag') })
            $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:SourceTenant
            [pscustomobject]@{ Map = $map; Plan = (New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -Mode 'MissingAndUpdate' -IncludeKey @($key) -TargetEnvironment Test -AllowUnvalidatedTypes) }
        }
        $planned = & $plan
        @($planned.Plan.items | Where-Object { $_.key -eq $key }).action | Should -Be 'Update'
        $script:IbrFakeStore.ErrorPatterns['/configurationPolicies/[^/]+/assign$'] = 503
        $first = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map $planned.Map -RunRoot (Join-Path $TestDrive 'runs-update') -Confirm:$false
        $script:IbrFakeStore.ErrorPatterns.Clear()
        $item = @($first.Report.items | Where-Object sourceId -eq ([string]$sourceItem.SourceId))[0]
        if (-not $item.assign -and @($item.operations) -notcontains 'UPDATE') { Set-ItResult -Skipped -Because 'the plan does not update and assign the policy'; return }
        @($item.operations) | Should -Contain 'UPDATE'
        $first.Status | Should -Be 'CompletedWithErrors'
        $second = Invoke-IbrRestorePlan -Plan $planned.Plan -Source $script:Source -Catalog $script:Catalog -Map (& $plan).Map -RunRoot (Join-Path $TestDrive 'runs-update') -ResumeRunFolder $first.RunFolder -Confirm:$false
        $resumed = @($second.Report.items | Where-Object sourceId -eq ([string]$sourceItem.SourceId))[0]
        @($resumed.operations) | Should -Contain 'UPDATE (done before resume)'
        $resumed.status | Should -Be 'Succeeded'
        [string]$resumed.validation.status | Should -BeIn @('Verified', 'Partial')
        @($resumed.validation.undocumented) | Should -BeNullOrEmpty
    }
}
# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCASxi1G+14WDV2V
# Y5rV/aJmgX2+pfQwB3+JCcow563qdqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIMGPA8m+P2J+IJIqK7MwWS931fDBNCQVc7bx4brUvoAhMA0GCSqG
# SIb3DQEBAQUABIIBgAUZ0w0J4wiWFQif3S9qRZOS1Uhf2tJo6yB273D/9Tg6EeZi
# 8ko2M3Tm5LGdezx3MBg7FPJ1vC8CGVYRUq1QL8hZFql8f4BV11ziwLbJW7R5IjYl
# OmvbOeWvE9hFGi41oD++68SoKrw/s42Jb9ZgLkwYsBQBktzSyvFEacD+5JnDZGUh
# Nd1xK1dRiX6j+14dvTAveW5pFR3ol6Fq0FJ7PP7bgdESwujHt96/g9ySySybZAGy
# ohoJWXxFlCw1XCBfoeZiYe0Dm0f5lH28o9vxhjg8ETAj/jcCnObhclHsbcDnmDzO
# ukU+bcaeOeDq6nf4siAgG8jp7WxsoCfBuxONBzMgqvPK/mIcwzhK7u75GZOV5yES
# VH6xAwDJpDx82Ok2iwVbx4wyPUGGODmjzBggwuF2D/QJjwYRv8dxsGgZiWjsRci0
# oSdCOkNNHE/msR5SiJsQwRg45O4DT4kmvbNGHy9flE+/OOvca2GRYooT6lW97zyT
# NhEnQnqJWO5Hha7ts6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTFaMC8GCSqGSIb3DQEJBDEiBCBkh28mY0A9orogWtK166rXnWsMEgdRC67sVvZT
# XdtLgjANBgkqhkiG9w0BAQEFAASCAgCMUuqBo3kWub26QybDgwrM2Rb9DOX/8cDm
# kbtgLwJqDaTK3plA+r+BH/faUnj7UlO2dCgImMo9a2k0oZtJeqn6FIxf27vqWsVY
# z1OYLxb1yPy8iGvbO/2N9bieDJEAJIh9gb3fDB3tkmC+kmbPlWRsU/wDQCVcajiw
# RINc5jQnYOWr1lTMjAP3v3kcBaS+TQ1h36KE9AdrlnMrDMNuspDJj7ZFkrn0J6LX
# 9RIRU1LAdvINfZcw5BQmhaxkQEQgCY5SCvuCKrHl6lJdu1fMKBgjt1ShXyGT37MK
# 1aBWKHO9hzoB05IwZlQxXkxfJV1uFlnzCYC0UWBJcNhC0frQllg7JBekyZ/2vPBI
# 4qkAfDRilvBEMXCCKOMmjwlcfBHT1odEDYKXLof6+P9fREznvw1rASReWa20CLny
# KGaoJATLytuhp7NBhIvZClXcD0taTVN8Hm5ee/XVXDlFmr5dddX8eIshO8Hl0s5N
# fWxfK9xA6Q9CQGj0sjMPoONBcHIkZaVS3K403su345Uh62jNP8VpCTn1EQATm/Wz
# UX6RvrOE5cmxCF0u/uObtFhTSlB9I1cJ951cPTj+D+hHQACjSETUvgsX4r/kM5//
# nauxJ/Pd+IrhDUFsTe0MgFXw7NBXtv6TxZko7/6Z7et1NoquZ1UwqWRkEqogi5q9
# dBL83lx7cQ==
# SIG # End signature block
