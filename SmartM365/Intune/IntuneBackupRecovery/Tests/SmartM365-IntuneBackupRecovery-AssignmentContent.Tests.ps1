#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the content of an assignment (schedule and remediation switch of type 20,
    app settings of types 26 to 28): a difference is shown before any write, Replace writes the
    values of the backup, Merge keeps the ones of the target and says so, and the result is never
    Verified while a difference remains.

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
    $script:Id = 'c0000020-0000-4000-8000-00000000a020'
    $script:G1 = '77777777-0000-4000-8000-000000000001'
    $script:G2 = '77777777-0000-4000-8000-000000000002'

    # Fictitious objects of each type; Content builds what the assignment carries besides its target (V = variant).
    $daily = { param($V) [ordered]@{ runRemediationScript = ($V -ne 'NoRun'); runSchedule = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceHealthScriptDailySchedule'; interval = $(if ($V -eq 'B') { 7 } else { 1 }); useUtc = $false; time = '01:00:00.0000000' } } }
    $app = { param($Kind) { param($V) [ordered]@{ intent = 'required'; settings = [ordered]@{ '@odata.type' = $Kind; notifications = $(if ($V -eq 'B') { 'hideAll' } else { 'showAll' }) } } }.GetNewClosure() }
    $script:Case = @{
        Remediation       = @{ Object = [ordered]@{ displayName = 'Contoso fix'; description = 'd'; publisher = 'Contoso'; runAsAccount = 'system'; enforceSignatureCheck = $false; runAs32Bit = $false; roleScopeTagIds = @('0'); isGlobalScript = $false; detectionScriptContent = 'ZQ=='; remediationScriptContent = 'ZQ==' }; Content = $daily }
        AppWithoutContent = @{ Object = [ordered]@{ '@odata.type' = '#microsoft.graph.winGetApp'; displayName = 'Contoso store app'; description = 'd'; publisher = 'Contoso'; packageIdentifier = 'CONTOSO1'; roleScopeTagIds = @('0'); publishingState = 'published' }; Content = (& $app '#microsoft.graph.winGetAppAssignmentSettings') }
        AppWithContent    = @{ Object = [ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; displayName = 'Contoso Win32'; description = 'd'; publisher = 'Contoso'; fileName = 'a.intunewin'; roleScopeTagIds = @('0'); publishingState = 'published' }; Content = (& $app '#microsoft.graph.win32LobAppAssignmentSettings') }
        AppStoreSynced    = @{ Object = [ordered]@{ '@odata.type' = '#microsoft.graph.iosVppApp'; displayName = 'Contoso VPP'; description = 'd'; publisher = 'Contoso'; bundleId = 'com.contoso.app'; roleScopeTagIds = @('0'); publishingState = 'published' }; Content = (& $app '#microsoft.graph.iosVppAppAssignmentSettings') }
    }

    function Get-CaseType([string]$Key) { return @($script:Catalog.types | Where-Object key -eq $Key)[0] }
    function New-CaseAssignment([string]$Key, [string]$Variant, [string]$Group = $script:G1) {
        $entry = [ordered]@{ id = ('{0}:{1}' -f $script:Id, $Group); target = [ordered]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = $Group } }
        $content = & $script:Case[$Key].Content $Variant
        foreach ($name in $content.Keys) { $entry[$name] = $content[$name] }
        return $entry
    }
    # Fake tenant with the object and the given assignments.
    function Set-CaseTenant([string]$Key, [object[]]$Assignment) {
        $script:Collection = 'beta ' + [string]@((Get-CaseType $Key).endpoints)[0].path
        $script:Body = [ordered]@{ id = $script:Id }
        foreach ($name in $script:Case[$Key].Object.Keys) { $script:Body[$name] = $script:Case[$Key].Object[$name] }
        Initialize-IbrFakeWritableGraph -Empty -Groups @(@{ id = $script:G1; displayName = 'Contoso Devices'; securityEnabled = $true }, @{ id = $script:G2; displayName = 'Contoso Users'; securityEnabled = $true }) -Mutate {
            param($store)
            $store.Collections[$script:Collection] = [ordered]@{}
            $store.Collections[$script:Collection][$script:Id] = $script:Body
        }
        Set-IbrFakeChildList -ItemKey ('{0}/{1}' -f $script:Collection, $script:Id) -Suffix 'assignments' -Values $Assignment
    }
    function Get-CaseTarget { return @(@(Get-IbrFakeChildList -ItemKey ('{0}/{1}' -f $script:Collection, $script:Id) -Suffix 'assignments') | ForEach-Object { $_ } | ForEach-Object { $_ | ConvertTo-Json -Depth 10 | ConvertFrom-Json }) }
    function New-CaseBackup([string]$Key) {
        return (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Get-CaseType $Key) -BackupRoot (Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))) -TenantId $script:Tenant).Path
    }
    function New-CasePlan([string]$Key, [string]$Path, [string]$AssignmentMode, [string]$Mode = '') {
        $source = Import-IbrRestoreSource -Path $Path -Catalog $script:Catalog
        $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types @(Get-CaseType $Key)) -TargetTenantId $script:Tenant
        if (-not $Mode) { $Mode = if ($Key -in @('AppWithContent', 'AppStoreSynced')) { 'AssignmentsOnly' } else { 'MissingAndUpdate' } }
        $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode $Mode -AssignmentMode $AssignmentMode -TargetEnvironment Test -AllowUnvalidatedTypes
        return [pscustomobject]@{ Plan = $plan; Source = $source; Map = $map; Preview = @(Get-IbrPlanChangePreview -Plan $plan -Source $source -Map $map)[0] }
    }
    # Runs the plan with the write policy of its preview, as the command line and the window do.
    function Invoke-CaseRun($Planned, [string]$Resume = '') {
        $writes = Get-IbrPlanWritePattern -Plan $Planned.Plan -Source $Planned.Source -Preview @($Planned.Preview)
        $allowed = @($writes.Allowed); if ($allowed.Count -eq 0) { $allowed = @('^$') }
        $before = $script:IbrFakeStore.Writes.Count
        Set-IbrGraphWritePolicy -AllowedPattern $allowed -CreatePattern $writes.Create -Confirm:$false
        try { $run = Invoke-IbrRestorePlan -Plan $Planned.Plan -Source $Planned.Source -Catalog $script:Catalog -Map $Planned.Map -RunRoot (Join-Path $TestDrive 'runs') -ResumeRunFolder $Resume -AssignmentVerifyDelaySeconds 0 -Confirm:$false }
        finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
        return [pscustomobject]@{ Run = $run; Item = @($run.Report.items)[0]; Writes = @($script:IbrFakeStore.Writes | Select-Object -Skip $before) }
    }
    $script:Path = @{ Remediation = 'runSchedule.interval (Changed)'; AppWithoutContent = 'settings.notifications (Changed)'; AppWithContent = 'settings.notifications (Changed)'; AppStoreSynced = 'settings.notifications (Changed)' }
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Content of an assignment: <_>' -ForEach @('Remediation', 'AppWithoutContent', 'AppWithContent', 'AppStoreSynced') {
    BeforeEach {
        $script:Key = $_
        Set-CaseTenant $script:Key @(New-CaseAssignment $script:Key 'A')
        $script:Backup = New-CaseBackup $script:Key
    }

    It 'Replace shows the difference, writes the values of the backup, then finds nothing to write' {
        Set-CaseTenant $script:Key @(New-CaseAssignment $script:Key 'B')
        $planned = New-CasePlan $script:Key $script:Backup 'Replace'
        $planned.Preview.status | Should -Be 'WillWrite'
        @($planned.Preview.assignmentsChanged).Count | Should -Be 1
        $planned.Preview.assignmentsChanged[0] | Should -BeLike ('*{0}*' -f $script:Path[$script:Key])
        @($planned.Preview.assignmentsKept).Count | Should -Be 0
        @($planned.Preview.writes) | Should -HaveCount 1
        $planned.Preview.writes[0] | Should -BeLike 'POST */assign'

        $result = Invoke-CaseRun $planned
        $result.Item.operations | Should -Contain 'ASSIGN'
        # Type 27 is always Partial (its content is not restored), whatever its assignments.
        $expected = if ($script:Key -eq 'AppWithContent') { 'Partial' } else { 'Verified' }
        $result.Item.validation.status | Should -Be $expected
        @($result.Item.validation.undocumented).Count | Should -Be 0
        @($result.Item.limitations | Where-Object { $_ -like '*kept with the values*' }).Count | Should -Be 0
        @(Compare-IbrAssignmentContent -Expected @(Get-CaseTarget)[0] -Actual (New-CaseAssignment $script:Key 'A' | ConvertTo-Json -Depth 10 | ConvertFrom-Json)).Count | Should -Be 0

        $again = New-CasePlan $script:Key $script:Backup 'Replace'
        $again.Preview.status | Should -Be 'NoChange'
        $second = Invoke-CaseRun $again
        $second.Writes.Count | Should -Be 0
        $second.Item.validation.status | Should -Be $expected
    }

    It 'the rollback of Replace shows and puts back the values of the target' {
        Set-CaseTenant $script:Key @(New-CaseAssignment $script:Key 'B')
        $result = Invoke-CaseRun (New-CasePlan $script:Key $script:Backup 'Replace')
        $preview = @(Get-IbrRollbackPreview -RunFolder $result.Run.RunFolder -Catalog $script:Catalog)[0]
        $preview.status | Should -Be 'WillWrite'
        @($preview.changes)[0] | Should -BeLike ('assignment values put back: *{0}*' -f $script:Path[$script:Key])
        $rollback = Invoke-IbrRestoreRollback -RunFolder $result.Run.RunFolder -Catalog $script:Catalog -VerifyDelaySeconds 0 -Confirm:$false
        $rollback.Items[0].verification | Should -Be 'Verified'
        @(Compare-IbrAssignmentContent -Expected @(Get-CaseTarget)[0] -Actual (New-CaseAssignment $script:Key 'B' | ConvertTo-Json -Depth 10 | ConvertFrom-Json)).Count | Should -Be 0
        @(Get-IbrRollbackVerificationState -RunFolder $result.Run.RunFolder).Count | Should -BeGreaterThan 0
    }

    It 'Merge writes nothing, keeps the values of the target and says it: Partial, never Verified' {
        Set-CaseTenant $script:Key @(New-CaseAssignment $script:Key 'B')
        $planned = New-CasePlan $script:Key $script:Backup 'Merge'
        $planned.Preview.status | Should -Be 'NoChange'
        @($planned.Preview.limitations | Where-Object { $_ -like ('Assignment *Contoso Devices* kept with the values of the target*Merge mode*{0}*' -f $script:Path[$script:Key]) }).Count | Should -Be 1
        $result = Invoke-CaseRun $planned
        $result.Writes.Count | Should -Be 0
        $result.Item.validation.status | Should -Be 'Partial'
        @($result.Item.limitations | Where-Object { $_ -like '*kept with the values of the target*' }).Count | Should -Be 1
        $result.Run.Status | Should -Be 'CompletedWithWarnings'
        @(Compare-IbrAssignmentContent -Expected @(Get-CaseTarget)[0] -Actual (New-CaseAssignment $script:Key 'B' | ConvertTo-Json -Depth 10 | ConvertFrom-Json)).Count | Should -Be 0
    }

    It 'the plan shown in the window carries the difference, in both modes' {
        Set-CaseTenant $script:Key @(New-CaseAssignment $script:Key 'B')
        foreach ($mode in 'Merge', 'Replace') {
            $planned = New-CasePlan $script:Key $script:Backup $mode
            $before = $script:IbrFakeStore.Writes.Count
            $notes = Get-IbrPlanAssignmentNote -Plan $planned.Plan -Source $planned.Source -Map $planned.Map
            @($notes.Values | ForEach-Object { $_ } | Where-Object { $_ -like ('*{0}*' -f $script:Path[$script:Key]) }).Count | Should -Be 1 -Because $mode
            $script:IbrFakeStore.Writes.Count | Should -Be $before
        }
        Set-CaseTenant $script:Key @(New-CaseAssignment $script:Key 'A')
        $same = New-CasePlan $script:Key $script:Backup 'Merge'
        (Get-IbrPlanAssignmentNote -Plan $same.Plan -Source $same.Source -Map $same.Map).Count | Should -Be 0
    }

    It 'the comparison of two backups reports it' {
        $left = Open-IbrBackupSource -Path $script:Backup -Catalog $script:Catalog
        Set-CaseTenant $script:Key @(New-CaseAssignment $script:Key 'B')
        $right = Open-IbrBackupSource -Path (New-CaseBackup $script:Key) -Catalog $script:Catalog
        $item = @((Compare-IbrBackupSource -Reference $left -Difference $right -Catalog $script:Catalog).items)[0]
        $item.status | Should -Be 'Changed'
        @($item.differences | Where-Object { $_ -like ('assignment changed: *{0}*' -f $script:Path[$script:Key]) }).Count | Should -Be 1
    }
}

Describe 'Content of an assignment: mixed lists, resume and values changed by Intune' {
    BeforeEach {
        Set-CaseTenant 'Remediation' @((New-CaseAssignment 'Remediation' 'A'), (New-CaseAssignment 'Remediation' 'A' $script:G2))
        $script:Backup = New-CaseBackup 'Remediation'
    }

    It 'Merge adds the missing assignment, keeps the other one with its own values and stays Partial' {
        Set-CaseTenant 'Remediation' @(New-CaseAssignment 'Remediation' 'B')
        $planned = New-CasePlan 'Remediation' $script:Backup 'Merge'
        $planned.Preview.status | Should -Be 'WillWrite'
        @($planned.Preview.assignmentsAdded).Count | Should -Be 1
        @($planned.Preview.assignmentsChanged).Count | Should -Be 0
        $result = Invoke-CaseRun $planned
        $result.Item.validation.status | Should -Be 'Partial'
        $target = @(Get-CaseTarget)
        $target.Count | Should -Be 2
        @($target | Where-Object { $_.target.groupId -eq $script:G1 })[0].runSchedule.interval | Should -Be 7
        @($target | Where-Object { $_.target.groupId -eq $script:G2 })[0].runSchedule.interval | Should -Be 1

        # A resumed run says the same thing about the assignment it did not write.
        $resumed = Invoke-CaseRun $planned $result.Run.RunFolder
        $resumed.Writes.Count | Should -Be 0
        $resumed.Item.operations | Should -Contain 'ASSIGN (done before resume)'
        $resumed.Item.validation.status | Should -Be 'Partial'
    }

    It 'ends Failed when runRemediationScript true is sent and Intune returns false (type 20, condition of its Full level)' {
        $script:IbrFakeStore.Collections[$script:Collection].Clear()
        $planned = New-CasePlan 'Remediation' $script:Backup 'Merge'
        $planned.Plan.items[0].action | Should -Be 'Create'
        $stored = ConvertTo-Json -InputObject @{ value = @((New-CaseAssignment 'Remediation' 'NoRun'), (New-CaseAssignment 'Remediation' 'NoRun' $script:G2)) } -Depth 10 -Compress
        $script:IbrFakeStore.ErrorPatterns['^GET beta /deviceManagement/deviceHealthScripts/[^/]+/assignments'] = '200|' + $stored
        $result = Invoke-CaseRun $planned
        $sent = @($result.Writes | Where-Object { $_.Path -like '*/assign' })[0].Body
        @($sent.deviceHealthScriptAssignments | ForEach-Object { $_.runRemediationScript }) | Should -Be @($true, $true)
        $result.Item.validation.status | Should -Be 'Failed'
        @($result.Item.validation.undocumented) -join ' ' | Should -BeLike '*assignment changed: *runRemediationScript (Changed)*'
        $result.Run.Status | Should -Be 'CompletedWithErrors'
    }

    It 'fails the validation when Intune keeps another value than the one sent' {
        Set-CaseTenant 'Remediation' @(New-CaseAssignment 'Remediation' 'B')
        $planned = New-CasePlan 'Remediation' $script:Backup 'Replace'
        $run = (Invoke-CaseRun $planned).Run
        $sourceItem = @($planned.Source.Items)[0]
        Set-CaseTenant 'Remediation' @((New-CaseAssignment 'Remediation' 'NoRun'), (New-CaseAssignment 'Remediation' 'A' $script:G2))
        $check = Test-IbrRestoredItem -Type $sourceItem.Type -Envelope $sourceItem.Envelope -TargetId $script:Id -Endpoint ([string]$run.Items[0].endpoint) -ExpectedObject $null -ExpectedAssignment @($sourceItem.Assignments) -AssignmentMode 'Merge'
        $check.status | Should -Be 'Failed'
        @($check.undocumented)[0] | Should -BeLike 'assignment changed: *runRemediationScript (Changed)'
    }
}

Describe 'Compare-IbrAssignmentContent' {
    BeforeAll { function ConvertFrom-Text([string]$Json) { return ($Json | ConvertFrom-Json) } }

    It 'takes null, {} and an object without any value as the same: <Left> and <Right>' -ForEach @(
        @{ Left = '{"settings":{}}'; Right = '{"settings":null}' }
        @{ Left = '{"settings":null}'; Right = '{"intent":"required"}' }
        @{ Left = '{"settings":null}'; Right = '{"settings":{"@odata.type":"#microsoft.graph.iosStoreAppAssignmentSettings","isRemovable":null,"vpnConfigurationId":null}}' }
    ) {
        @(Compare-IbrAssignmentContent -Expected (ConvertFrom-Text $Left) -Actual (ConvertFrom-Text $Right)).Count | Should -Be 0
        @(Compare-IbrAssignmentContent -Expected (ConvertFrom-Text $Right) -Actual (ConvertFrom-Text $Left)).Count | Should -Be 0
    }

    It 'ignores the identity and what Intune writes itself, and reports a property it does not know' {
        $left = ConvertFrom-Text '{"id":"1","source":"direct","sourceId":"a","lastModifiedDateTime":"2026-12-01T00:00:00Z","target":{"groupId":"g"},"intent":"required"}'
        $right = ConvertFrom-Text '{"id":"2","source":"direct","sourceId":"b","lastModifiedDateTime":"2026-12-02T00:00:00Z","target":{"groupId":"h"},"intent":"available"}'
        @(Compare-IbrAssignmentContent -Expected $left -Actual $right).Count | Should -Be 0
        $right | Add-Member -NotePropertyName newOption -NotePropertyValue 'on'
        @(Compare-IbrAssignmentContent -Expected $left -Actual $right) | Should -Be @('newOption (Extra)')
    }

    It 'gives the path and the kind, never the value' {
        $text = @(Compare-IbrAssignmentContent -Expected (ConvertFrom-Text '{"settings":{"vpnConfigurationId":"secret-value"}}') -Actual (ConvertFrom-Text '{"settings":{"vpnConfigurationId":"other-value"}}')) -join ' '
        $text | Should -Be 'settings.vpnConfigurationId (Changed)'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBGUaqrgfuFcF+c
# Rz6NBBCvY1yHrap7BVmZZCE97nTeDaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIFWq4x+QS5Z0DNZU1e+A5RQtcwwsEs6tjp1m0sRAkbtuMA0GCSqG
# SIb3DQEBAQUABIIBgBOakHIQBAL0ySBDX0Lm9/oq43auHTENOQ3OFT6Y4O6kkTlH
# dpwDZ0ELp8sYb4a9LV5sa2Yhp/oTbvMF8wKuljF/7Md4rP71pvyfYYLwV8VOBbwr
# 9tXlFzLT1BuVI5VdEw+CV3R6POXF7jvl2sxMWMhQhscO2tDFQ+QWm81yB/w5lgqz
# mm77qZZSQnnQNyphqvsg1hYeBmeHpd3NCKDl4RZmlTIj2RzQfUaYGk8zZVn+EfyY
# dDsrgwBtv35Xf3OuQ5/oRaYrPc0l6I0nvjh/w06Pm861FOpOckIqGsufaxlZGHOP
# tEyCL73w//rV8ktLDiFarXW484Poocn/S3CauZ/kh6a8Uwo2pjTFH19TNDPI61i5
# NSHSjAl54f0xPCyYluIHmSpROXj/hp15NMA09tsGink43oU9afFreyEAoaxBN0Vw
# y1WJRX54kV+rRZrBx15YuX79vlo5dJOSP6TW/xtxi04Jo8UGVFY9fKFpaHFPh/WC
# rc+FxeuaHf3EnmwC/qGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MDhaMC8GCSqGSIb3DQEJBDEiBCAJSfep0KgUOcGoROgyRu+Ni5mOi3/9rcoWsDug
# tH7tyzANBgkqhkiG9w0BAQEFAASCAgBnBVViJV9J2HkHI6D83KSxpAAnQPxx3b7S
# p6NwvS725jaoh48YR8KvkRVlTFaHOaM9OEHiT37p5UapkiKstOAHdbML1Ec+bwBc
# /5BPm0r0MvugISpB9ZBfVkc27mqWedBKnWLv1gmogy+AUXSxfRXfOT3IfVVJXaTC
# u+4t5ETCcPIQaKXkJhpySisPTLPxW7x5kg/IMBNImvwv46fE1NWzDRFCPgei+DvT
# aHyE95B5m8Lifh5u2CUYuQjY7wmpZ5X7zxl6r/INxLvJG8IbzfJKwCl9HHYjwUnH
# vV8AqWa2sArldHb/vjg89ByoLw8nDsrvUpJuG139WYokbZVXBoCVtPfW+4WQ1/FS
# qDWPgMAw3hr9kmkNsEuhu9JczrmzJqnghhra+vTPJe8hyc6CbNic8hf663mxnog7
# l5EKIOogN9puH9msm+XG6uy+rob/IMkpfvuKyT0tWmseESFzANkPxNGVdYo0Zr73
# BU9QIu8HsDzAEltN9zZW1TUCl1VUCEMWk1ANuLsAK48hU/eEATXtEVDJJxe5wa6x
# +uXuezZZ8wGcEWQYdtQ2891RjADy7YaHzo+7oc0hOkbRRY7X78B5sCIif1mXHsjY
# cJ+pPQyUMQmGpeAPJhCawYiGoRAwKEcDzKCqOFXdeHa8SjDax3lpwkQ4H5KuRMvm
# /8S0b9G4UA==
# SIG # End signature block
