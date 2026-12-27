#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of a creation that succeeds while a later write of the same creation fails
    (global-run11, Enrollment Status Page: POST accepted, setPriority refused with HTTP 400).
    The journal keeps the created id (CREATE Succeeded), records the failure as AFTER_CREATE,
    the journal match expects the object and the engine rollback deletes it. Nothing is
    written again.

.VERSION
    0.3.0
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
    $script:EspType = @($script:Catalog.types | Where-Object key -eq 'EnrollmentStatusPage')[0]
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:Key = 'beta /deviceManagement/deviceEnrollmentConfigurations'
    $script:SourceId = 'e0000024-0000-4000-8000-00000000a024_Windows10EnrollmentCompletionPageConfiguration'
    $script:Esp = [ordered]@{
        '@odata.type' = '#microsoft.graph.windows10EnrollmentCompletionPageConfiguration'; id = $script:SourceId; displayName = 'Contoso ESP'; description = 'Fictitious enrollment status page.'
        # Priority 2 on an empty tenant: Intune gives 1, so setPriority is sent (and refused by the fake, as in global-run11).
        priority = 2; version = 1; deviceEnrollmentConfigurationType = 'windows10EnrollmentCompletionPageConfiguration'; roleScopeTagIds = @('0')
        showInstallationProgress = $true; blockDeviceSetupRetryByUser = $false; allowDeviceResetOnInstallFailure = $false; allowLogCollectionOnInstallFailure = $false
        customErrorMessage = ''; installProgressTimeoutInMinutes = 60; allowDeviceUseOnInstallFailure = $false; selectedMobileAppIds = @(); trackInstallProgressForAutopilotOnly = $false
        disableUserStatusTrackingAfterFirstUser = $false; createdDateTime = '2026-12-18T09:00:00Z'; lastModifiedDateTime = '2026-12-18T09:00:00Z'
    }
    Initialize-IbrFakeWritableGraph -Empty -Groups @() -Mutate { param($store) $store.Collections[$script:Key] = [ordered]@{}; $store.Collections[$script:Key][$script:SourceId] = $script:Esp }
    $script:BackupPath = (Invoke-IbrBackup -Catalog $script:Catalog -Types @($script:EspType) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 21, 9, 0, 0, [DateTimeKind]::Utc))).Path

    function Invoke-EspRestore([string]$BackupPath = $script:BackupPath, [object[]]$Existing = @(), [switch]$PriorityAccepted) {
        $key = $script:Key; $others = @($Existing)
        Initialize-IbrFakeWritableGraph -Empty -Groups @() -Mutate { param($store) $store.Collections[$key] = [ordered]@{}; foreach ($o in $others) { $store.Collections[$key][$o.id] = $o } }.GetNewClosure()
        if (-not $PriorityAccepted) { $script:IbrFakeStore.ErrorPatterns['^POST beta /deviceManagement/deviceEnrollmentConfigurations/[^/]+/setPriority$'] = 400 }
        $source = Import-IbrRestoreSource -Path $BackupPath -Catalog $script:Catalog
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types @($script:EspType)
        $map = New-IbrReferenceMap -Source $source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant
        $plan = New-IbrRestorePlan -Source $source -Catalog $script:Catalog -Map $map -Mode 'MissingOnly' -TargetEnvironment Test -AllowUnvalidatedTypes
        $preview = @(Get-IbrPlanChangePreview -Plan $plan -Source $source -Map $map)
        $writes = Get-IbrPlanWritePattern -Plan $plan -Source $source -Preview $preview
        Set-IbrGraphWritePolicy -AllowedPattern @($writes.Allowed) -CreatePattern $writes.Create -Confirm:$false
        try { $run = Invoke-IbrRestorePlan -Plan $plan -Source $source -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $TestDrive ('runs-' + [guid]::NewGuid().ToString('N'))) -Confirm:$false }
        finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
        $script:LastPreview = $preview
        return $run
    }
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Creation done, later write of the creation refused' {
    BeforeAll { $script:Run = Invoke-EspRestore; $script:Journal = @(Read-IbrRestoreJournal -RunFolder $script:Run.RunFolder) }

    It 'creates the object once and fails the item on the refused priority' {
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Path -eq '/deviceManagement/deviceEnrollmentConfigurations' }).Count | Should -Be 1
        $item = @($script:Run.Report.items)[0]
        $item.status | Should -Be 'Failed'
        $item.targetId | Should -Not -BeNullOrEmpty
        @($script:IbrFakeStore.Collections[$script:Key].Keys) | Should -Contain $item.targetId
    }

    It 'records the creation as done with its target id, then the failure as AFTER_CREATE' {
        $created = @($script:Journal | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Succeeded' })
        $created.Count | Should -Be 1
        $created[0].targetId | Should -Be @($script:Run.Report.items)[0].targetId
        $created[0].refSeq | Should -Be @($script:Journal | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Started' })[0].seq
        $after = @($script:Journal | Where-Object { $_.operation -eq 'AFTER_CREATE' })
        $after.Count | Should -Be 1
        $after[0].status | Should -Be 'Failed'
        $after[0].targetId | Should -Be $created[0].targetId
        $after[0].refSeq | Should -Be $created[0].seq
        $after[0].httpStatus | Should -Be 400
        @($script:Journal | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Failed' }).Count | Should -Be 0
    }

    It 'lets the journal match expect the object (not an unknown creation)' {
        $evidence = Read-IbrJournalCreateEvidence -RunRoot (Split-Path -Path (Split-Path -Path $script:Run.RunFolder -Parent) -Parent) -TargetTenantId $script:TargetTenant
        $entry = @($evidence.Values)[0]
        @($entry.Succeeded).Count | Should -Be 1
        @($entry.Succeeded)[0].TargetId | Should -Be @($script:Run.Report.items)[0].targetId
        @($entry.Unknown).Count | Should -Be 0
    }

    It 'rolls the creation back with one DELETE of the created object' {
        $id = @($script:Run.Report.items)[0].targetId
        $before = $script:IbrFakeStore.Writes.Count
        Set-IbrGraphWritePolicy -AllowedPattern @(('^DELETE /beta/deviceManagement/deviceEnrollmentConfigurations/{0}$' -f [regex]::Escape($id))) -Confirm:$false
        try { $rollback = Invoke-IbrRestoreRollback -RunFolder $script:Run.RunFolder -Catalog $script:Catalog -VerifyAttempts 1 -VerifyDelaySeconds 0 -Confirm:$false }
        finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
        @($script:IbrFakeStore.Writes | Select-Object -Skip $before | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) | Should -Be @("DELETE /deviceManagement/deviceEnrollmentConfigurations/$id")
        @($script:IbrFakeStore.Collections[$script:Key].Keys) | Should -Not -Contain $id
        $null -ne $rollback | Should -BeTrue
    }
}

Describe 'Post-restore validation: root @odata.type of an item read from its typed collection' {
    BeforeAll {
        $script:MamType = @($script:Catalog.types | Where-Object key -eq 'AppProtectionPolicy')[0]
        $script:MamId = 'T_c0000029-0000-4000-8000-00000000a029'
        function Test-Mam([hashtable]$Read, [string]$Endpoint = '/deviceAppManagement/iosManagedAppProtections') {
            $body = $Read | ConvertTo-Json -Depth 5
            Set-IbrGraphTransport -Transport { param($M, $U, $B) if ($U -match '/assignments') { return '{"value":[]}' }; if ($U -match '/apps') { return '{"value":[]}' }; return $body }.GetNewClosure()
            $expected = [pscustomobject][ordered]@{ '@odata.type' = '#microsoft.graph.iosManagedAppProtection'; displayName = 'Contoso iOS app protection'; description = 'Fictitious.' }
            try { return Test-IbrRestoredItem -Type $script:MamType -Envelope ([pscustomobject]@{ object = $expected; ibr = [pscustomobject]@{ secretsNotExported = @(); references = @(); limitations = @() } }) -TargetId $script:MamId -Endpoint $Endpoint -ExpectedObject $expected }
            finally { Set-IbrGraphTransport -Transport $null }
        }
    }

    It 'knows which collections fix the type of their items' {
        Test-IbrCollectionODataType -Endpoint '/deviceAppManagement/iosManagedAppProtections' -ODataType '#microsoft.graph.iosManagedAppProtection' | Should -BeTrue
        Test-IbrCollectionODataType -Endpoint '/deviceAppManagement/androidManagedAppProtections' -ODataType '#microsoft.graph.iosManagedAppProtection' | Should -BeFalse
        Test-IbrCollectionODataType -Endpoint '/deviceAppManagement/managedAppPolicies' -ODataType '#microsoft.graph.iosManagedAppProtection' | Should -BeFalse
        Test-IbrCollectionODataType -Endpoint '/deviceAppManagement/iosManagedAppProtections' -ODataType 'iosManagedAppProtection' | Should -BeFalse
    }

    It 'verifies an item whose read omits the root @odata.type of its collection, and lists the normalization' {
        $result = Test-Mam -Read @{ id = $script:MamId; displayName = 'Contoso iOS app protection'; description = 'Fictitious.' }
        $result.status | Should -Be 'Verified'
        @($result.normalized) | Should -Contain '@odata.type'
    }

    It 'keeps a different root @odata.type as a difference' {
        $result = Test-Mam -Read @{ '@odata.type' = '#microsoft.graph.androidManagedAppProtection'; id = $script:MamId; displayName = 'Contoso iOS app protection'; description = 'Fictitious.' }
        $result.status | Should -Be 'Failed'
    }

    It 'keeps the absence as a difference when the collection does not fix the type' {
        $result = Test-Mam -Read @{ id = $script:MamId; displayName = 'Contoso iOS app protection'; description = 'Fictitious.' } -Endpoint '/deviceAppManagement/managedAppPolicies'
        $result.status | Should -Be 'Failed'
        @($result.undocumented) | Should -Contain '@odata.type (Missing)'
    }

    It 'keeps any other property difference' {
        $result = Test-Mam -Read @{ id = $script:MamId; displayName = 'Contoso iOS app protection'; description = 'Changed.' }
        $result.status | Should -Be 'Failed'
    }
}

Describe 'Rollback of a creation reconciled as Created (journal of an older engine: CREATE Failed without the target id)' {
    BeforeAll {
        $script:EspTarget = 'd0000024-0000-4000-8000-00000000b024_Windows10EnrollmentCompletionPageConfiguration'
        function New-ReconciledRun([string]$Outcome = 'Created', [switch]$ResumeConverted) {
            Initialize-IbrFakeWritableGraph -Empty -Groups @() -Mutate { param($store) $store.Collections[$script:Key] = [ordered]@{}; $copy = [ordered]@{} + $script:Esp; $copy.id = $script:EspTarget; $copy.displayName = 'IBR-TEST - Contoso ESP'; $copy.createdDateTime = [datetime]::UtcNow.ToString('o'); $store.Collections[$script:Key][$script:EspTarget] = $copy }
            $folder = Join-Path $TestDrive ('legacy-' + [guid]::NewGuid().ToString('N'))
            [void](New-Item -ItemType Directory -Path $folder)
            $common = @{ itemKey = 'EnrollmentStatusPage|' + $script:SourceId; typeKey = 'EnrollmentStatusPage'; sourceId = $script:SourceId; displayName = 'IBR-TEST - Contoso ESP'; endpoint = '/deviceManagement/deviceEnrollmentConfigurations' }
            Save-IbrJsonFile -Path (Join-Path $folder 'plan.json') -InputObject ([pscustomobject]@{ targetTenantId = $script:TargetTenant; mode = 'MissingOnly'; items = @([pscustomobject]@{ key = $common.itemKey; typeKey = $common.typeKey; sourceId = $common.sourceId; displayName = $common.displayName; action = 'Create'; targetId = '' }) }) -Confirm:$false
            & (Get-Module SmartM365.IntuneBackupRecovery.Restore) {
                param($folder, $common, $resume, $target)
                $writer = New-IbrJournalWriter -RunFolder $folder -RunId (Split-Path -Path $folder -Leaf)
                $started = Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CREATE'; status = 'Started' })
                [void](Add-IbrJournalEntry -Writer $writer -Data ($common + @{ operation = 'CREATE'; status = 'Failed'; refSeq = $started; createResult = 'Unknown'; httpStatus = 400; message = 'setPriority refused' }))
                if ($resume) { $script:IbrResumeMark = @{ writer = $writer; started = $started; common = $common; target = $target } }
            } $folder $common ([bool]$ResumeConverted) $script:EspTarget
            [void](Add-IbrCreateReconciliation -RunFolder $folder -Seq 1 -Outcome $Outcome -TargetId $(if ($Outcome -eq 'Created') { $script:EspTarget } else { '' }) -Evidence 'GET of the item on the test tenant' -Confirm:$false)
            if ($ResumeConverted) {
                & (Get-Module SmartM365.IntuneBackupRecovery.Restore) { $m = $script:IbrResumeMark; $m.writer.Seq = 3; [void](Add-IbrJournalEntry -Writer $m.writer -Data ($m.common + @{ operation = 'CREATE'; status = 'Succeeded'; targetId = $m.target; reversibility = 'ReversibleWithConfirmation'; refSeq = $m.started; message = 'Reconciled before resume.' })) }
            }
            return $folder
        }
    }

    It 'previews and performs one DELETE of the reconciled object, journal lines kept' {
        $folder = New-ReconciledRun
        $before = @(Get-Content -LiteralPath (Join-Path $folder 'journal.jsonl'))
        $preview = @(Get-IbrRollbackPreview -RunFolder $folder -Catalog $script:Catalog)
        @($preview | Where-Object { @($_.writes).Count -gt 0 } | ForEach-Object { @($_.writes) }) | Should -Be @("DELETE /beta/deviceManagement/deviceEnrollmentConfigurations/$script:EspTarget")
        $writesBefore = $script:IbrFakeStore.Writes.Count
        Set-IbrGraphWritePolicy -AllowedPattern @(('^DELETE /beta/deviceManagement/deviceEnrollmentConfigurations/{0}$' -f [regex]::Escape($script:EspTarget))) -Confirm:$false
        try { [void](Invoke-IbrRestoreRollback -RunFolder $folder -Catalog $script:Catalog -VerifyAttempts 1 -VerifyDelaySeconds 0 -Confirm:$false) }
        finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
        @($script:IbrFakeStore.Writes | Select-Object -Skip $writesBefore | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) | Should -Be @("DELETE /deviceManagement/deviceEnrollmentConfigurations/$script:EspTarget")
        @($script:IbrFakeStore.Collections[$script:Key].Keys) | Should -Not -Contain $script:EspTarget
        $after = @(Get-Content -LiteralPath (Join-Path $folder 'journal.jsonl'))
        @($after | Select-Object -First $before.Count) | Should -Be $before
        $journal = @(Read-IbrRestoreJournal -RunFolder $folder)
        @($journal | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Failed' }).Count | Should -Be 1
        @($journal | Where-Object { $_.operation -eq 'ROLLBACK_CREATE' -and $_.status -eq 'Succeeded' -and [int]$_.refSeq -eq 3 }).Count | Should -Be 1
    }

    It 'rolls nothing back for a creation reconciled as NotCreated' {
        $folder = New-ReconciledRun -Outcome NotCreated
        @(Get-IbrRollbackPreview -RunFolder $folder -Catalog $script:Catalog | ForEach-Object { @($_.writes) }).Count | Should -Be 0
    }

    It 'counts a reconciliation converted by a resume only once' {
        $folder = New-ReconciledRun -ResumeConverted
        @(Get-IbrRollbackSelectionModel -RunFolder $folder | Where-Object { [string]$_.operation -eq 'CREATE' }).Count | Should -Be 1
        @(Get-IbrRollbackPreview -RunFolder $folder -Catalog $script:Catalog | ForEach-Object { @($_.writes) }).Count | Should -Be 1
    }
}

Describe 'Enrollment Status Page priority given by Intune (probe24: setPriority with the current priority is refused)' {
    BeforeAll {
        $esp = Copy-IbrFakeValue $script:Esp
        $esp['priority'] = 1
        $key = $script:Key
        Initialize-IbrFakeWritableGraph -Empty -Groups @() -Mutate { param($store) $store.Collections[$key] = [ordered]@{}; $store.Collections[$key][$esp['id']] = $esp }.GetNewClosure()
        $script:BackupPriority1 = (Invoke-IbrBackup -Catalog $script:Catalog -Types @($script:EspType) -BackupRoot (Join-Path $TestDrive 'backups-p1') -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 21, 10, 0, 0, [DateTimeKind]::Utc))).Path
        $script:Other = [ordered]@{ '@odata.type' = '#microsoft.graph.windows10EnrollmentCompletionPageConfiguration'; id = 'e0000099-0000-4000-8000-00000000a099_Windows10EnrollmentCompletionPageConfiguration'; displayName = 'Contoso other ESP'; priority = 1; deviceEnrollmentConfigurationType = 'windows10EnrollmentCompletionPageConfiguration' }
    }

    It 'neither previews nor sends setPriority when Intune gives the priority of the backup' {
        $run = Invoke-EspRestore -BackupPath $script:BackupPriority1
        @($script:LastPreview[0].writes) | Should -Be @('POST /beta/deviceManagement/deviceEnrollmentConfigurations')
        $item = @($run.Report.items)[0]
        $item.status | Should -Be 'Succeeded'
        @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like '*/setPriority' }).Count | Should -Be 0
        $script:IbrFakeStore.Collections[$script:Key][$item.targetId]['priority'] | Should -Be 1
    }

    It 'previews and sends setPriority when another profile already holds that priority' {
        $run = Invoke-EspRestore -BackupPath $script:BackupPriority1 -Existing @($script:Other) -PriorityAccepted
        @($script:LastPreview[0].writes) | Should -Contain 'POST /beta/deviceManagement/deviceEnrollmentConfigurations/<new id>/setPriority'
        $item = @($run.Report.items | Where-Object action -eq 'Create')[0]
        $item.status | Should -Be 'Succeeded'
        @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like '*/setPriority' }).Count | Should -Be 1
        $script:IbrFakeStore.Collections[$script:Key][$item.targetId]['priority'] | Should -Be 1
    }
}
# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDZqU5K/hEtmbpf
# 6I6e5QQWJ+AThrAqrM/G0dAi4Q7SK6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIB3M4dCNvri8I3LmpZzEy7C7q55tz4Dr5vBe7qPtiltPMA0GCSqG
# SIb3DQEBAQUABIIBgBwfnAM0Unl81o6oWzYahJA6GpKwEmY9TK1SrrL/WbTRFTCg
# oPafQlGYFsf9MKZQcEN31X4nxFiwtPB7Tw1w9H3EeieHkm4qi/0pFFCmy/JGQSUm
# VU7jhWroHFeIxXx7jL0Ymn1plbeqMKe+eNGzOL3bC5kHkXdPaHpK7jDu1Ym1Flwx
# 9yvIXIaSPKLGO5p6z+6K/4/sAgdkEvRTQNKQIfllSxm/QdkTa4jHBxnbsQzf+5nG
# X2JQfTqFtOW2mgZdC0vi8mcHBzWDCtF5DFYxea/zLKpesXm63EWJWTQ0jkyw6HFR
# 7yso7dvEpTCfEDdiV+2JcqIvwQ70vMevyZGvybetVr6pkFFUXdgiuCw44q/Bqe2U
# dHAozNoDlZ/TkMmeeBRtsIE01B2ZkIS31kaOuafPIaLKzDz3EDOZMcQ2dsBvHMjq
# OolLCJU9UzIOKTrf7bVPpwg8PS6JgrukSdKA1ZTNUOIetoEoylmgbp8xyAiITzJm
# i9ab2roJt7x69y1MjKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQxMTEw
# MTRaMC8GCSqGSIb3DQEJBDEiBCBoG3BoxsHFKH5DfHulDSBVq2EkDiXrfy0XwOfX
# KpQGoTANBgkqhkiG9w0BAQEFAASCAgA4NcMJdUGIIC2jxYfvscneC1jVVQTxXIVZ
# vREw5JOllvVBAAlMiHCWHiN0A2hEnlIcWSaFY1h97+g92sNnUSRJKMOqJhciLVot
# hW1tpn6Lzr6ndUq7fGlYZrVwShiuyskILzYixHhatWLHK+uz+ZnAmo3WUMUxeCYO
# gdSNfmd+Lh+oBEyQsijnpZJeltBFiu5FtF0orzj+WNR68oczmN+G8t+MxqtQwRFa
# kdpwLAxave76yt9FGQHcVCQbVcBPI/ox91oIVE0fTqV0NX4PLg0porqG+AtIqp47
# NwG/XhWqVxWIcK992CGYeZU3LCg8M8R/hcVksS0GaZs292/H89hcCUHYHPdZ7AIO
# tyijub5eYN62JG7susqlyTd7TI6tT8W+49G7VsSwc3qbBl7nI2L3Xl3doB0ms4xo
# sq12elTsnoMtb090wXa0DfYrTdwHfOryneBV4V/rdzZVrj4KDfUsqj7nWemG2IFb
# 3ZXWcUJqE34T5j2+V8BFWhv9MGBk6uXi4tBbBeA56gwDDncmpaFUqblOlcDw2dgU
# NCMWpzScwQW4LZokRil5I6CIbnZmA9CdPLj4JkpH8gowRIo32yHEH+NSSzgNBX9N
# wMUJjuTnCcBgkwD040/opatNTZ7Va47oUxhNlhfvFm00R8WBwiP5O1NMFfd1gqTI
# iANrYMDL/w==
# SIG # End signature block
