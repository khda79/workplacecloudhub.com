#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline rehearsal of the step 1 campaign (VALIDATION-MATRIX section 5.1): app categories,
    scope tags, assignment filters, compliance scripts and notification message templates.
    Synthetic backups S11 and S12 are written by the synthetic backup tool, then each type runs
    D1 to D6 with the live validation tools (dry run, then -Execute) against the stateful fake
    tenant. No network request is sent.

.DESCRIPTION
    Per object, restored alone with -IncludeKey (the IBR-TEST - Tag prerequisite in the backup is
    never written):
    D1 create from S11 (MissingOnly), scope tags mapped by name, validation, idempotence;
    D2 update from S12 (MissingAndUpdate), validation, idempotence (the app category has no
    updatable property: NoChange, nothing written);
    D3 rollback of D2 (ROLLBACK_UPDATE), S11 read back;
    D4 rollback of D1 (ROLLBACK_CREATE), object absent;
    D5 read-only verification of the D1 run.
    The fake tenant holds the IBR-TEST - Tag prerequisite with a target id that differs from the
    fictitious source id of the backups.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    Import-Module (Join-Path $script:AppRoot 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveValidation.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:LiveRoot = Join-Path $TestDrive 'live'
    $script:RunRoot = Join-Path $TestDrive 'runs'
    $script:Counter = 0

    $tool = Join-Path $script:AppRoot 'Tools\SyntheticBackups\SmartM365-IntuneBackupRecovery-New-SyntheticBackup.ps1'
    $script:Backup = @{}
    foreach ($scenario in @('S11', 'S12')) {
        $root = Join-Path $TestDrive "synthetic-$scenario"
        $null = & pwsh -NoProfile -File $tool -Scenario $scenario -OutputRoot $root 2>&1
        if ($LASTEXITCODE -ne 0) { throw "Synthetic backup $scenario failed (exit $LASTEXITCODE)." }
        $folder = @(Get-ChildItem -LiteralPath $root -Directory | Get-ChildItem -Directory)[0].FullName
        $script:Backup[$scenario] = Import-IbrRestoreSource -Path $folder -Catalog $script:Catalog
    }

    Initialize-IbrFakeWritableGraph -Empty -Groups @()
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    $script:TagId = [string](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/roleScopeTags' -Api beta -Body @{ displayName = 'IBR-TEST - Tag'; description = ''; isBuiltIn = $false }).id
    $script:IbrFakeStore.Writes.Clear()
    $script:Inventory = Join-Path $TestDrive 'prerequisites.json'
    Save-IbrJsonFile -Path $script:Inventory -Confirm:$false -InputObject ([pscustomobject]@{ tenantId = $script:TargetTenant; objects = @([pscustomobject]@{ key = 'scopetag-tag'; kind = 'ScopeTag'; id = $script:TagId; displayName = 'IBR-TEST - Tag' }) })

    # One row per object of the campaign: the item key in the backups, the collection, the update.
    $script:Objects = @(
        @{ Type = 'AppCategory'; SourceId = 'a1b2c3d4-0011-4000-8000-1b7e57000101'; Path = '/beta/deviceAppManagement/mobileAppCategories'; Updates = $false }
        @{ Type = 'ScopeTag'; SourceId = '911'; Path = '/beta/deviceManagement/roleScopeTags'; Updates = $true }
        @{ Type = 'AssignmentFilter'; SourceId = 'a1b2c3d4-0011-4000-8000-1b7e57000103'; Path = '/beta/deviceManagement/assignmentFilters'; Updates = $true }
        @{ Type = 'DeviceComplianceScript'; SourceId = 'a1b2c3d4-0011-4000-8000-1b7e57000104'; Path = '/beta/deviceManagement/deviceComplianceScripts'; Updates = $true }
        @{ Type = 'NotificationMessageTemplate'; SourceId = 'a1b2c3d4-0011-4000-8000-1b7e57000105'; Path = '/beta/deviceManagement/notificationMessageTemplates'; Updates = $true; Child = 'localizedNotificationMessages'; Children = 2; ChangedLocales = @('en-US') }
    )

    function New-CampaignRun([string]$Name) { $script:Counter++; New-IbrLiveRun -OutputRoot $script:LiveRoot -TenantId $script:TargetTenant -Scenario ('{0}-{1}' -f $Name, $script:Counter) -Confirm:$false }
    function Invoke-SimpleRestore([string]$Scenario, [hashtable]$Object, [hashtable]$Arguments) {
        $all = @{ Run = (New-CampaignRun -Name ($Scenario + '-' + $Object.Type)); Catalog = $script:Catalog; Source = $script:Backup[$Scenario]; TargetTenantId = $script:TargetTenant; RunRoot = $script:RunRoot; IncludeKey = @('{0}|{1}' -f $Object.Type, $Object.SourceId); PrerequisiteInventory = $script:Inventory } + $Arguments
        $output = @(Invoke-IbrLiveRestoreScenario @all -Confirm:$false)
        $output.Count | Should -Be 1
        return $output[0]
    }
    function Invoke-SimpleRollback([string]$RunFolder, [hashtable]$Arguments) {
        $sha = (Get-FileHash -LiteralPath (Join-Path $RunFolder 'journal.jsonl') -Algorithm SHA256).Hash
        $all = @{ Catalog = $script:Catalog; RunFolder = $RunFolder; TargetTenantId = $script:TargetTenant; ExpectedJournalSha256 = $sha; PrerequisiteInventory = $script:Inventory; VerifyDelaySeconds = 0 } + $Arguments
        $dry = Invoke-IbrLiveRollbackScenario -Run (New-CampaignRun -Name 'rollback-dry') @all -Confirm:$false
        $dry.status | Should -Be 'DryRunPassed' -Because (@($dry.problems) -join '; ')
        return Invoke-IbrLiveRollbackScenario -Run (New-CampaignRun -Name 'rollback') @all -Execute -Confirm:$false
    }
    function Get-NewWrite([int]$Before) { @($script:IbrFakeStore.Writes | Select-Object -Skip $Before) }
    function Get-WriteText([int]$Before) { @(Get-NewWrite $Before | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) }
}

AfterAll {
    Set-IbrGraphTransport -Transport $null
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
    Clear-IbrFakeGraph
}

Describe 'Step 1 campaign: synthetic backups S11 and S12' {
    It 'hold the five types, IBR-TEST names and fictitious ids only, no problem' {
        foreach ($scenario in @('S11', 'S12')) {
            $source = $script:Backup[$scenario]
            @($source.Items.TypeKey | Sort-Object -Unique) | Should -Be @('AppCategory', 'AssignmentFilter', 'DeviceComplianceScript', 'NotificationMessageTemplate', 'ScopeTag')
            @($source.Items | Where-Object { $_.DisplayName -notlike 'IBR-TEST - *' -and $_.DisplayName -ne 'Default' }).Count | Should -Be 0
            @($source.Items | Where-Object { $_.Problems.Count -gt 0 }).Count | Should -Be 0
        }
        $template = @($script:Backup['S11'].Items | Where-Object TypeKey -eq 'NotificationMessageTemplate')[0]
        @($template.Envelope.object.localizedNotificationMessages.locale | Sort-Object) | Should -Be @('en-US', 'fr-FR')
    }

    It 'S12 differs from S11 on every type with an updatable property, and only there' {
        foreach ($object in $script:Objects) {
            $key = '{0}|{1}' -f $object.Type, $object.SourceId
            $a = ConvertTo-Json -InputObject (@($script:Backup['S11'].Items | Where-Object Key -eq $key)[0].Envelope.object) -Depth 30 -Compress
            $b = ConvertTo-Json -InputObject (@($script:Backup['S12'].Items | Where-Object Key -eq $key)[0].Envelope.object) -Depth 30 -Compress
            ($a -ne $b) | Should -Be $object.Updates -Because $object.Type
        }
    }
}

Describe 'Step 1 campaign: one object read and written at a time' {
    It 'reads only the types of the selected object and those it refers to' {
        $app = @(Get-IbrLiveInventoryType -Catalog $script:Catalog -Source $script:Backup['S11'] -IncludeKey @('AppCategory|a1b2c3d4-0011-4000-8000-1b7e57000101'))
        @($app.key) | Should -Be @('AppCategory')
        $filter = @(Get-IbrLiveInventoryType -Catalog $script:Catalog -Source $script:Backup['S11'] -IncludeKey @('AssignmentFilter|a1b2c3d4-0011-4000-8000-1b7e57000103'))
        @($filter.key | Sort-Object) | Should -Be @('AssignmentFilter', 'ScopeTag')
        @(Get-IbrLiveInventoryType -Catalog $script:Catalog -Source $script:Backup['S11']).Count | Should -Be 5
        (Get-IbrLiveScope -ReadType $app) | Should -Not -Contain 'DeviceManagementScripts.Read.All'
    }

    It 'D1 dry run of the app category passes when the compliance scripts of the backup cannot be read (HTTP 403 seen on the test tenant)' {
        $inner = Get-IbrGraphTransport
        $newError = ${function:New-IbrFakeHttpException}
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if (([Uri]$Uri).AbsolutePath -like '*/deviceComplianceScripts*') { throw (& $newError -StatusCode 403 -Message 'Application must have one of the following scopes: DeviceManagementScripts.Read.All') }
            & $inner $Method $Uri $Body
        }.GetNewClosure()
        try {
            $object = @($script:Objects | Where-Object { $_.Type -eq 'AppCategory' })[0]
            $dry = Invoke-SimpleRestore -Scenario S11 -Object $object -Arguments @{ Mode = 'MissingOnly'; ExpectedAction = @('Create:AppCategory'); ExpectedWrite = @("POST $($object.Path)") }
        }
        finally { Set-IbrGraphTransport -Transport $inner }
        $dry.status | Should -Be 'DryRunPassed' -Because (@($dry.problems) -join '; ')
    }

    It 'compliance scripts need the DeviceManagementScripts permissions (Graph answer on the test tenant)' {
        $type = @($script:Catalog.types | Where-Object key -eq 'DeviceComplianceScript')[0]
        @($type.readPermissions) | Should -Be @('DeviceManagementScripts.Read.All')
        @($type.writePermissions) | Should -Be @('DeviceManagementScripts.ReadWrite.All')
    }
}
Describe 'Notification template messages: no write without a change' {
    It 'an identical message is not written again; a changed or missing property is' {
        $spec = [pscustomobject]@{ name = 'localizedNotificationMessages'; path = 'localizedNotificationMessages'; matchKey = 'locale'; removeOnWrite = @('lastModifiedDateTime') }
        $backup = [pscustomobject]@{ id = 'a1b2c3d4-0011-4000-8000-1b7e57000199'; locale = 'fr-FR'; subject = 'Sujet'; messageTemplate = 'Texte'; isDefault = $false; lastModifiedDateTime = '2026-01-01T00:00:00Z' }
        $target = [pscustomobject]@{ id = 'target-id'; locale = 'fr-FR'; subject = 'Sujet'; messageTemplate = 'Texte'; isDefault = $false; lastModifiedDateTime = '2026-12-19T10:00:00Z' }
        Test-IbrChildWriteNeeded -Child $backup -ChildSpec $spec -Current $target | Should -BeFalse -Because 'ids and dates are not compared'
        $changed = $target.PSObject.Copy(); $changed.subject = 'sujet'
        Test-IbrChildWriteNeeded -Child $backup -ChildSpec $spec -Current $changed | Should -BeTrue -Because 'the comparison is case sensitive'
        $missing = [pscustomobject]@{ id = 'target-id'; locale = 'fr-FR'; subject = 'Sujet'; isDefault = $false }
        Test-IbrChildWriteNeeded -Child $backup -ChildSpec $spec -Current $missing | Should -BeTrue
        Test-IbrChildWriteNeeded -Child $backup -ChildSpec $spec -Current $null | Should -BeTrue
    }
}

Describe 'Step 1 campaign: D1 to D5 per type (fake tenant)' {
    AfterEach {
        Get-IbrGraphSessionMode | Should -Be 'ReadWrite' -Because 'the guard restores the session mode'
        Get-IbrGraphWritePolicyState | Should -BeNullOrEmpty
    }

    It '<Type>: D1 create, D2 update, D3 rollback of the update, D4 rollback of the creation, D5 read-only check' -ForEach @(
        @{ Type = 'AppCategory' }, @{ Type = 'ScopeTag' }, @{ Type = 'AssignmentFilter' }, @{ Type = 'DeviceComplianceScript' }, @{ Type = 'NotificationMessageTemplate' }
    ) {
        $object = @($script:Objects | Where-Object { $_.Type -eq $Type })[0]
        $childWrites = @(if ($object.Child) { 1..$object.Children | ForEach-Object { 'POST {0}/<new id>/{1}' -f $object.Path, $object.Child } })
        $create = @{ Mode = 'MissingOnly'; ExpectedAction = @("Create:$Type"); ExpectedWrite = @(@("POST $($object.Path)") + $childWrites) }

        # D1: dry run, then create.
        $before = $script:IbrFakeStore.Writes.Count
        $dry = Invoke-SimpleRestore -Scenario S11 -Object $object -Arguments $create
        $dry.status | Should -Be 'DryRunPassed' -Because (@($dry.problems) -join '; ')
        $script:IbrFakeStore.Writes.Count | Should -Be $before
        $d1 = Invoke-SimpleRestore -Scenario S11 -Object $object -Arguments ($create + @{ Execute = $true })
        $d1.status | Should -Be 'Passed' -Because (@($d1.problems) -join '; ')
        $writes = Get-NewWrite $before
        @($writes | ForEach-Object Method | Select-Object -Unique) | Should -Be @('POST')
        @($writes).Count | Should -Be (1 + $childWrites.Count) -Because 'the object, then each child collection item'
        $writes[0].Path | Should -Be ($object.Path -replace '^/beta', '')
        (ConvertTo-Json -InputObject @($writes.Body) -Depth 30 -Compress) | Should -Not -Match 'a1b2c3d4-0011|"912"|"911"' -Because 'no source id is sent to the target'
        if ($Type -ne 'AppCategory' -and $Type -ne 'ScopeTag') { (ConvertTo-Json -InputObject $writes[0].Body -Depth 30 -Compress) | Should -Match ([regex]::Escape($script:TagId)) -Because 'the IBR-TEST - Tag scope tag is mapped by name' }
        $created = @($d1.write.items | Where-Object action -eq 'Create')[0]
        $created.validation | Should -Be 'Verified'
        $d1.idempotence.result | Should -Be 'NoChange'
        $d1.write.bodyCheck.refused | Should -Be 0
        $targetId = [string]$created.targetId

        # D2: update from S12 (nothing to write for the app category).
        if ($object.Updates) {
            # Only the messages that S12 changes are written again (en-US subject); an identical message is not patched.
            $childPatches = @(if ($object.Child) { Get-IbrFakeChild -CollectionPath ($object.Path -replace '^/beta', '') -Id $targetId -Suffix $object.Child | Where-Object { $_.locale -in $object.ChangedLocales } | ForEach-Object { 'PATCH {0}/{1}/{2}/{3}' -f $object.Path, $targetId, $object.Child, $_.id } })
            @($childPatches).Count | Should -Be @($object.ChangedLocales | Where-Object { $_ }).Count
            $update = @{ Mode = 'MissingAndUpdate'; ExpectedAction = @("Update:$Type"); ExpectedWrite = @(@("PATCH $($object.Path)/$targetId") + $childPatches) }
            $dry2 = Invoke-SimpleRestore -Scenario S12 -Object $object -Arguments $update
            $dry2.status | Should -Be 'DryRunPassed' -Because (@($dry2.problems) -join '; ')
            $before = $script:IbrFakeStore.Writes.Count
            $d2 = Invoke-SimpleRestore -Scenario S12 -Object $object -Arguments ($update + @{ Execute = $true })
            $d2.status | Should -Be 'Passed' -Because (@($d2.problems) -join '; ')
            @(Get-NewWrite $before | ForEach-Object Method | Select-Object -Unique) | Should -Be @('PATCH')
            @(Get-NewWrite $before).Count | Should -Be (1 + $childPatches.Count) -Because 'the object and the changed messages only'
            @($d2.write.items | Where-Object action -eq 'Update')[0].validation | Should -Be 'Verified'
            $d2.idempotence.result | Should -Be 'NoChange'

            # D3: rollback of the update.
            $before = $script:IbrFakeStore.Writes.Count
            $d3 = Invoke-SimpleRollback -RunFolder $d2.write.runFolder -Arguments @{ ExpectedOperation = @("UPDATE:$Type"); ExpectedWrite = @(@("PATCH $($object.Path)/$targetId") + $childPatches) }
            $d3.status | Should -Be 'Passed' -Because (@($d3.problems) -join '; ')
            @(Get-NewWrite $before | ForEach-Object Method | Select-Object -Unique) | Should -Be @('PATCH')
            @(Get-NewWrite $before).Count | Should -Be (1 + $childPatches.Count) -Because 'the snapshot writes back the object and the changed messages only'
            $d3.rollback.status | Should -Be 'Completed'
            $d3.journalStates.verification | Should -Be @('Verified')
            $back = Invoke-SimpleRestore -Scenario S11 -Object $object -Arguments @{ Mode = 'MissingAndUpdate'; ExpectedAction = @("Update:$Type"); ExpectedWrite = @() }
            $back.status | Should -Be 'DryRunPassed' -Because ('S11 read back after the rollback: ' + (@($back.problems) -join '; '))
            @($back.dryRun.preview.status) | Should -Be @('NoChange')
        }
        else {
            $same = Invoke-SimpleRestore -Scenario S12 -Object $object -Arguments @{ Mode = 'MissingAndUpdate'; ExpectedAction = @("Update:$Type"); ExpectedWrite = @() }
            $same.status | Should -Be 'DryRunPassed' -Because (@($same.problems) -join '; ')
            @($same.dryRun.preview.status) | Should -Be @('NoChange')
        }

        # D4: rollback of the creation.
        $before = $script:IbrFakeStore.Writes.Count
        $d4 = Invoke-SimpleRollback -RunFolder $d1.write.runFolder -Arguments @{ ExpectedOperation = @("CREATE:$Type"); ExpectedWrite = @("DELETE $($object.Path)/$targetId") }
        $d4.status | Should -Be 'Passed' -Because (@($d4.problems) -join '; ')
        Get-WriteText $before | Should -Be @("DELETE $(($object.Path -replace '^/beta', ''))/$targetId")
        $d4.rollback.status | Should -Be 'Completed'
        @($d4.liveCheck.live) | Should -Be @('Verified')

        # D5: read-only check of the D1 run.
        $before = $script:IbrFakeStore.Writes.Count
        $d5 = Invoke-IbrLiveVerifyScenario -Run (New-CampaignRun -Name 'verify') -Catalog $script:Catalog -RunFolder $d1.write.runFolder -TargetTenantId $script:TargetTenant -PrerequisiteInventory $script:Inventory -PrerequisiteBaseline (Join-Path $d1.folder 'summary.json') -Confirm:$false
        $d5.status | Should -Be 'Passed' -Because (@($d5.problems) -join '; ')
        $script:IbrFakeStore.Writes.Count | Should -Be $before
    }

    It 'never wrote the IBR-TEST - Tag prerequisite' {
        @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like "*/roleScopeTags/$($script:TagId)*" }).Count | Should -Be 0
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAwvThwa+fo47eS
# Ef+4u2EUYqRtQo5u+Ohz/AC4KsEytqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIMmJR5bt5BaWGuaz4WAVNMPYca8NMCOlFfx+SOAgquH0MA0GCSqG
# SIb3DQEBAQUABIIBgBNUILHAI9yWgbSpSi0iWxUZ3YAzUYEVCnUogZqRh90FIqXq
# pL9UB124j6bNpDNWHWthhPxB9diWrcofdaNODDOWRerVZpk9Fk+0w3vdHfl3l7E1
# 8lw6StPMG9ZmmP/E+NPhNdNYO50tE8d69bNZT2+R/U0NL0QAU9mlFklAp16CGs8J
# fScHUa2QOm15l98xOAsL/CLNzGlVwj3bWaMl3Umgdyyjybo3Juyv4dbXwsgvoftG
# LCfbFc8ZnLZa8//NUCCtzugTK2obZUHzxoLZj2lvKcRSjKdmPEc9JYMA7L1egpRF
# UjJQM333LGi0fAY9TlxwU9oIHQ5AYp9jyoURINDpQT2DD6b09alN53Opv9Fpuc64
# oI5ywDjdDbeucVg8DR6bZfODntawEhGF5oLCvfva8PZounD+0dxtCyMmJLRMF89P
# qExJ23tFlD34uiwdgUm4Y5xKZglwwhvOsGvU582a8NYSZkKAIihoCMri7HL1L+9F
# DruXGKAhAK0iBAuOZ6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTVaMC8GCSqGSIb3DQEJBDEiBCCOLv1lySTjB/XbIdYZkMlIapA3R2ToQTRZ+0Tn
# bMTfhDANBgkqhkiG9w0BAQEFAASCAgAGQKg1QfWoU+UyAoSSCabWTuH+8bcp/61G
# 6Ji9TbbGKBaj+ENdfcw2m/HCtbFMkCizWLIudTGFeQ2eDkdtbYPeyzHN/OwIQezB
# qW5yI8hEoHp6RXlule8PIl6ajojKBfIZE0Q0j0Ugivdx2U7kJyFFxEe1Oo2d+is4
# 1cL4FYXf2Hv6UVe6WuSu/X7zUXlkOq96aY8R7WUrnq30mHoSWPN4VNsiVv2VVFxf
# T80ewY8mHSQd1QOR0rmiBixdRbr65ugx4KKLnwccrVY9dxPUVxF7n5LFNiz/Oitl
# 3UNnXNdbj86igKGQ1bjWjd/pILHhks5oDcSto4hTPQq+GowRzL2yWkYtCIGikIwo
# 6uow1n51VwYMb/TaIWQh2EbdaBvwNtApqMig19xy6e4Hm8oJmJEDMf42c/p6wGOl
# RTyfzALuxaFFIQamE3qSZ7QZxP0JVDinL8Iglma4FZVqeMubC6TWhR8SD7Md1Wrl
# qvwJWC0VS1NpRh4WsiI8TK4vTk/QORKdqb+FwalgHBzcmwrM6QfyGiUCMeiHZqhw
# gEQsCz+lR/IA1nY7HAVPo9VocrHxMjBjb4iuDit9P81vbnVD7MDBUkEaNDFALYeK
# ICf7NfhkBOezLocOzVtlzIEZvg9DhhFyTuVGx86YzbitIPH+zVIyMMFXYYkUW8P9
# 8+uWEFpBtQ==
# SIG # End signature block
