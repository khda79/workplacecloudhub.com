#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the global live validation campaign of the 41 catalog types: data set,
    synthetic backups G1 to G4, campaign generator, the full campaign on the stateful fake tenant
    (one sign-in), Graph errors 400, 403, 429 and 503, interruption and resume, writes outside the
    allow list, missing and ambiguous cross-tenant references, secrets and assignments.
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
    foreach ($variant in @('G1', 'G2', 'G3', 'G4')) {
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

Describe 'Global campaign data set and synthetic backups' {
    It 'defines the 41 catalog types once, with a mode and a reason for every type not written' {
        $definitions = @(Get-IbrGlobalTypeDefinition)
        $definitions.Count | Should -Be 41
        @($definitions.Key | Sort-Object -Unique).Count | Should -Be 41
        @($definitions.Key | Where-Object { $_ -notin @($script:Catalog.types.key) }).Count | Should -Be 0
        foreach ($definition in @($definitions | Where-Object Mode -ne 'Write')) { $definition.Reason | Should -Not -BeNullOrEmpty -Because $definition.Key }
        @($definitions | Where-Object Mode -eq 'Write').Count | Should -Be 23
        @($definitions | Where-Object Mode -eq 'ExportOnly').Key | Sort-Object | Should -Be @('AppStoreSynced', 'AppWithContent', 'ImportedAdmxFile', 'WindowsInformationProtection')
        @($definitions | Where-Object Mode -eq 'BackupOnly').Key | Sort-Object | Should -Be @('AutopilotDevicePreparationPolicy', 'AutopilotProfile', 'CompanyPortalBranding', 'DeviceCategory', 'EndpointSecurityIntent', 'EnrollmentRestriction', 'EnrollmentSetting', 'ManagedDeviceAppConfiguration', 'PolicySet', 'ReusableSetting', 'RoleDefinition', 'TenantSetting', 'TermsAndConditions')
        @($definitions | Where-Object Mode -eq 'DryRunOnly').Key | Should -Be @('QualityUpdateProfile')
    }

    It 'names every campaign object IBR-TEST - G and gives each a fictitious id' {
        $routes = Get-IbrGlobalSyntheticRoute -Variant G1 -Catalog $script:Catalog
        foreach ($info in @(Get-IbrGlobalTypeInfo -Catalog $script:Catalog)) {
            $info.Name | Should -BeLike 'IBR-TEST - G *'
            $info.Id | Should -Match '^(921|a1b2c3d4-0020-4000-8000-1b7e570002\d\d)$'
        }
        $routes['/v1.0/groups'].value.displayName | Sort-Object | Should -Be @('IBR-TEST - Devices', 'IBR-TEST - Exclusion', 'IBR-TEST - Users')
    }

    It 'writes four valid backups of the 41 types; G1 and G2 without assignments, G4 a subset of G3' {
        foreach ($variant in @('G1', 'G2', 'G3', 'G4')) {
            (Test-IbrBackupIntegrity -Path $script:Backups[$variant]).Valid | Should -BeTrue -Because $variant
            $source = Open-IbrBackupSource -Path $script:Backups[$variant] -Catalog $script:Catalog -Protection $null
            @($source.Items | Where-Object { ([string]$_.DisplayName).StartsWith('IBR-TEST - G ') } | ForEach-Object TypeKey | Sort-Object -Unique).Count | Should -Be 41 -Because $variant
        }
        $g1 = Open-IbrBackupSource -Path $script:Backups.G1 -Catalog $script:Catalog -Protection $null
        $g3 = Open-IbrBackupSource -Path $script:Backups.G3 -Catalog $script:Catalog -Protection $null
        $g4 = Open-IbrBackupSource -Path $script:Backups.G4 -Catalog $script:Catalog -Protection $null
        $count = { param($Source, $Type) @(@($Source.Items | Where-Object { $_.TypeKey -eq $Type -and ([string]$_.DisplayName).StartsWith('IBR-TEST - G ') })[0].Assignments | Where-Object { $null -ne $_ }).Count }
        & $count $g1 'DeviceConfiguration' | Should -Be 0
        & $count $g3 'DeviceConfiguration' | Should -Be 2
        & $count $g4 'DeviceConfiguration' | Should -Be 1
        & $count $g3 'ScopeTag' | Should -Be 2
        & $count $g4 'EnrollmentStatusPage' | Should -Be 1
    }

    It 'gives every OMA-URI setting isEncrypted false, as Intune returns it, in the four backups' {
        # global-run5: Intune adds isEncrypted to every OMA-URI setting it returns; a backup without it fails the
        # post-restore validation (omaSettings.isEncrypted Extra). The engine keeps comparing it.
        foreach ($variant in @('G1', 'G2', 'G3', 'G4')) {
            $source = Open-IbrBackupSource -Path $script:Backups[$variant] -Catalog $script:Catalog -Protection $null
            $item = @($source.Items | Where-Object { $_.TypeKey -eq 'DeviceConfiguration' -and $_.DisplayName -eq 'IBR-TEST - G Device configuration' })
            $item.Count | Should -Be 1 -Because $variant
            $settings = @($item[0].Envelope.object.omaSettings)
            $settings.Count | Should -BeGreaterThan 0 -Because $variant
            foreach ($setting in $settings) {
                $setting.PSObject.Properties.Name | Should -Contain 'isEncrypted' -Because $variant
                $setting.isEncrypted | Should -BeFalse -Because $variant
            }
        }
        @(Get-IbrRestoreIgnorePath -Type @($script:Catalog.types | Where-Object key -eq 'DeviceConfiguration')[0]) | Should -Not -Contain 'omaSettings[].isEncrypted'
    }

    It 'keeps no secret value in the synthetic backups' {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $TestDrive 'synthetic-G1') -Recurse -File)
        @($files | Where-Object { (Get-Content -LiteralPath $_.FullName -Raw) -match '(?i)FakeOmaSecret|"(password|clientSecret|secret|secretValue)"\s*:\s*"[^"]' }).Count | Should -Be 0
    }
}

Describe 'Global campaign generator' {
    BeforeAll { Reset-GlobalFake; $script:Doc = New-GlobalDocument }

    It 'puts a dry run of the same step right before each write and stays within the step limit' {
        $steps = @($script:Doc.steps)
        $steps.Count | Should -BeLessOrEqual 600
        for ($i = 0; $i -lt $steps.Count; $i++) {
            if (-not [bool]$steps[$i]['execute']) { continue }
            $steps[$i].afterDryRun | Should -Be $steps[$i - 1].scenario
            $steps[$i].maxWrites | Should -BeGreaterThan 0
        }
    }

    It 'writes only the types in Write mode, and every write is in the allow list' {
        $writeTypes = @((Get-IbrGlobalTypeDefinition) | Where-Object Mode -eq 'Write' | ForEach-Object Key)
        @($script:Doc.steps | Where-Object { [bool]$_['execute'] -and $_.typeKey -notin $writeTypes }).Count | Should -Be 0
        $allowed = @($script:Doc.allowList | ForEach-Object { '{0} {1}' -f $_.method, $_.path })
        foreach ($step in @($script:Doc.steps | Where-Object { [bool]$_['execute'] })) {
            foreach ($write in @($step.expectedWrite)) { (ConvertTo-IbrLiveCampaignGeneralWrite -Write $write) | Should -BeIn $allowed }
        }
        @($script:Doc.allowList | Where-Object { $_.path -match '\{id\}' -and $_.method -eq 'POST' -and $_.path -notmatch '/(assign|assignments|targetApps|scheduleActionsForRules|setPriority|categories/\$ref|localizedNotificationMessages)$' }).Count | Should -Be 0
    }

    It 'creates dependencies first and rolls back in reverse order' {
        $index = @{}; $i = 0; foreach ($step in @($script:Doc.steps)) { $index[$step.scenario] = $i++ }
        $index['15-notify-c'] | Should -BeLessThan $index['12-compliance-c']
        $index['25-category-c'] | Should -BeLessThan $index['26-webapp-c']
        $index['12-compliance-rc'] | Should -BeLessThan $index['15-notify-rc']
        $index['26-webapp-rc'] | Should -BeLessThan $index['25-category-rc']
        $index['00-baseline'] | Should -Be 0
        $index['99-final'] | Should -Be (@($script:Doc.steps).Count - 1)
    }

    It 'keeps the compliance policy (type 12) when the notification template (type 15) is left out: block action only, no template reference' {
        $doc = New-IbrGlobalCampaign -Catalog $script:Catalog -Tenant 'test' -ConfirmTenant $script:TargetTenant -Backups $script:Backups -PrerequisiteInventory $script:Inventory -ExcludeType @('NotificationMessageTemplate')
        @($doc.types | Where-Object { $_.typeKey -eq 'CompliancePolicy' })[0].mode | Should -Be 'Write'
        @($doc.steps | Where-Object { $_.typeKey -eq 'NotificationMessageTemplate' }).Count | Should -Be 0
        @($doc.steps | Where-Object { $_.typeKey -eq 'CompliancePolicy' -and [bool]$_['execute'] }).Count | Should -BeGreaterThan 0
        foreach ($variant in @('G1', 'G2', 'G3', 'G4')) {
            $file = @(Get-ChildItem -LiteralPath (Join-Path $script:Backups[$variant] 'CompliancePolicy') -Filter '*.json' | Where-Object { $_.Name -notlike '*.assignments.json' })[0]
            $envelope = Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json
            $actions = @($envelope.object.scheduledActionsForRule[0].scheduledActionConfigurations)
            @($actions.actionType) | Should -Be @('block') -Because $variant
            $actions[0].notificationTemplateId | Should -Be '00000000-0000-0000-0000-000000000000'
            @($envelope.ibr.references | Where-Object { $_.kind -eq 'NotificationMessageTemplate' }).Count | Should -Be 0 -Because $variant
        }
    }
    It 'leaves out a type whose dependency is left out, and a preflight campaign writes nothing' {
        $doc = New-IbrGlobalCampaign -Catalog $script:Catalog -Tenant 'test' -ConfirmTenant $script:TargetTenant -Backups $script:Backups -PrerequisiteInventory $script:Inventory -ExcludeType @('AppCategory')
        @($doc.types | Where-Object { $_.typeKey -eq 'AppWithoutContent' })[0].mode | Should -Be 'Excluded'
        @($doc.steps | Where-Object { $_.typeKey -in @('AppCategory', 'AppWithoutContent') }).Count | Should -Be 0
        $preflight = New-GlobalDocument -PreflightOnly
        @($preflight.steps | Where-Object { [bool]$_['execute'] }).Count | Should -Be 0
        @($preflight.allowList).Count | Should -Be 0
        $preflight.name | Should -Be 'global-preflight'
    }

    It 'writes a plan with every write of every type and the reason of the types not written' {
        $markdown = ConvertTo-IbrGlobalPlanMarkdown -Document $script:Doc
        $markdown | Should -Match 'Steps: \d+; steps that write: \d+; writes planned: \d+'
        $markdown | Should -Match '## 9\. QualityUpdateProfile \(DryRunOnly\)'
        $markdown | Should -Match 'Reason: Assignments only, not written by this campaign: the app is never created'
        @(Get-IbrGlobalWritePlan -Document $script:Doc | Where-Object mode -ne 'Write' | Where-Object writeCount -gt 0).Count | Should -Be 0
    }
}

Describe 'Global campaign: the 41 types on the fake tenant in one session' {
    BeforeAll {
        Reset-GlobalFake
        $script:FullDoc = New-GlobalDocument
        $script:FullFile = Save-GlobalDocument $script:FullDoc 'full'
        $script:Full = Invoke-Global -CampaignFile $script:FullFile -Run 'full'
        $script:FullReport = New-IbrGlobalCampaignReport -Summary (Get-Content -LiteralPath (Join-Path $script:Full.folder 'campaign.json') -Raw | ConvertFrom-Json) -Document (Get-Content -LiteralPath $script:FullFile -Raw | ConvertFrom-Json -AsHashtable) -Catalog $script:Catalog -Folder $script:Full.folder -Confirm:$false
    }

    It 'passes every step with one sign-in and one sign-out' {
        $script:Full.status | Should -Be 'Passed'
        @($script:Full.steps | Where-Object { $_.status -notin @('Passed', 'DryRunPassed') }).Count | Should -Be 0
        $script:Seams.Connects | Should -Be 1
        $script:Seams.Disconnects | Should -Be 1
        $script:Full.disconnected | Should -BeTrue
    }

    It 'sends exactly the planned writes, all inside the allow list, and leaves no campaign object' {
        @(Get-FakeWrite).Count | Should -Be (Get-PlannedWriteCount $script:FullDoc)
        @($script:Full.steps | ForEach-Object { @($_.sentWrites) } | Where-Object { $_ }).Count | Should -Be (Get-PlannedWriteCount $script:FullDoc)
        @($script:Full.objectsLeft).Count | Should -Be 0
        @($script:Full.createdObjects).Count | Should -Be 23
        @($script:Full.createdObjects | Where-Object { -not ([string]$_.displayName).StartsWith('IBR-TEST - G ') }).Count | Should -Be 0
        (Get-Content -LiteralPath (Join-Path $script:Full.folder 'manual-rollback.md') -Raw) | Should -Match 'No object left'
    }

    It 'never writes a prerequisite, the built-in scope tag or a group' {
        $writes = @(Get-FakeWrite)
        @($writes | Where-Object { $_ -match [regex]::Escape($script:TagId) -or $_ -match [regex]::Escape($script:FilterId) -or $_ -match '/roleScopeTags/0$' -or $_ -match '/groups' }).Count | Should -Be 0
        @($script:IbrFakeStore.Writes | Where-Object { $_.Method -in @('PATCH', 'PUT', 'DELETE') -and $_.Path -match '/(roleScopeTags|assignmentFilters)/' -and ($_.Path -match [regex]::Escape($script:TagId) -or $_.Path -match [regex]::Escape($script:FilterId)) }).Count | Should -Be 0
    }

    It 'compares the final backup with the baseline: nothing else changed, no campaign object left' {
        $final = @($script:Full.steps | Where-Object scenario -eq '99-final')[0]
        $final.status | Should -Be 'Passed'
        $summary = Get-Content -LiteralPath $final.summaryFile -Raw | ConvertFrom-Json
        $summary.compare.changed | Should -Be 0
        @($summary.presence | Where-Object expected -eq 'Absent')[0].found | Should -Be 0
    }

    It 'restores the assignments with groups and filter mapped by name (merge, then replace)' {
        $bk = @($script:Full.steps | Where-Object scenario -eq '03-devcfg-bk')[0]
        $source = Open-IbrBackupSource -Path $bk.backupPath -Catalog $script:Catalog -Protection $null
        $item = @($source.Items | Where-Object { $_.TypeKey -eq 'DeviceConfiguration' -and $_.DisplayName -eq 'IBR-TEST - G Device configuration' })[0]
        $assignments = @($item.Assignments | Where-Object { $null -ne $_ })
        $assignments.Count | Should -Be 1
        [string]$assignments[0].target.groupId | Should -Be '1d0c0000-0000-4000-8000-00000000d001'
        [string]$assignments[0].target.deviceAndAppManagementAssignmentFilterId | Should -Be $script:FilterId
    }

    It 'writes no secret and no source id into the evidence' {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $TestDrive 'live-full') -Recurse -File -Include *.json, *.jsonl, *.log, *.md)
        @($files | Where-Object { (Get-Content -LiteralPath $_.FullName -Raw) -match 'FakeOmaSecret|(?i)clientsecret' }).Count | Should -Be 0
        @($script:IbrFakeStore.Writes | Where-Object { (ConvertTo-Json $_.Body -Depth 30 -Compress) -match '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64|a1b2c3d4-00(05|20)-4000-8000-1b7e570000(11|12|13|31)' }).Count | Should -Be 0
    }

    It 'reports the 41 types with their results, permissions and limitations, and changes no support level' {
        $script:FullReport.types.Count | Should -Be 41
        $script:FullReport.status | Should -Be 'Passed'
        $script:FullReport.supportLevels | Should -Match 'never raises'
        foreach ($t in @($script:FullReport.types | Where-Object mode -eq 'Write')) {
            foreach ($category in @('Backup', 'Restore', 'Compare', 'Validate', 'Rollback')) { $t.results[$category].status | Should -Be 'Passed' -Because "$($t.typeKey) $category" }
            @($t.permissions | Where-Object { $_ -like '*.ReadWrite.All' }).Count | Should -BeGreaterThan 0
        }
        foreach ($t in @($script:FullReport.types | Where-Object mode -eq 'ExportOnly')) { $t.operations.refusedAsExpected | Should -Be 1; @($t.writesSent).Count | Should -Be 0 }
        foreach ($t in @($script:FullReport.types | Where-Object mode -eq 'BackupOnly')) { $t.results.Restore.status | Should -Be 'NotApplicable'; $t.results.Backup.status | Should -Be 'Passed' }
        @($script:FullReport.types | Where-Object { $_.supportValidated -ne [string](@($script:Catalog.types | Where-Object key -eq $_.typeKey)[0].supportValidated) }).Count | Should -Be 0
        Test-Path -LiteralPath (Join-Path $script:Full.folder 'types\CompliancePolicy.json') | Should -BeTrue
        (Get-Content -LiteralPath (Join-Path $script:Full.folder 'campaign-report.md') -Raw) | Should -Match '\| 12 \| CompliancePolicy \| Write \| Passed'
    }
}

Describe 'Global campaign: the 41 types while every list lags behind the creations' {
    BeforeAll {
        Reset-GlobalFake
        # Every object created during the campaign stays out of its list (Intune list lag); reads by id see it.
        $inner = Get-IbrGraphTransport
        $store = $script:IbrFakeStore
        $posts = [Collections.Generic.List[string]]::new()
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            $response = & $inner $Method $Uri $Body
            if ($Method -eq 'POST' -and $response) {
                $parsed = try { ConvertFrom-Json -InputObject ([string]$response) } catch { $null }
                if ($null -ne $parsed -and $parsed.PSObject.Properties['id'] -and [string]$parsed.id) { [void]$store.HiddenFromList.Add([string]$parsed.id); $posts.Add(([Uri]$Uri).AbsolutePath) }
            }
            return $response
        }.GetNewClosure()
        $script:LagPosts = $posts
        $script:LagDoc = New-GlobalDocument
        $script:Lag = Invoke-Global -CampaignFile (Save-GlobalDocument $script:LagDoc 'full-lag') -Run 'full-lag'
    }

    It 'passes every step, with exactly the planned writes: no object created twice' {
        @($script:Lag.steps | Where-Object { $_.status -notin @('Passed', 'DryRunPassed') } | ForEach-Object { '{0} {1} {2}' -f $_.scenario, $_.status, (@($_.problems) -join ' | ') }) | Should -BeNullOrEmpty
        $script:Lag.status | Should -Be 'Passed'
        @(Get-FakeWrite).Count | Should -Be (Get-PlannedWriteCount $script:LagDoc)
        @($script:Lag.createdObjects).Count | Should -Be 23
        @($script:Lag.objectsLeft).Count | Should -Be 0
        $script:IbrFakeStore.HiddenFromList.Count | Should -BeGreaterOrEqual 24
    }

    It 'backs up the hidden objects by their id (provenance Journal) in the backup steps' {
        $reconciled = 0
        foreach ($step in @($script:Lag.steps | Where-Object { $_.scenario -like '*-bk' })) {
            $summary = Get-Content -LiteralPath $step.summaryFile -Raw | ConvertFrom-Json
            $reconciled += @($summary.backup.reconciliation.items | Where-Object { $_.status -eq 'Reconciled' -and $_.provenance -eq 'Journal' }).Count
            @($summary.backup.reconciliation.problems).Count | Should -Be 0 -Because $step.scenario
        }
        $reconciled | Should -BeGreaterThan 0
    }
}
Describe 'Global campaign: Graph errors stop the campaign, nothing is rolled back automatically' {
    It 'stops at HTTP <Status> on a creation, leaves the earlier objects in the manual rollback plan' -ForEach @(@{ Status = 400 }, @{ Status = 403 }, @{ Status = 503 }) {
        Reset-GlobalFake
        $script:IbrFakeStore.ErrorPatterns['^POST beta /deviceManagement/deviceConfigurations$'] = $Status
        $file = Save-GlobalDocument (New-GlobalDocument -Only @('ScopeTag', 'DeviceConfiguration')) "error-$Status"
        $summary = Invoke-Global -CampaignFile $file -Run "error-$Status"
        $summary.status | Should -BeIn @('Failed', 'Stopped')
        # The write campaign isolates the failed type: the later steps are not run (Isolated), the scope tag rollbacks are
        # kept because the left objects may reference the tag; only the read-only Final step still runs.
        $stopped = @($summary.steps | Where-Object { $_.status -notin @('Passed', 'DryRunPassed', 'NotRun', 'Isolated') -and $_.phase -ne 'Final' })
        $stopped.Count | Should -Be 1
        $stopped[0].scenario | Should -Be '03-devcfg-c'
        @($summary.steps | Where-Object { $_.index -gt $stopped[0].index -and $_.status -notin @('NotRun', 'Isolated') -and $_.phase -ne 'Final' }).Count | Should -Be 0
        @($summary.steps | Where-Object { $_.index -gt $stopped[0].index -and [bool]$_.execute -and $_.status -ne 'Isolated' -and $_.status -ne 'NotRun' }).Count | Should -Be 0
        # The scope tag steps ran before (layer 1) and are not rolled back: the tag is left, in the manual plan.
        @($summary.objectsLeft).Count | Should -Be 1
        $summary.objectsLeft[0].typeKey | Should -Be 'ScopeTag'
        @(Get-FakeWrite | Where-Object { $_ -like 'DELETE *' }).Count | Should -Be 0
        (Get-Content -LiteralPath (Join-Path $summary.folder 'manual-rollback.md') -Raw) | Should -Match 'IBR-TEST - G Tag'
        $script:Seams.Disconnects | Should -Be 1
    }

    It 'leaves a created object in the manual rollback plan when a later write fails' {
        Reset-GlobalFake
        $script:IbrFakeStore.ErrorPatterns['^PATCH beta /deviceManagement/deviceConfigurations/'] = 400
        $file = Save-GlobalDocument (New-GlobalDocument -Only @('DeviceConfiguration')) 'error-update'
        $summary = Invoke-Global -CampaignFile $file -Run 'error-update'
        $summary.status | Should -Be 'Failed'
        @($summary.objectsLeft).Count | Should -Be 1
        $plan = Get-Content -LiteralPath (Join-Path $summary.folder 'manual-rollback.md') -Raw
        $plan | Should -Match 'IBR-TEST - G Device configuration'
        $plan | Should -Match 'Never executed by the tool'
        @(Get-FakeWrite | Where-Object { $_ -like 'DELETE *' }).Count | Should -Be 0
    }

    It 'retries a write throttled with HTTP 429 once and does not count it' {
        Reset-GlobalFake
        $state = [pscustomobject]@{ Throttled = 0 }
        $newError = ${function:New-IbrFakeHttpException}
        $script:Hook.Script = { param($Method, $Path, $Body) if ($Method -eq 'POST' -and $Path -eq '/beta/deviceManagement/deviceConfigurations' -and $state.Throttled -eq 0) { $state.Throttled++; throw (& $newError -StatusCode 429 -Message 'Too many requests' -RetryAfterSeconds 0) } }.GetNewClosure()
        $file = Save-GlobalDocument (New-GlobalDocument -Only @('DeviceConfiguration')) 'throttled'
        $summary = Invoke-Global -CampaignFile $file -Run 'throttled'
        $state.Throttled | Should -Be 1
        $summary.status | Should -Be 'Passed'
        @(Get-FakeWrite | Where-Object { $_ -eq 'POST /deviceManagement/deviceConfigurations' }).Count | Should -Be 1
        @(@($summary.steps | Where-Object scenario -eq '03-devcfg-c')[0].sentWrites).Count | Should -Be 1
    }
}

Describe 'Global campaign: interruption and resume' {
    It 'resumes from the dry run of the interrupted step, never repeats a write, and needs the explicit confirmation' {
        Reset-GlobalFake
        $doc = New-GlobalDocument -Only @('DeviceConfiguration')
        $file = Save-GlobalDocument $doc 'resume'
        # The session is lost before step 8: steps 1 to 7 ran (creation and update written).
        $script:Seams.ContextAfter = 7
        $first = Invoke-Global -CampaignFile $file -Run 'resume-1'
        $first.status | Should -Be 'SessionExpired'
        $writesBefore = @(Get-FakeWrite).Count
        $writesBefore | Should -BeGreaterThan 0
        $summaryFile = Join-Path $first.folder 'campaign.json'
        $point = Get-IbrLiveCampaignResumePoint -Campaign (Import-IbrLiveCampaign -Path $file) -Path $summaryFile -PlanSha256 (Get-IbrLiveCampaignPlanSha256 -Campaign (Import-IbrLiveCampaign -Path $file))
        { Invoke-Global -CampaignFile $file -Run 'resume-x' -Resume $summaryFile -ResumeFrom 'wrong' } | Should -Throw "*confirm it with -ResumeFrom $($point.RestartScenario)*"
        $script:Seams.ContextAfter = 100000; $script:Seams.ContextCalls = 0
        $second = Invoke-Global -CampaignFile $file -Run 'resume-2' -Resume $summaryFile -ResumeFrom $point.RestartScenario
        $second.status | Should -Be 'Passed'
        $second.resume.objectsChecked | Should -Be 1
        @(Get-FakeWrite).Count | Should -Be (Get-PlannedWriteCount $doc)
        @(Get-FakeWrite | Where-Object { $_ -eq 'POST /deviceManagement/deviceConfigurations' }).Count | Should -Be 1
        @($second.steps | Where-Object resumed).Count | Should -Be ($point.RestartIndex - 1)
        @($second.objectsLeft).Count | Should -Be 0
        { Invoke-Global -CampaignFile $file -Run 'resume-3' -Resume (Join-Path $second.folder 'campaign.json') -ResumeFrom 'x' } | Should -Throw '*nothing to resume*'
    }

    It 'refuses to resume when the plan or the tenant changed' {
        Reset-GlobalFake
        $doc = New-GlobalDocument -Only @('DeviceConfiguration')
        $file = Save-GlobalDocument $doc 'resume-plan'
        $script:Seams.ContextAfter = 5
        $first = Invoke-Global -CampaignFile $file -Run 'resume-plan-1'
        # A changed write limit (the same on its dry run would still be a different plan).
        $write = @($doc.steps | Where-Object { [bool]$_['execute'] })[0]
        $write.maxWrites = $write.maxWrites + 1
        $changed = Save-GlobalDocument $doc 'resume-plan-changed'
        { Invoke-Global -CampaignFile $changed -Run 'resume-plan-2' -Resume (Join-Path $first.folder 'campaign.json') -ResumeFrom 'x' } | Should -Throw '*plan changed*'
        $other = Get-Content -LiteralPath (Join-Path $first.folder 'campaign.json') -Raw | ConvertFrom-Json
        $other.targetTenantId = '11111111-2222-4333-8444-555555555555'
        $otherFile = Join-Path $TestDrive 'other-tenant.json'
        Set-Content -LiteralPath $otherFile -Value (ConvertTo-Json $other -Depth 12) -Encoding utf8NoBOM
        { Invoke-Global -CampaignFile $file -Run 'resume-plan-3' -Resume $otherFile -ResumeFrom 'x' } | Should -Throw '*another tenant*'
    }

    It 'refuses to resume when a created object changed in the tenant, without any write' {
        Reset-GlobalFake
        $doc = New-GlobalDocument -Only @('DeviceConfiguration')
        $file = Save-GlobalDocument $doc 'resume-state'
        $script:Seams.ContextAfter = 7
        $first = Invoke-Global -CampaignFile $file -Run 'resume-state-1'
        $created = @($first.createdObjects)[0]
        $script:IbrFakeStore.Collections['beta /deviceManagement/deviceConfigurations'].Remove([string]$created.id)
        $script:IbrFakeStore.Writes.Clear()
        $script:Seams.ContextAfter = 100000; $script:Seams.ContextCalls = 0
        $summaryFile = Join-Path $first.folder 'campaign.json'
        $point = Get-IbrLiveCampaignResumePoint -Campaign (Import-IbrLiveCampaign -Path $file) -Path $summaryFile -PlanSha256 (Get-IbrLiveCampaignPlanSha256 -Campaign (Import-IbrLiveCampaign -Path $file))
        $second = Invoke-Global -CampaignFile $file -Run 'resume-state-2' -Resume $summaryFile -ResumeFrom $point.RestartScenario
        $second.status | Should -Be 'Stopped'
        ($second.problems -join ' ') | Should -Match 'no longer in the tenant'
        @(Get-FakeWrite).Count | Should -Be 0
    }

    It 'refuses to resume after a step that sent writes and then failed' {
        Reset-GlobalFake
        $script:IbrFakeStore.ErrorPatterns['^POST beta /deviceManagement/deviceCompliancePolicies/[^/]+/scheduleActionsForRules$'] = 400
        $doc = New-GlobalDocument -Only @('NotificationMessageTemplate', 'CompliancePolicy')
        # Without isolation the campaign stops at the failed step; with it, the isolated steps refuse the resume too (below).
        $doc.isolateTypeFailures = $false
        $file = Save-GlobalDocument $doc 'resume-sent'
        $first = Invoke-Global -CampaignFile $file -Run 'resume-sent-1'
        $first.status | Should -Be 'Failed'
        $failed = @($first.steps | Where-Object status -eq 'Failed')[0]
        $failed.scenario | Should -Be '12-compliance-u'
        @($failed.sentWrites).Count | Should -BeGreaterThan 0
        { Invoke-Global -CampaignFile $file -Run 'resume-sent-2' -Resume (Join-Path $first.folder 'campaign.json') -ResumeFrom '12-compliance-u-dry' } | Should -Throw '*outcome is uncertain*'
        $doc.isolateTypeFailures = $true
        $isolatedFile = Save-GlobalDocument $doc 'resume-sent-isolated'
        $isolated = Invoke-Global -CampaignFile $isolatedFile -Run 'resume-sent-3'
        @($isolated.steps | Where-Object status -eq 'Isolated').Count | Should -BeGreaterThan 0
        { Invoke-Global -CampaignFile $isolatedFile -Run 'resume-sent-4' -Resume (Join-Path $isolated.folder 'campaign.json') -ResumeFrom '12-compliance-u-dry' } | Should -Throw '*isolated, pending or deferred steps*'
    }
}

Describe 'Global campaign: writes outside the allow list' {
    BeforeAll { Reset-GlobalFake }

    It 'refuses before the sign-in a planned write that is not in the allow list' {
        $doc = New-GlobalDocument -Only @('DeviceConfiguration')
        $doc.allowList = @($doc.allowList | Where-Object { $_.method -ne 'DELETE' })
        $file = Save-GlobalDocument $doc 'allow-offline'
        { Invoke-Global -CampaignFile $file -Run 'allow-offline' } | Should -Throw '*not in the allow list*'
        $script:Seams.Connects | Should -Be 0
    }

    It 'refuses before the sign-in a step that selects an object outside the campaign prefix' {
        $doc = New-GlobalDocument -Only @('DeviceConfiguration')
        $doc.namePrefix = 'IBR-TEST - Other '
        $file = Save-GlobalDocument $doc 'prefix'
        $summary = Invoke-Global -CampaignFile $file -Run 'prefix'
        $summary.status | Should -Be 'Stopped'
        ($summary.problems -join ' ') | Should -Match 'outside the campaign prefix'
        $script:Seams.Connects | Should -Be 0
        @(Get-FakeWrite).Count | Should -Be 0
    }

    It 'refuses a write to an object the campaign did not create, a foreign name and a foreign reference' {
        $registry = New-IbrLiveCampaignRegistry -File (Join-Path $TestDrive 'registry.json')
        [void]$registry.Ids.Add('aaaaaaaa-0000-4000-8000-000000000001')
        $allow = @([pscustomobject]@{ method = 'POST'; path = '/beta/deviceManagement/deviceConfigurations' }, [pscustomobject]@{ method = 'PATCH'; path = '/beta/deviceManagement/deviceConfigurations/{id}' }, [pscustomobject]@{ method = 'DELETE'; path = '/beta/deviceManagement/roleScopeTags/{id}' }, [pscustomobject]@{ method = 'POST'; path = '/beta/deviceAppManagement/mobileApps/{id}/categories/$ref' })
        $filter = New-IbrLiveCampaignWriteFilter -AllowList $allow -Registry $registry -NamePrefix 'IBR-TEST - G '
        & $filter.Check 'PATCH' '/beta/deviceManagement/deviceConfigurations/aaaaaaaa-0000-4000-8000-000000000001' '{"displayName":"IBR-TEST - G X"}' | Should -BeNullOrEmpty
        & $filter.Check 'PATCH' '/beta/deviceManagement/deviceConfigurations/bbbbbbbb-0000-4000-8000-000000000002' '{"displayName":"IBR-TEST - G X"}' | Should -Match 'did not create'
        & $filter.Check 'DELETE' ('/beta/deviceManagement/roleScopeTags/' + $script:TagId) '' | Should -Match 'did not create'
        & $filter.Check 'DELETE' '/beta/deviceManagement/roleScopeTags/0' '' | Should -Match 'did not create'
        & $filter.Check 'POST' '/beta/deviceManagement/deviceConfigurations' '{"displayName":"Production profile"}' | Should -Match 'not an object of the campaign'
        & $filter.Check 'PATCH' '/beta/deviceManagement/deviceConfigurations/aaaaaaaa-0000-4000-8000-000000000001' '{"displayName":"Renamed"}' | Should -Match 'not an object of the campaign'
        & $filter.Check 'POST' '/beta/deviceManagement/deviceCompliancePolicies' '{"displayName":"IBR-TEST - G X"}' | Should -Match 'allow list'
        & $filter.Check 'POST' '/beta/deviceAppManagement/mobileApps/aaaaaaaa-0000-4000-8000-000000000001/categories/$ref' '{"@odata.id":"https://graph.microsoft.com/beta/deviceAppManagement/mobileAppCategories/cccccccc-0000-4000-8000-000000000003"}' | Should -Match 'did not create'
        $registry.Refused.Count | Should -Be 7
    }

    It 'registers each creation and deletion, and a bookkeeping failure never hides a write' {
        $registry = New-IbrLiveCampaignRegistry -File (Join-Path $TestDrive 'registry2.json')
        $allow = @([pscustomobject]@{ method = 'POST'; path = '/beta/deviceManagement/deviceConfigurations' }, [pscustomobject]@{ method = 'DELETE'; path = '/beta/deviceManagement/deviceConfigurations/{id}' })
        $filter = New-IbrLiveCampaignWriteFilter -AllowList $allow -Registry $registry -NamePrefix 'IBR-TEST - G '
        & $filter.Done 'POST' '/beta/deviceManagement/deviceConfigurations' '{"id":"dddddddd-0000-4000-8000-000000000004","displayName":"IBR-TEST - G X"}'
        $registry.Ids.Contains('dddddddd-0000-4000-8000-000000000004') | Should -BeTrue
        (Get-Content -LiteralPath $registry.File -Raw | ConvertFrom-Json).objects[0].state | Should -Be 'Present'
        & $filter.Done 'DELETE' '/beta/deviceManagement/deviceConfigurations/dddddddd-0000-4000-8000-000000000004' $null
        (Get-Content -LiteralPath $registry.File -Raw | ConvertFrom-Json).objects[0].state | Should -Be 'Deleted'
        & $filter.Done 'POST' '/beta/deviceManagement/deviceConfigurations' '{"displayName":"IBR-TEST - G no id"}'
        $registry.Errors.Count | Should -Be 1
    }
}

Describe 'Global campaign: cross-tenant references' {
    It 'stops before any write when a referenced object is neither in the target nor selected' {
        Reset-GlobalFake
        # The web app refers to the campaign app category (cross-type reference); the compliance policy
        # no longer refers to a template (type 12 is validated without type 15).
        $doc = New-GlobalDocument -Only @('AppCategory', 'AppWithoutContent') -PreflightOnly
        $step = @($doc.steps | Where-Object { $_.typeKey -eq 'AppWithoutContent' -and $_.scenario -like '*-pf' })[0]
        $scenario = [string]$step.scenario
        $step.includeKey = @($step.includeKey | Where-Object { $_ -like 'AppWithoutContent|*' })
        $step.expectedAction = @('Create:AppWithoutContent')
        $step.expectedWrite = @(@($step.expectedWrite) | Where-Object { $_ -notlike '*mobileAppCategories*' -or $_ -like '*mobileApps*' })
        $file = Save-GlobalDocument $doc 'missing-reference'
        $summary = Invoke-Global -CampaignFile $file -Run 'missing-reference'
        # Read-only preflight: the mismatch is recorded, the other dry runs still run, nothing is written.
        $summary.status | Should -Be 'CompletedWithProblems'
        @($summary.steps | Where-Object { $_.status -notin @('Passed', 'DryRunPassed') }).scenario | Should -Be @($scenario)
        (@($summary.steps | Where-Object scenario -eq $scenario)[0].problems -join ' ') | Should -Match '(?i)category|reference|mapped|missing'
        @(Get-FakeWrite).Count | Should -Be 0
    }

    It 'maps a duplicated group name to the group with the same properties' {
        Reset-GlobalFake -ExtraGroups @([ordered]@{ id = '1d0c0000-0000-4000-8000-00000000d009'; displayName = 'IBR-TEST - Devices'; mailNickname = 'ibr-test-devices-2'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() })
        $file = Save-GlobalDocument (New-GlobalDocument -Only @('DeviceConfiguration')) 'duplicate-name'
        $summary = Invoke-Global -CampaignFile $file -Run 'duplicate-name'
        $summary.status | Should -Be 'Passed'
        @($script:IbrFakeStore.Writes | Where-Object { $_.Path -like '*/assign' } | ForEach-Object { ConvertTo-Json $_.Body -Depth 20 -Compress } | Where-Object { $_ -match '00000000d009' }).Count | Should -Be 0
    }

    It 'stops before any write when a group name is ambiguous in the target' {
        Reset-GlobalFake -ExtraGroups @([ordered]@{ id = '1d0c0000-0000-4000-8000-00000000d009'; displayName = 'IBR-TEST - Devices'; mailNickname = 'ibr-test-devices'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() })
        $file = Save-GlobalDocument (New-GlobalDocument -Only @('DeviceConfiguration')) 'ambiguous'
        $summary = Invoke-Global -CampaignFile $file -Run 'ambiguous'
        $summary.status | Should -BeIn @('Stopped', 'Failed')
        @(Get-FakeWrite | Where-Object { $_ -like '*/assign' }).Count | Should -Be 0
        (@($summary.steps | Where-Object { $_.status -notin @('Passed', 'DryRunPassed', 'NotRun') })[0].problems -join ' ') | Should -Match '(?i)ambiguous|several|more than one|IBR-TEST - Devices'
    }
}

Describe 'Global campaign: read-only preflight diagnosis' {
    It 'runs every preflight dry run in one read-only session and records the ones that do not match' {
        Reset-GlobalFake
        # An object of the campaign already in the target: its creation dry run finds it (no Create).
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
        $null = Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/deviceConfigurations' -Api beta -Body @{ '@odata.type' = '#microsoft.graph.windows10CustomConfiguration'; displayName = 'IBR-TEST - G Device configuration'; description = ''; omaSettings = @(); roleScopeTagIds = @('0') }
        $script:IbrFakeStore.Writes.Clear()
        $doc = New-GlobalDocument -PreflightOnly
        $doc.continueAfterDryRunProblem | Should -BeTrue
        $file = Save-GlobalDocument $doc 'preflight-diag'
        $summary = Invoke-Global -CampaignFile $file -Run 'preflight-diag'
        $summary.status | Should -Be 'CompletedWithProblems'
        $script:Seams.Connects | Should -Be 1
        $script:Seams.Disconnects | Should -Be 1
        @($summary.steps | Where-Object status -eq 'NotRun').Count | Should -Be 0
        @($summary.steps | Where-Object { $_.status -notin @('Passed', 'DryRunPassed') }).scenario | Should -Be @('03-devcfg-pf', '03-devcfg-pfa')
        # Assignment preflight (G3): one creation dry run with assignments per assignable type, groups mapped by name.
        @($summary.steps | Where-Object { $_.scenario -like '*-pfa' }).Count | Should -Be @((Get-IbrGlobalTypeDefinition) | Where-Object { $_.Mode -eq 'Write' -and $_.Assign }).Count
        $assign = Get-Content -LiteralPath @($summary.steps | Where-Object scenario -eq '07-ring-pfa')[0].summaryFile -Raw | ConvertFrom-Json
        @($assign.dryRun.preview[0].assignmentsAdded).Count | Should -Be 2
        @($summary.steps | Where-Object scenario -eq '32-wip-pf')[0].status | Should -Be 'DryRunPassed'
        @($summary.scopes | Where-Object { $_ -like '*.ReadWrite.All' }).Count | Should -Be 0
        # Settings Catalog compliance definitions are read from complianceSettings, the others from configurationSettings.
        $compliance = Get-Content -LiteralPath @($summary.steps | Where-Object scenario -eq '13-sccompl-pf')[0].summaryFile -Raw | ConvertFrom-Json
        @($compliance.requests.list | Where-Object { $_ -like 'GET /beta/deviceManagement/complianceSettings/*' }).Count | Should -BeGreaterThan 0
        @($compliance.requests.list | Where-Object { $_ -like 'GET /beta/deviceManagement/configurationSettings/*' }).Count | Should -Be 0
        $settings = Get-Content -LiteralPath @($summary.steps | Where-Object scenario -eq '04-sc-pf')[0].summaryFile -Raw | ConvertFrom-Json
        @($settings.requests.list | Where-Object { $_ -like 'GET /beta/deviceManagement/configurationSettings/*' }).Count | Should -BeGreaterThan 0
        @(Get-FakeWrite).Count | Should -Be 0
        @($summary.steps | ForEach-Object { @($_.sentWrites) } | Where-Object { $_ }).Count | Should -Be 0
    }

    It 'refuses the option in a campaign with a write step, before any sign-in' {
        Reset-GlobalFake
        $doc = New-GlobalDocument -Only @('ScopeTag')
        $doc['continueAfterDryRunProblem'] = $true
        $file = Save-GlobalDocument $doc 'continue-write'
        { Invoke-Global -CampaignFile $file -Run 'continue-write' } | Should -Throw '*only in a campaign without any write step*'
        $script:Seams.Connects | Should -Be 0
    }

    It 'lists every request other than GET of a step, sent or refused' {
        $file = Join-Path $TestDrive 'step-summary.json'
        Set-Content -LiteralPath $file -Encoding utf8NoBOM -Value (ConvertTo-Json @{ requests = @{ list = @('GET /beta/deviceManagement/roleScopeTags -> OK', 'POST /beta/deviceManagement/roleScopeTags -> Refused', 'PATCH /beta/deviceManagement/assignmentFilters/x -> HTTP 429') } } -Depth 4)
        @(Get-IbrLiveCampaignNonGetRequest -SummaryFile $file).Count | Should -Be 2
        @(Get-IbrLiveCampaignNonGetRequest -SummaryFile (Join-Path $TestDrive 'missing.json')).Count | Should -Be 0
    }
}

Describe 'Global campaign: Intune list lag after a creation' {
    It 'reads the target again when the list lags behind a verified creation, and passes without a second write' {
        Reset-GlobalFake
        $state = [pscustomobject]@{ Created = $false; Hidden = 0 }
        $script:Hook.Script = {
            param($Method, $Path, $Body)
            if ($Method -eq 'POST' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts') { $state.Created = $true; return $null }
            # The first list read after the creation does not show the new script yet (the item read does).
            if ($Method -eq 'GET' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts' -and $state.Created -and $state.Hidden -eq 0) { $state.Hidden++; return '{"value":[]}' }
        }.GetNewClosure()
        $doc = New-GlobalDocument -Only @('DeviceComplianceScript')
        foreach ($step in @($doc.steps | Where-Object { $_.tool -eq 'Restore' -and [bool]$_['execute'] })) { $step['idempotenceDelaySeconds'] = 0 }
        foreach ($step in @($doc.steps | Where-Object { $_.tool -eq 'Restore' -and -not [bool]$_['execute'] })) { $step['idempotenceDelaySeconds'] = 0 }
        $file = Save-GlobalDocument $doc 'list-lag'
        $summary = Invoke-Global -CampaignFile $file -Run 'list-lag'
        $state.Hidden | Should -Be 1
        $summary.status | Should -Be 'Passed'
        $create = Get-Content -LiteralPath @($summary.steps | Where-Object scenario -eq '14-complscript-c')[0].summaryFile -Raw | ConvertFrom-Json
        $create.idempotence.result | Should -Be 'NoChange'
        # The journal match finds the object the step created (read again by its id): no wait for the list.
        $create.idempotence.attempts | Should -Be 1
        @(Get-FakeWrite | Where-Object { $_ -eq 'POST /deviceManagement/deviceComplianceScripts' }).Count | Should -Be 1
        @($summary.objectsLeft).Count | Should -Be 0
    }

    It 'does not wait when the target changed in another way: two objects with the name fail the check at once' {
        Reset-GlobalFake
        $state = [pscustomobject]@{ Created = $false }
        $script:Hook.Script = {
            param($Method, $Path, $Body)
            if ($Method -eq 'POST' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts') { $state.Created = $true; return $null }
            # After the creation the list shows another script with the same name: the plan is no longer a pure Create.
            if ($Method -eq 'GET' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts' -and $state.Created) { return '{"value":[{"id":"aaaaaaaa-0000-4000-8000-00000000aa01","displayName":"IBR-TEST - G Compliance script","description":"changed","publisher":"x","runAsAccount":"system","enforceSignatureCheck":true,"runAs32Bit":true,"detectionScriptContent":"","roleScopeTagIds":["0"]},{"id":"aaaaaaaa-0000-4000-8000-00000000aa02","displayName":"IBR-TEST - G Compliance script","description":"","publisher":"","runAsAccount":"system","enforceSignatureCheck":false,"runAs32Bit":false,"detectionScriptContent":"","roleScopeTagIds":["0"]}]}' }
            # These scripts really exist: their read by id finds them.
            if ($Method -eq 'GET' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts/aaaaaaaa-0000-4000-8000-00000000aa01') { return '{"id":"aaaaaaaa-0000-4000-8000-00000000aa01","displayName":"IBR-TEST - G Compliance script","description":"changed","publisher":"x","runAsAccount":"system","enforceSignatureCheck":true,"runAs32Bit":true,"detectionScriptContent":"","roleScopeTagIds":["0"]}' }
            if ($Method -eq 'GET' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts/aaaaaaaa-0000-4000-8000-00000000aa02') { return '{"id":"aaaaaaaa-0000-4000-8000-00000000aa02","displayName":"IBR-TEST - G Compliance script","description":"","publisher":"","runAsAccount":"system","enforceSignatureCheck":false,"runAs32Bit":false,"detectionScriptContent":"","roleScopeTagIds":["0"]}' }
        }.GetNewClosure()
        $doc = New-GlobalDocument -Only @('DeviceComplianceScript')
        foreach ($step in @($doc.steps | Where-Object { $_.tool -eq 'Restore' })) { $step['idempotenceDelaySeconds'] = 0 }
        $file = Save-GlobalDocument $doc 'list-other'
        $summary = Invoke-Global -CampaignFile $file -Run 'list-other'
        # The plan of the same restore again is Blocked (ambiguous name): not idempotent, no wait, no other write.
        $summary.status | Should -Be 'Failed'
        $create = Get-Content -LiteralPath @($summary.steps | Where-Object scenario -eq '14-complscript-c')[0].summaryFile -Raw | ConvertFrom-Json
        $create.idempotence.attempts | Should -Be 1
        (@($create.problems) -join ' ') | Should -Match 'same restore again is blocked.*Several target objects match'
        @(Get-FakeWrite | Where-Object { $_ -like 'POST *' }).Count | Should -Be 1
    }
    It 'never creates it twice when the list keeps lagging: the journal match confirms the object by its id, GET only' {
        Reset-GlobalFake
        $state = [pscustomobject]@{ Created = $false; ListReads = 0; ItemReads = 0; AfterCreate = [Collections.Generic.List[string]]::new() }
        $script:Hook.Script = {
            param($Method, $Path, $Body)
            if ($state.Created) { $state.AfterCreate.Add($Method) }
            if ($Method -eq 'POST' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts') { $state.Created = $true; return $null }
            # The list never shows the new script; the item read always does (left to the fake).
            if ($Method -eq 'GET' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts' -and $state.Created) { $state.ListReads++; return '{"value":[]}' }
            if ($Method -eq 'GET' -and $Path -like '/beta/deviceManagement/deviceComplianceScripts/*' -and $state.Created) { $state.ItemReads++ }
        }.GetNewClosure()
        $doc = New-GlobalDocument -Only @('DeviceComplianceScript')
        foreach ($step in @($doc.steps | Where-Object { $_.tool -eq 'Restore' })) { $step['idempotenceDelaySeconds'] = 0; $step['idempotenceAttempts'] = 3 }
        $summary = Invoke-Global -CampaignFile (Save-GlobalDocument $doc 'list-lag-long') -Run 'list-lag-long'
        $createStep = @($summary.steps | Where-Object scenario -eq '14-complscript-c')[0]
        $create = Get-Content -LiteralPath $createStep.summaryFile -Raw | ConvertFrom-Json
        # The idempotence check of the creation step: the object is found by its journal at the first re-read.
        $createStep.status | Should -Be 'Passed'
        $create.idempotence.result | Should -Be 'NoChange'
        $create.idempotence.attempts | Should -Be 1
        $state.ItemReads | Should -BeGreaterThan 0
        $state.ListReads | Should -BeGreaterOrEqual 1
        # Never a second creation, whatever the later steps do.
        @(Get-FakeWrite | Where-Object { $_ -eq 'POST /deviceManagement/deviceComplianceScripts' }).Count | Should -Be 1
    }

    It 'does not take a Graph error during the re-read for a list lag: it stops at once, without a second write' {
        Reset-GlobalFake
        $newError = ${function:New-IbrFakeHttpException}
        $state = [pscustomobject]@{ Created = $false; ListReads = 0 }
        $script:Hook.Script = {
            param($Method, $Path, $Body)
            if ($Method -eq 'POST' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts') { $state.Created = $true; return $null }
            if ($Method -eq 'GET' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts' -and $state.Created) { $state.ListReads++; throw (& $newError -StatusCode 500 -Message 'Internal server error') }
        }.GetNewClosure()
        $doc = New-GlobalDocument -Only @('DeviceComplianceScript')
        foreach ($step in @($doc.steps | Where-Object { $_.tool -eq 'Restore' })) { $step['idempotenceDelaySeconds'] = 0 }
        $summary = Invoke-Global -CampaignFile (Save-GlobalDocument $doc 'list-error') -Run 'list-error'
        $summary.status | Should -BeIn @('Failed', 'Stopped')
        $summary.status | Should -Not -Be 'Passed'
        # One list read in the failed step, then one by the read-only Final backup (the type is isolated, the campaign goes on to Final).
        $state.ListReads | Should -Be 2
        @($summary.steps | Where-Object { $_.typeKey -eq 'DeviceComplianceScript' -and $_.status -in @('Failed', 'Stopped') }).Count | Should -Be 1
        @(Get-FakeWrite | Where-Object { $_ -like 'POST *' }).Count | Should -Be 1
        (@($summary.steps | ForEach-Object { $_.problems }) -join ' ') | Should -Match '500|Internal server error'
    }
}

Describe 'Global campaign: journal match within the same campaign' {
    It 'finds the object it created (created-objects.json) by its id in the later steps, never posts it twice, while the list never shows it' {
        Reset-GlobalFake
        $state = [pscustomobject]@{ Created = $false; AfterCreate = [Collections.Generic.List[string]]::new() }
        $script:Hook.Script = {
            param($Method, $Path, $Body)
            if ($state.Created) { $state.AfterCreate.Add(('{0} {1}' -f $Method, $Path)) }
            if ($Method -eq 'POST' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts') { $state.Created = $true; return $null }
            if ($Method -eq 'GET' -and $Path -eq '/beta/deviceManagement/deviceComplianceScripts' -and $state.Created) { return '{"value":[]}' }
        }.GetNewClosure()
        $doc = New-GlobalDocument -Only @('DeviceComplianceScript')
        foreach ($step in @($doc.steps | Where-Object { $_.tool -eq 'Restore' })) { $step['idempotenceDelaySeconds'] = 0 }
        $summary = Invoke-Global -CampaignFile (Save-GlobalDocument $doc 'same-campaign') -Run 'same-campaign'
        $registry = Get-Content -LiteralPath (Join-Path $summary.folder 'created-objects.json') -Raw | ConvertFrom-Json
        $created = @(@($registry.objects) + @($registry) | Where-Object { $_ -and $_.PSObject.Properties['id'] -and [string]$_.id } | Where-Object { [string]$_.displayName -eq 'IBR-TEST - G Compliance script' })
        $created.Count | Should -BeGreaterOrEqual 1
        $id = [string]$created[0].id
        # Creation step and the update step of the same campaign pass: the update is a PATCH of the recorded id.
        @($summary.steps | Where-Object scenario -eq '14-complscript-c')[0].status | Should -Be 'Passed'
        @($summary.steps | Where-Object scenario -eq '14-complscript-u')[0].status | Should -Be 'Passed'
        @(Get-FakeWrite | Where-Object { $_ -eq 'POST /deviceManagement/deviceComplianceScripts' }).Count | Should -Be 1
        @(Get-FakeWrite | Where-Object { $_ -eq ('PATCH /deviceManagement/deviceComplianceScripts/{0}' -f $id) }).Count | Should -BeGreaterOrEqual 1
        @($state.AfterCreate | Where-Object { $_ -eq ('GET /beta/deviceManagement/deviceComplianceScripts/{0}' -f $id) }).Count | Should -BeGreaterThan 0
        # The backup step checks the registry objects the list does not show by their id (provenance Journal).
        $backupStep = @($summary.steps | Where-Object scenario -eq '14-complscript-bk')[0]
        $backupStep.status | Should -Be 'Passed'
        # The restore from that backup (same tenant) finds the object by its id: the whole campaign passes, one POST.
        $summary.status | Should -Be 'Passed'
    }
}
Describe 'Global campaign: guarded cleanup of the objects an interrupted run left' {
    BeforeEach {
        Reset-GlobalFake
        $doc = New-GlobalDocument -Only @('DeviceConfiguration')
        $script:CleanupSource = Save-GlobalDocument $doc 'cleanup-source'
        # The session is lost after the creation and its idempotence: one object left.
        $script:Seams.ContextAfter = 4
        $script:Interrupted = Invoke-Global -CampaignFile $script:CleanupSource -Run 'cleanup-source'
        $script:Seams.ContextAfter = 100000; $script:Seams.ContextCalls = 0; $script:Seams.Connects = 0; $script:Seams.Disconnects = 0
        $script:IbrFakeStore.Writes.Clear()
        $script:LeftId = [string]@($script:Interrupted.objectsLeft)[0].id
        $create = @($script:Interrupted.steps | Where-Object scenario -eq '03-devcfg-c')[0]
        $rollback = [ordered]@{ runFolder = $create.runFolder; expectedOperation = @('CREATE:DeviceConfiguration'); expectedWrite = @("DELETE /beta/deviceManagement/deviceConfigurations/$script:LeftId"); expectedJournalSha256 = $create.journalSha256; verifyDelaySeconds = 0 }
        $script:CleanupDoc = [ordered]@{
            name = 'cleanup'; tenant = 'test'; confirmTenant = $script:TargetTenant; prerequisiteInventory = $script:Inventory; namePrefix = 'IBR-TEST - G '
            registryFrom = (Join-Path $script:Interrupted.folder 'created-objects.json')
            allowList = @([ordered]@{ method = 'DELETE'; path = '/beta/deviceManagement/deviceConfigurations/{id}' })
            steps = @(
                ([ordered]@{ tool = 'Rollback'; scenario = 'c-dry' } + $rollback)
                ([ordered]@{ tool = 'Rollback'; scenario = 'c'; afterDryRun = 'c-dry'; execute = $true; maxWrites = 1 } + $rollback)
            )
        }
    }

    It 'deletes only the registered object, after its dry run, and leaves nothing' {
        @($script:Interrupted.objectsLeft).Count | Should -Be 1
        $summary = Invoke-Global -CampaignFile (Save-GlobalDocument $script:CleanupDoc 'cleanup') -Run 'cleanup'
        $summary.status | Should -Be 'Passed'
        @(Get-FakeWrite) | Should -Be @("DELETE /deviceManagement/deviceConfigurations/$script:LeftId")
        @($summary.objectsLeft).Count | Should -Be 0
        $script:IbrFakeStore.Collections['beta /deviceManagement/deviceConfigurations'].Contains($script:LeftId) | Should -BeFalse
        $summary.registryFrom | Should -Not -BeNullOrEmpty
    }

    It 'refuses before any write when a registered object was renamed since the interruption' {
        $script:IbrFakeStore.Collections['beta /deviceManagement/deviceConfigurations'][$script:LeftId]['displayName'] = 'Renamed by someone'
        $summary = Invoke-Global -CampaignFile (Save-GlobalDocument $script:CleanupDoc 'cleanup-renamed') -Run 'cleanup-renamed'
        $summary.status | Should -Be 'Stopped'
        ($summary.problems -join ' ') | Should -Match 'not in their recorded state.*now named'
        @(Get-FakeWrite).Count | Should -Be 0
    }

    It 'refuses a write to an object that is not in the registry' {
        $other = 'bbbbbbbb-0000-4000-8000-0000000000b1'
        foreach ($step in @($script:CleanupDoc.steps)) { $step.expectedWrite = @("DELETE /beta/deviceManagement/deviceConfigurations/$other") }
        { Invoke-Global -CampaignFile (Save-GlobalDocument $script:CleanupDoc 'cleanup-foreign') -Run 'cleanup-foreign' } | Should -Throw '*not in the allow list*'
        $script:Seams.Connects | Should -Be 0
        @(Get-FakeWrite).Count | Should -Be 0
    }

    It 'checks the expected properties and assignments (GET only) before it writes, and saves what it read' {
        $current = $script:IbrFakeStore.Collections['beta /deviceManagement/deviceConfigurations'][$script:LeftId]
        $script:CleanupDoc.registryExpect = @([ordered]@{ id = $script:LeftId; properties = [ordered]@{ displayName = [string]$current['displayName']; description = [string]$current['description'] }; assignmentGroupIds = @() })
        $summary = Invoke-Global -CampaignFile (Save-GlobalDocument $script:CleanupDoc 'cleanup-expect') -Run 'cleanup-expect'
        $summary.status | Should -Be 'Passed'
        $evidence = Get-Content -LiteralPath (Join-Path $summary.folder 'registry-state.json') -Raw | ConvertFrom-Json
        @($evidence.objects).Count | Should -Be 1
        @($evidence.problems).Count | Should -Be 0
    }

    It 'refuses before any write when a property differs from the expected state' {
        $script:CleanupDoc.registryExpect = @([ordered]@{ id = $script:LeftId; properties = [ordered]@{ description = 'not the value in the tenant' } })
        $summary = Invoke-Global -CampaignFile (Save-GlobalDocument $script:CleanupDoc 'cleanup-expect-bad') -Run 'cleanup-expect-bad'
        $summary.status | Should -Be 'Stopped'
        ($summary.problems -join ' ') | Should -Match 'not in their expected state.*description'
        @(Get-FakeWrite).Count | Should -Be 0
        Test-Path -LiteralPath (Join-Path $summary.folder 'registry-state.json') | Should -BeTrue
    }

    It 'refuses before any write when the assignments differ from the expected groups' {
        $script:CleanupDoc.registryExpect = @([ordered]@{ id = $script:LeftId; assignmentGroupIds = @('cccccccc-0000-4000-8000-0000000000c1') })
        $summary = Invoke-Global -CampaignFile (Save-GlobalDocument $script:CleanupDoc 'cleanup-expect-assign') -Run 'cleanup-expect-assign'
        $summary.status | Should -Be 'Stopped'
        ($summary.problems -join ' ') | Should -Match 'assignment groups are'
        @(Get-FakeWrite).Count | Should -Be 0
    }

    It 'refuses registryExpect for an object outside the registry, before the sign-in' {
        $script:CleanupDoc.registryExpect = @([ordered]@{ id = 'dddddddd-0000-4000-8000-0000000000d1'; properties = [ordered]@{ displayName = 'x' } })
        { Invoke-Global -CampaignFile (Save-GlobalDocument $script:CleanupDoc 'cleanup-expect-foreign') -Run 'cleanup-expect-foreign' } | Should -Throw '*not an object Present in the registry*'
        $script:Seams.Connects | Should -Be 0
    }
    It 'saves diagnostic reads (GET only, every page) before it writes, and refuses a probe outside deviceManagement' {
        $script:CleanupDoc.registryProbe = @('/beta/deviceManagement/deviceConfigurations', "/beta/deviceManagement/deviceConfigurations/$script:LeftId")
        $summary = Invoke-Global -CampaignFile (Save-GlobalDocument $script:CleanupDoc 'cleanup-probe') -Run 'cleanup-probe'
        $summary.status | Should -Be 'Passed'
        $probe = Get-Content -LiteralPath (Join-Path $summary.folder 'registry-probe.json') -Raw | ConvertFrom-Json
        @($probe.reads).Count | Should -Be 2
        @($probe.reads[0].pages)[0].items | Should -BeGreaterOrEqual 1
        $probe.reads[1].pages[0].response.id | Should -Be $script:LeftId
        $script:CleanupDoc.registryProbe = @('/v1.0/users')
        { Invoke-Global -CampaignFile (Save-GlobalDocument $script:CleanupDoc 'cleanup-probe-bad') -Run 'cleanup-probe-bad' } | Should -Throw '*not a /beta or /v1.0 deviceManagement path*'
    }
    It 'needs an allow list with registryFrom, checked before the sign-in' {
        $script:CleanupDoc.allowList = @()
        { Invoke-Global -CampaignFile (Save-GlobalDocument $script:CleanupDoc 'cleanup-noallow') -Run 'cleanup-noallow' } | Should -Throw '*registryFrom needs an allow list*'
        $script:Seams.Connects | Should -Be 0
    }
}

Describe 'Live campaign script: modules it loads' {
    It 'loads every application module the live steps call (the final comparison needs Compare)' {
        $script = Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'Tools\LiveValidation\SmartM365-IntuneBackupRecovery-LiveCampaign.ps1'
        $line = @(Get-Content -LiteralPath $script | Where-Object { $_ -match "^foreach \(\`$module in @\(" })[0]
        $loaded = @([regex]::Matches($line, "'([^']+)'") | ForEach-Object { Split-Path -Path $_.Groups[1].Value -Leaf })
        $live = Get-Content -LiteralPath (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'Tools\LiveValidation\SmartM365.IntuneBackupRecovery.LiveValidation.psm1') -Raw
        foreach ($module in Get-ChildItem -LiteralPath (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'Modules') -Filter 'SmartM365.IntuneBackupRecovery.*.psm1') {
            $short = $module.BaseName -replace '^SmartM365\.IntuneBackupRecovery\.', ''
            $exports = @([regex]::Matches((Get-Content -LiteralPath $module.FullName -Raw), "'((?:Get|Set|New|Test|Invoke|Compare|Open|Save|Read|Write|Remove|Add|Import|Export|ConvertTo|ConvertFrom|Resolve|Start|Stop|Update|Assert|Format|Find|Select|Protect|Unprotect)-Ibr\w+)'") | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
            $used = @($exports | Where-Object { $live -match ('\b' + [regex]::Escape($_) + '\b') })
            if ($used.Count -gt 0) { $loaded | Should -Contain $short -Because ('the live steps call ' + ($used -join ', ')) }
        }
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBTp94IDyJ41IQD
# hg8I4BW9wH9MLvt9u6EcreN5xO92DaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIPprhMQQAhTpkXZVDurXBJtG/7PAu+uiehQfQlfqI9BaMA0GCSqG
# SIb3DQEBAQUABIIBgLCDCxyvWWyy+L3J/ddJrX2yyNYDnbdKtBQmZq4od01rg6DZ
# EVDqd1EOPAXSUJvB7bBNs9uWqnD6n3quKwfxddAhf4Pv6mmh+ui3lo2jZGJ/kx6Z
# +s5mPBQ/+JznHZoq5Ld0j1wmz9PG7UdzJp4MN6CgTMwhN4iG21bp2DciyWX3LGi0
# KVVMCW5RKBpMgLCQ7WpX6hCvQxUgHHv7nT5zsJRyfWIQs4wUmSmgfJfMPcEWhADs
# c4fq4oq7wcCs+kbB9rnyoKlhYUPx555GIOO00rBP+ALR+aigB3umSf9wHJFi47GU
# 95jgpkDPaKaCJpKr2g6cvlgyZMrWsGSbSDWZJjr73ZywNPq9plR7H51wxYTnX6AL
# KJsgsm4Ala/MSFugCjqvkSbmJ2+NwT/MRoBSRypOuNVsHvKGkXQTOrIcIDYQaWvt
# 3MjwIEA6SeOPKZ307k3D+XSyUjSd41t1zVghcE8xoIVQ3JNkwMU3CmZUzWvv8t6e
# gj1vlxwuZ6IpUMWtSKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MTVaMC8GCSqGSIb3DQEJBDEiBCDDeXl4zXW//bpelR3Jip8j8InL7G/Aupc+UWW4
# P4J+mzANBgkqhkiG9w0BAQEFAASCAgBmeHD1/AXVd2y8X7SDiyayD5ua81VQwCP1
# df39uAnAo3a4MxMQjhMpEWaRHrWqhCzpaSe81+CXl/zcz3OJbmBIdxLXI9Y2LvQG
# KqDDW7l74XeGYDSiGFkQdeq6Yo5jMvowPJAZQd6+rdlC1WSKZavuhgs0bfdjuY//
# nffH/2dCfnAs6eKrBYY3TxAZgHQQs/RNIAf2AD9krEYqb+4t1xS+tCjTZV5plrpW
# S6irdpM/WvLp9F861Bykt/l5nsNSXf1BSvZrISuY8LiSq4e/BimY2aFUd8KbSj7c
# NhwzD+VdfQs+6TVx+zOddlJYFC6+NDrxtts0yB+5IsfEQzUAHVQS7ad1OzwiU3fY
# loGW0uAx61+wt3rmTknyLcxF3BRy6ucRLDzxUERJSAyPBF08Gwy57v6YuTXgGJpd
# e32+vT7cQqRcheb3Fc9fzu6TlrM9xLtBoQRf/lwZR9HZyG+tZdxPwSPNtaXqs4XP
# +QDuNZZ3HArDfDjGtXDaUwX8XRK6qMJg7V+MLmS7b39BMDZQEfqkVHJkok80jpFx
# 3S3ybtxWOFCfZDqlQG6Xdf0jCVus+UtgAFQyvpIv8xkMzImcAMZ5ZToAfa8d/3yQ
# FCnzaZS0wpxWN7EBd95iGA9WOGeNh4oxTNcDTFRet6RutKG9nJUClteT+RTYIuqV
# 9y+SjfFp8A==
# SIG # End signature block
