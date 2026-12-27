#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the live validation tools (Tools\LiveValidation): profile and tenant checks,
    guard transport, expectations, prerequisite fingerprints, absence check, and the restore,
    rollback and read-only verification scenarios end to end against the stateful fake tenant.
    No network request is sent.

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
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:ScType = @($script:Catalog.types | Where-Object key -eq 'SettingsCatalogPolicy')[0]
    # Fictitious tenant ids (same as the restore tests).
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
    function Read-TestStep($Run) { @(Get-Content -LiteralPath $Run.StepFile | Where-Object { $_.Trim() } | ForEach-Object { $_ | ConvertFrom-Json }) }
    function New-TestProfile([hashtable]$Change = @{}) {
        $values = @{ Name = 'test'; TenantId = 'contoso-test.onmicrosoft.com'; Environment = 'Test'; Usage = 'BackupAndRestore'; AuthMode = 'Delegated' }
        foreach ($key in $Change.Keys) { $values[$key] = $Change[$key] }
        return [pscustomobject]$values
    }
    function New-TestTextTransport([hashtable]$Responses, [hashtable]$Errors = @{}) {
        # GET answers by path (without query) from Responses (objects), Errors gives an HTTP status or an exception message.
        $newError = ${function:New-IbrFakeHttpException}
        return {
            param($Method, $Uri, $Body)
            [void]$Body
            $path = ([Uri]$Uri).AbsolutePath
            if ($Errors.ContainsKey($path)) {
                $value = $Errors[$path]
                if ($value -is [int]) { throw (& $newError -StatusCode $value -Message 'Fake error') }
                throw (& $newError -StatusCode 400 -Message ([string]$value))
            }
            if ($Method -ne 'GET') { return '{}' }
            if (-not $Responses.ContainsKey($path)) { throw (& $newError -StatusCode 404 -Message 'Fake not found') }
            return (ConvertTo-Json -InputObject $Responses[$path] -Depth 10 -Compress)
        }.GetNewClosure()
    }
}

AfterAll {
    Set-IbrGraphTransport -Transport $null
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false
    Clear-IbrFakeGraph
}

Describe 'Live validation: profile, tenant and evidence folder' {
    It 'accepts only a Test profile, writable unless read only, and a GUID -ConfirmTenant' {
        Test-IbrLiveTargetProfile -TenantProfile (New-TestProfile) -ConfirmTenant $script:TargetTenant | Should -BeNullOrEmpty
        Test-IbrLiveTargetProfile -TenantProfile (New-TestProfile @{ TenantId = $script:TargetTenant }) -ConfirmTenant $script:TargetTenant | Should -BeNullOrEmpty
        Test-IbrLiveTargetProfile -TenantProfile (New-TestProfile) -ConfirmTenant 'contoso-test.onmicrosoft.com' | Should -BeLike '*GUID*'
        Test-IbrLiveTargetProfile -TenantProfile (New-TestProfile) -ConfirmTenant '00000000-0000-0000-0000-000000000000' | Should -BeLike '*GUID*'
        Test-IbrLiveTargetProfile -TenantProfile (New-TestProfile @{ Environment = 'Production' }) -ConfirmTenant $script:TargetTenant | Should -BeLike '*not Environment=Test*'
        Test-IbrLiveTargetProfile -TenantProfile (New-TestProfile @{ Usage = 'BackupOnly' }) -ConfirmTenant $script:TargetTenant -ReadOnly | Should -BeLike '*BackupOnly*'
        Test-IbrLiveTargetProfile -TenantProfile (New-TestProfile @{ AuthMode = 'Certificate' }) -ConfirmTenant $script:TargetTenant | Should -BeLike '*certificate*'
        Test-IbrLiveTargetProfile -TenantProfile (New-TestProfile @{ AuthMode = 'Certificate' }) -ConfirmTenant $script:TargetTenant -ReadOnly | Should -BeNullOrEmpty
        Test-IbrLiveTargetProfile -TenantProfile (New-TestProfile @{ TenantId = $script:SourceTenant }) -ConfirmTenant $script:TargetTenant | Should -BeLike '*not -ConfirmTenant*'
    }

    It 'stops unless the sign-in and the Graph context both name the confirmed tenant' {
        $connection = [pscustomobject]@{ TenantId = $script:TargetTenant }
        { Assert-IbrLiveConnectedTenant -Connection $connection -ConfirmTenant $script:TargetTenant -ContextTenantId $script:TargetTenant } | Should -Not -Throw
        { Assert-IbrLiveConnectedTenant -Connection ([pscustomobject]@{ TenantId = $script:SourceTenant }) -ConfirmTenant $script:TargetTenant -ContextTenantId $script:TargetTenant } | Should -Throw '*before any request*'
        { Assert-IbrLiveConnectedTenant -Connection $connection -ConfirmTenant $script:TargetTenant -ContextTenantId '' } | Should -Throw '*Graph context*'
    }

    It 'signs out and stops when the connected tenant is not the confirmed one, and never retries a failed sign-in' {
        $config = [pscustomobject]@{ Graph = [pscustomobject]@{ BaseUri = 'https://graph.microsoft.com/beta'; V1BaseUri = 'https://graph.microsoft.com/v1.0'; MaxRetries = 1 } }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveValidation Connect-IbrGraph { [pscustomobject]@{ TenantId = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c81'; Scopes = @('Group.Read.All') } }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveValidation Get-IbrGraphContext { [pscustomobject]@{ TenantId = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c81' } }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveValidation Disconnect-IbrGraph { }
        { Connect-IbrLiveTenant -Config $config -TenantProfile (New-TestProfile) -ConfirmTenant $script:TargetTenant -Scopes @('Group.Read.All') } | Should -Throw '*not -ConfirmTenant*'
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.LiveValidation Disconnect-IbrGraph -Times 1 -Exactly
        Mock -ModuleName SmartM365.IntuneBackupRecovery.LiveValidation Connect-IbrGraph { throw 'canceled' }
        $caught = $null
        try { Connect-IbrLiveTenant -Config $config -TenantProfile (New-TestProfile) -ConfirmTenant $script:TargetTenant -Scopes @('Group.Read.All') } catch { $caught = $_ }
        $caught.Exception.Data['IbrExitCode'] | Should -Be 3
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.LiveValidation Connect-IbrGraph -Times 2 -Exactly -Because 'one sign-in per call, the canceled one is not retried'
    }

    It 'refuses an encrypted archive and a backup of the tenant of a Production or BackupOnly profile' {
        $config = [pscustomobject]@{ Tenants = [pscustomobject]@{
                test = [pscustomobject]@{ TenantId = $script:TargetTenant; AuthMode = 'Delegated'; Environment = 'Test'; Usage = 'BackupAndRestore' }
                prod = [pscustomobject]@{ TenantId = $script:SourceTenant; AuthMode = 'Delegated'; Environment = 'Production'; Usage = 'BackupOnly' }
            } }
        $fromProduction = [pscustomobject]@{ Manifest = [pscustomobject]@{ tenantId = $script:SourceTenant } }
        $synthetic = [pscustomobject]@{ Manifest = [pscustomobject]@{ tenantId = '7c0de000-0000-4000-8000-00000000abcd' } }
        Test-IbrLiveSourceAllowed -BackupPath 'C:\backups\one' -Source $synthetic -Config $config | Should -BeNullOrEmpty
        Test-IbrLiveSourceAllowed -BackupPath 'C:\backups\one' -Source $fromProduction -Config $config | Should -BeLike "*profile 'prod'*"
        Test-IbrLiveSourceAllowed -BackupPath 'C:\backups\one.ibrenc' -Source $synthetic -Config $config | Should -BeLike '*Encrypted*'
    }

    It 'creates the evidence folder per tenant and appends every step to steps.jsonl' {
        $run = New-TestLiveRun -Name 'steps'
        $run.Folder | Should -BeLike ('*\live\{0}\*-steps-*' -f $script:TargetTenant)
        Add-IbrLiveStep -Run $run -Step 'DryRun' -Status Started
        Add-IbrLiveStep -Run $run -Step 'DryRun' -Status Succeeded -Data @{ previewedWrites = 1 }
        $steps = Read-TestStep $run
        $steps.seq | Should -Be @(1, 2)
        $steps[1].status | Should -Be 'Succeeded'
        $steps[1].previewedWrites | Should -Be 1
        { New-IbrLiveRun -OutputRoot $script:LiveRoot -TenantId $script:TargetTenant -Scenario 'bad name!' -Confirm:$false } | Should -Throw
    }
}

Describe 'Live validation guard' {
    BeforeEach {
        $script:Inner = New-TestTextTransport -Responses @{ '/beta/deviceManagement/x' = @{ id = 'x' } }
        Set-IbrGraphTransport -Transport $script:Inner
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    }
    AfterEach { Set-IbrGraphTransport -Transport $null; Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false; Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false }

    It 'refuses every write until a write is opened, then allows at most MaxWrites, and restores the session' {
        $guard = Start-IbrLiveGuard -MaxWrites 1 -Confirm:$false
        Get-IbrGraphSessionMode | Should -Be 'ReadOnly'
        (Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/x' -Api beta).id | Should -Be 'x'
        { Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/x' -Api beta -Body @{} } | Should -Throw '*read only*'
        { & (Get-IbrGraphTransport) 'POST' 'https://graph.microsoft.com/beta/deviceManagement/x' '{}' } | Should -Throw '*no write is open*'
        Open-IbrLiveWrite -Guard $guard -AllowedPattern @('^POST /beta/deviceManagement/x$') -Confirm:$false
        { Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/x' -Api beta -Body @{} } | Should -Not -Throw
        { & (Get-IbrGraphTransport) 'POST' 'https://graph.microsoft.com/beta/deviceManagement/x' '{}' } | Should -Throw '*allows 1 write*'
        { Invoke-IbrGraphRequest -Method PATCH -Uri '/deviceManagement/x' -Api beta -Body @{} } | Should -Throw '*write policy*'
        Close-IbrLiveWrite -Guard $guard
        $requests = @(Stop-IbrLiveGuard -Guard $guard -Confirm:$false)
        @($requests | Where-Object { $_.method -ne 'GET' } | ForEach-Object { '{0} {1}' -f $_.method, $_.outcome }) | Should -Be @('POST OK', 'PATCH Refused') -Because 'a write refused by the engine policy is journaled, never sent'
        $guard.Writes | Should -Be @('POST /beta/deviceManagement/x')
        @($guard.Refused).Count | Should -Be 2
        Get-IbrGraphSessionMode | Should -Be 'ReadWrite'
        (Get-IbrGraphTransport).ToString() | Should -Be $script:Inner.ToString()
    }

    It 'refuses a DELETE that carries a body or a query' {
        $guard = Start-IbrLiveGuard -MaxWrites 3 -Confirm:$false
        $guard.WriteOpen = $true
        $transport = Get-IbrGraphTransport
        { & $transport 'DELETE' 'https://graph.microsoft.com/beta/deviceManagement/x?force=true' '' } | Should -Throw '*neither body nor query*'
        { & $transport 'DELETE' 'https://graph.microsoft.com/beta/deviceManagement/x' '{"a":1}' } | Should -Throw '*neither body nor query*'
        { & $transport 'DELETE' 'https://graph.microsoft.com/beta/deviceManagement/x' '' } | Should -Not -Throw
        $null = Stop-IbrLiveGuard -Guard $guard -Confirm:$false
    }

    It 'refuses a write whose body carries a source id of the backup, before it is sent' {
        $guard = Start-IbrLiveGuard -MaxWrites 3 -Confirm:$false
        $guard.WriteOpen = $true
        $guard.Forbidden.Add('a1b2c3d4-0005-4000-8000-1b7e57000011')
        $guard.Forbidden.Add('901')
        $transport = Get-IbrGraphTransport
        { & $transport 'POST' 'https://graph.microsoft.com/beta/deviceManagement/x' '{"target":{"groupId":"a1b2c3d4-0005-4000-8000-1b7e57000011"}}' } | Should -Throw '*source id of the backup*'
        { & $transport 'POST' 'https://graph.microsoft.com/beta/deviceManagement/x' '{"roleScopeTagIds":["0","901"]}' } | Should -Throw '*source id of the backup*'
        { & $transport 'POST' 'https://graph.microsoft.com/beta/deviceManagement/x' '{"assignments":[{"id":"p_A1B2C3D4-0005-4000-8000-1B7E57000011"}]}' } | Should -Throw '*source id of the backup*' -Because 'a GUID is refused anywhere, case ignored, also inside a composite id'
        { & $transport 'POST' 'https://graph.microsoft.com/beta/deviceManagement/x' '{"roleScopeTagIds":["0","1"],"value":9010}' } | Should -Not -Throw
        $guard.Writes | Should -Be @('POST /beta/deviceManagement/x')
        $guard.BodiesChecked | Should -Be 1
        @($guard.Refused).Count | Should -Be 3
        $null = Stop-IbrLiveGuard -Guard $guard -Confirm:$false
    }
    It 'forbids in a rollback the source ids of the run mapping whose target id differs' {
        $folder = Join-Path $TestDrive 'run-mapping'
        $null = New-Item -ItemType Directory -Path $folder -Force
        Get-IbrLiveRunSourceOnlyId -RunFolder $folder | Should -BeNullOrEmpty
        $entries = @(
            [ordered]@{ kind = 'ScopeTag'; sourceId = '901'; targetId = '1'; status = 'Mapped' },
            [ordered]@{ kind = 'Group'; sourceId = 'a1b2c3d4-0005-4000-8000-1b7e57000011'; targetId = 'c3000011-0000-4000-8000-000000000011'; status = 'Mapped' },
            [ordered]@{ kind = 'Group'; sourceId = 'c3000012-0000-4000-8000-000000000012'; targetId = 'c3000012-0000-4000-8000-000000000012'; status = 'Mapped' },
            [ordered]@{ kind = 'SettingsCatalogPolicy'; sourceId = 'a1b2c3d4-0005-4000-8000-1b7e57000005'; targetId = ''; status = 'Missing' }
        )
        Set-Content -LiteralPath (Join-Path $folder 'mapping.json') -Value (ConvertTo-Json -InputObject ([ordered]@{ mappingSchemaVersion = 1; entries = $entries }) -Depth 5)
        @(Get-IbrLiveRunSourceOnlyId -RunFolder $folder) | Should -Be @('901', 'a1b2c3d4-0005-4000-8000-1b7e57000011', 'a1b2c3d4-0005-4000-8000-1b7e57000005')
    }
    It 'refuses to open writes without a pattern or with a guard that allows none' {
        $guard = Start-IbrLiveGuard -MaxWrites 0 -Confirm:$false
        { Open-IbrLiveWrite -Guard $guard -AllowedPattern @('^POST /x$') -Confirm:$false } | Should -Throw '*allows no write*'
        $guard.MaxWrites = 1
        { Open-IbrLiveWrite -Guard $guard -AllowedPattern @() -Confirm:$false } | Should -Throw '*nothing to open*'
        $null = Stop-IbrLiveGuard -Guard $guard -Confirm:$false
    }
}

Describe 'Live validation expectations' {
    BeforeAll {
        $script:Plan = [pscustomobject]@{ items = @(
                [pscustomobject]@{ action = 'Create'; typeKey = 'SettingsCatalogPolicy'; displayName = 'IBR-TEST - One'; reasons = @() },
                [pscustomobject]@{ action = 'Skip'; typeKey = 'ScopeTag'; displayName = 'Default'; reasons = @() }
            ) }
        $script:Preview = @([pscustomobject]@{ typeKey = 'SettingsCatalogPolicy'; displayName = 'IBR-TEST - One'; status = 'WillWrite'; message = ''; writes = @('POST /beta/deviceManagement/configurationPolicies', 'POST /beta/deviceManagement/configurationPolicies/<new id>/assign') })
        $script:Writes = @('POST /beta/deviceManagement/configurationPolicies', 'POST /beta/deviceManagement/configurationPolicies/<new id>/assign')
    }

    It 'accepts a plan and a preview that match the expectations exactly' {
        @(Test-IbrLivePlanExpectation -Plan $script:Plan -Preview $script:Preview -ExpectedAction @('Create:SettingsCatalogPolicy') -ExpectedWrite $script:Writes -MaxWrites 2).Count | Should -Be 0
    }

    It 'reports another action, a Blocked item, a preview error, other writes and too many writes' {
        @(Test-IbrLivePlanExpectation -Plan $script:Plan -Preview $script:Preview -ExpectedAction @('Update:SettingsCatalogPolicy') -ExpectedWrite $script:Writes) | Should -BeLike 'plan actions are*'
        $blocked = [pscustomobject]@{ items = @($script:Plan.items) + @([pscustomobject]@{ action = 'Blocked'; typeKey = 'CompliancePolicy'; displayName = 'X'; reasons = @('group missing') }) }
        @(Test-IbrLivePlanExpectation -Plan $blocked -Preview $script:Preview -ExpectedAction @('Create:SettingsCatalogPolicy') -ExpectedWrite $script:Writes) | Should -BeLike '*Blocked: group missing'
        $errorPreview = @($script:Preview) + @([pscustomobject]@{ typeKey = 'X'; displayName = 'Y'; status = 'Error'; message = 'boom'; writes = @() })
        @(Test-IbrLivePlanExpectation -Plan $script:Plan -Preview $errorPreview -ExpectedAction @('Create:SettingsCatalogPolicy') -ExpectedWrite $script:Writes) | Should -BeLike '*is Error: boom'
        @(Test-IbrLivePlanExpectation -Plan $script:Plan -Preview $script:Preview -ExpectedAction @('Create:SettingsCatalogPolicy') -ExpectedWrite @($script:Writes[0])) | Should -BeLike 'previewed writes are*'
        @(Test-IbrLivePlanExpectation -Plan $script:Plan -Preview $script:Preview -ExpectedAction @('Create:SettingsCatalogPolicy') -ExpectedWrite $script:Writes -MaxWrites 1) | Should -BeLike '*allows 1'
    }

    It 'compares a rollback preview with the operations and writes expected' {
        $preview = @(
            [pscustomobject]@{ seq = 4; operation = 'ASSIGN'; typeKey = 'SettingsCatalogPolicy'; status = 'NotNeeded'; writes = @(); message = '' },
            [pscustomobject]@{ seq = 2; operation = 'CREATE'; typeKey = 'SettingsCatalogPolicy'; status = 'WillWrite'; writes = @('DELETE /beta/deviceManagement/configurationPolicies/p1'); message = '' }
        )
        @(Test-IbrLiveRollbackExpectation -Preview $preview -ExpectedOperation @('CREATE:SettingsCatalogPolicy') -ExpectedWrite @('DELETE /beta/deviceManagement/configurationPolicies/p1') -MaxWrites 1).Count | Should -Be 0
        @(Test-IbrLiveRollbackExpectation -Preview $preview -ExpectedOperation @('ASSIGN:SettingsCatalogPolicy') -ExpectedWrite @('DELETE /beta/deviceManagement/configurationPolicies/p1')) | Should -BeLike 'operations to undo*'
        @(Test-IbrLiveRollbackExpectation -Preview $preview -ExpectedOperation @('CREATE:SettingsCatalogPolicy') -ExpectedWrite @('DELETE /beta/deviceManagement/configurationPolicies/p2')) | Should -BeLike 'previewed writes*'
        $failed = @($preview) + @([pscustomobject]@{ seq = 1; operation = 'UPDATE'; typeKey = 'X'; status = 'Error'; writes = @(); message = 'gone' })
        @(Test-IbrLiveRollbackExpectation -Preview $failed -ExpectedOperation @('CREATE:SettingsCatalogPolicy') -ExpectedWrite @('DELETE /beta/deviceManagement/configurationPolicies/p1')) | Should -BeLike '*failed: gone'
    }

    It 'checks the writes really sent: count, outcome, each previewed write, and writes outside the preview' {
        $sent = @(
            [pscustomobject]@{ method = 'GET'; path = '/beta/deviceManagement/configurationPolicies'; outcome = 'OK' },
            [pscustomobject]@{ method = 'POST'; path = '/beta/deviceManagement/configurationPolicies'; outcome = 'OK' },
            [pscustomobject]@{ method = 'POST'; path = '/beta/deviceManagement/configurationPolicies/c0ffee00-0000-4000-8000-000000000001/assign'; outcome = 'OK' }
        )
        $check = Test-IbrLiveSentWrite -Request $sent -ExpectedWrite $script:Writes -MaxWrites 2
        @($check.Problems).Count | Should -Be 0
        @($check.Extra).Count | Should -Be 0
        @((Test-IbrLiveSentWrite -Request $sent -ExpectedWrite $script:Writes -MaxWrites 1).Problems) | Should -BeLike '2 write(s) sent*'
        $missing = Test-IbrLiveSentWrite -Request @($sent[0], $sent[1]) -ExpectedWrite $script:Writes -MaxWrites 2
        @($missing.Problems) | Should -BeLike 'previewed write not sent: *assign'
        $extra = Test-IbrLiveSentWrite -Request @($sent) -ExpectedWrite @($script:Writes[0]) -MaxWrites 2
        @($extra.Extra) | Should -Be @('POST /beta/deviceManagement/configurationPolicies/c0ffee00-0000-4000-8000-000000000001/assign')
        $refused = Test-IbrLiveSentWrite -Request @([pscustomobject]@{ method = 'POST'; path = '/beta/deviceManagement/configurationPolicies'; outcome = 'HTTP 400' }) -ExpectedWrite @($script:Writes[0]) -MaxWrites 1
        @($refused.Problems) | Should -BeLike '*answered HTTP 400'
    }
}

Describe 'Live validation reads of the tenant state' {
    BeforeAll {
        $script:GroupId = 'b2000001-0000-4000-8000-0000000000aa'
        $script:FilterId = 'f1e2d3c4-0000-4000-8000-0000000000bb'
        $script:InventoryPath = Join-Path $TestDrive 'inventory.json'
        Save-IbrJsonFile -Path $script:InventoryPath -Confirm:$false -InputObject ([pscustomobject]@{ tenantId = $script:TargetTenant; objects = @(
                    [pscustomobject]@{ key = 'group-devices'; kind = 'Group'; id = $script:GroupId; displayName = 'IBR-TEST - Devices' },
                    [pscustomobject]@{ key = 'scopetag-tag'; kind = 'ScopeTag'; id = '7'; displayName = 'IBR-TEST - Tag' },
                    [pscustomobject]@{ key = 'filter-windows'; kind = 'AssignmentFilter'; id = $script:FilterId; displayName = 'IBR-TEST - Windows' },
                    [pscustomobject]@{ key = 'group-old'; kind = 'Group'; id = 'b2000001-0000-4000-8000-0000000000cc'; displayName = 'IBR-TEST - Old'; removedUtc = '2026-12-01T00:00:00Z' }
                ) })
        function Get-TestPrerequisiteResponse([string]$GroupDescription = 'test group', [string]$GroupName = 'IBR-TEST - Devices') {
            @{
                "/v1.0/groups/$($script:GroupId)" = @{ id = $script:GroupId; displayName = $GroupName; description = $GroupDescription }
                '/beta/deviceManagement/roleScopeTags/7' = @{ id = '7'; displayName = 'IBR-TEST - Tag' }
                "/beta/deviceManagement/assignmentFilters/$($script:FilterId)" = @{ id = $script:FilterId; displayName = 'IBR-TEST - Windows'; rule = '(device.osVersion -startsWith "10.0")' }
            }
        }
    }
    AfterEach { Set-IbrGraphTransport -Transport $null }

    It 'fingerprints the prerequisites that were not removed, and detects a change, a rename and a deletion' {
        Set-IbrGraphTransport -Transport (New-TestTextTransport -Responses (Get-TestPrerequisiteResponse))
        $before = @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $script:InventoryPath -TenantId $script:TargetTenant)
        $before.key | Should -Be @('group-devices', 'scopetag-tag', 'filter-windows')
        $before.status | Should -Be @('Present', 'Present', 'Present')
        @($before | Where-Object { $_.fingerprint -notmatch '^[0-9A-F]{64}$' }).Count | Should -Be 0
        @(Compare-IbrLivePrerequisiteFingerprint -Before $before -After @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $script:InventoryPath -TenantId $script:TargetTenant)).Count | Should -Be 0

        Set-IbrGraphTransport -Transport (New-TestTextTransport -Responses (Get-TestPrerequisiteResponse -GroupDescription 'changed'))
        @(Compare-IbrLivePrerequisiteFingerprint -Before $before -After @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $script:InventoryPath -TenantId $script:TargetTenant)) | Should -Be @("prerequisite group-devices ($($script:GroupId)) changed")
        Set-IbrGraphTransport -Transport (New-TestTextTransport -Responses (Get-TestPrerequisiteResponse -GroupName 'IBR-TEST - Renamed'))
        @(Compare-IbrLivePrerequisiteFingerprint -Before $before -After @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $script:InventoryPath -TenantId $script:TargetTenant)) | Should -BeLike '*is Renamed'
        $responses = Get-TestPrerequisiteResponse; $responses.Remove('/beta/deviceManagement/roleScopeTags/7')
        Set-IbrGraphTransport -Transport (New-TestTextTransport -Responses $responses)
        @(Compare-IbrLivePrerequisiteFingerprint -Before $before -After @(Get-IbrLivePrerequisiteFingerprint -InventoryPath $script:InventoryPath -TenantId $script:TargetTenant)) | Should -BeLike 'prerequisite scopetag-tag (7) is Missing'
        { Get-IbrLivePrerequisiteFingerprint -InventoryPath $script:InventoryPath -TenantId $script:SourceTenant } | Should -Throw '*inventory is for tenant*'
    }

    It 'confirms an absence on HTTP 404 or HTTP 400 ResourceNotFound only, and throws on any other error' {
        $path = '/beta/deviceManagement/configurationPolicies/p1'
        Set-IbrGraphTransport -Transport (New-TestTextTransport -Responses @{} -Errors @{ $path = 404 })
        $absent = Test-IbrLiveObjectAbsent -Type $script:ScType -EndpointPath '/deviceManagement/configurationPolicies' -TargetId 'p1'
        $absent.Absent | Should -BeTrue
        $absent.Get | Should -Be 'HTTP 404'
        Set-IbrGraphTransport -Transport (New-TestTextTransport -Responses @{} -Errors @{ $path = '{"error":{"code":"ResourceNotFound","message":"An error has occurred"}}' })
        $absent = Test-IbrLiveObjectAbsent -Type $script:ScType -EndpointPath '/deviceManagement/configurationPolicies' -TargetId 'p1'
        $absent.Absent | Should -BeTrue
        $absent.Get | Should -Be 'HTTP 400 ResourceNotFound'
        Set-IbrGraphTransport -Transport (New-TestTextTransport -Responses @{} -Errors @{ $path = '{"error":{"code":"BadRequest","message":"x"}}' })
        { Test-IbrLiveObjectAbsent -Type $script:ScType -EndpointPath '/deviceManagement/configurationPolicies' -TargetId 'p1' } | Should -Throw
        Set-IbrGraphTransport -Transport (New-TestTextTransport -Responses @{} -Errors @{ $path = 503 })
        { Test-IbrLiveObjectAbsent -Type $script:ScType -EndpointPath '/deviceManagement/configurationPolicies' -TargetId 'p1' } | Should -Throw
    }
}

Describe 'Live validation scenarios end to end (fake tenant)' {
    BeforeAll {
        Initialize-IbrFakeWritableGraph
        $script:BackupPath = (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 18, 9, 0, 0, [DateTimeKind]::Utc))).Path
        $script:Source = Import-IbrRestoreSource -Path $script:BackupPath -Catalog $script:Catalog
        # The assigned Settings Catalog policy of the fixtures (a string setting and a secret setting).
        $script:ScItem = @($script:Source.Items | Where-Object { $_.TypeKey -eq 'SettingsCatalogPolicy' -and @($_.Assignments).Count -gt 0 }) | Select-Object -First 1
        $script:CreateWrites = @('POST /beta/deviceManagement/configurationPolicies', 'POST /beta/deviceManagement/configurationPolicies/<new id>/assign')
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:TargetGroups
        $script:Fake = Get-IbrGraphTransport
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
        # Group reads by id (prerequisites) answered from the target groups; everything else by the fake tenant.
        $groups = @{}
        foreach ($group in $script:TargetGroups) { $groups['/v1.0/groups/' + $group.id] = $group }
        $fake = $script:Fake
        $script:Transport = {
            param($Method, $Uri, $Body)
            $path = ([Uri]$Uri).AbsolutePath
            if ($Method -eq 'GET' -and $groups.ContainsKey($path)) { return (ConvertTo-Json -InputObject $groups[$path] -Depth 5 -Compress) }
            # Setting definitions are Microsoft data known by every tenant.
            if ($Method -eq 'GET' -and $path -match '^/beta/deviceManagement/(configuration|compliance)Settings/') { return ('{"id":"' + $path.Split('/')[-1] + '"}') }
            & $fake $Method $Uri $Body
        }.GetNewClosure()
        Set-IbrGraphTransport -Transport $script:Transport
        $script:Inventory = Join-Path $TestDrive 'prerequisites.json'
        Save-IbrJsonFile -Path $script:Inventory -Confirm:$false -InputObject ([pscustomobject]@{ tenantId = $script:TargetTenant; objects = @($script:TargetGroups | ForEach-Object { [pscustomobject]@{ key = $_.mailNickname; kind = 'Group'; id = $_.id; displayName = $_.displayName } }) })
        function Invoke-TestRestore([hashtable]$Change = @{}) {
            $arguments = @{
                Run = (New-TestLiveRun -Name 'restore'); Catalog = $script:Catalog; Source = $script:Source; TargetTenantId = $script:TargetTenant; RunRoot = $script:RunRoot
                Mode = 'MissingOnly'; IncludeKey = @($script:ScItem.Key); ExpectedAction = @('Create:SettingsCatalogPolicy'); ExpectedWrite = $script:CreateWrites; PrerequisiteInventory = $script:Inventory; AcceptPartial = $true
            }
            foreach ($key in $Change.Keys) { $arguments[$key] = $Change[$key] }
            $output = @(Invoke-IbrLiveRestoreScenario @arguments -Confirm:$false)
            $output.Count | Should -Be 1 -Because 'the scenario returns one summary'
            return $output[0]
        }
        function Get-CreatedId($Result) { [string]@($Result.write.items | Where-Object action -eq 'Create')[0].targetId }
    }
    AfterEach {
        Get-IbrGraphSessionMode | Should -Be 'ReadWrite' -Because 'the guard restores the session mode'
        Get-IbrGraphWritePolicyState | Should -BeNullOrEmpty -Because 'the guard removes its write policy'
    }

    It 'runs the dry run only without -Execute: expectations checked, nothing written, evidence saved' {
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-TestRestore
        $result.status | Should -Be 'DryRunPassed'
        $script:IbrFakeStore.Writes.Count | Should -Be $before
        @($result.dryRun.preview.writes) | Should -Be $script:CreateWrites
        $result.prerequisites.before.status | Should -Be @('Present', 'Present')
        $summary = Get-Content -LiteralPath (Join-Path $result.folder 'summary.json') -Raw | ConvertFrom-Json
        $summary.status | Should -Be 'DryRunPassed'
        $summary.requests.other | Should -Be 0
        $summary.requests.get | Should -BeGreaterThan 0
        (Read-TestStep ([pscustomobject]@{ StepFile = Join-Path $result.folder 'steps.jsonl' }) | Where-Object step -eq 'DryRun').status | Should -Be @('Started', 'Succeeded')
        (Get-IbrGraphTransport).ToString() | Should -Be $script:Transport.ToString()
    }

    It 'stops before any write when the dry run does not match the expectations' {
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-TestRestore -Change @{ ExpectedWrite = @($script:CreateWrites[0]); MaxWrites = 2; Execute = $true }
        $result.status | Should -Be 'Stopped'
        @($result.problems) | Should -BeLike 'previewed writes are*'
        $script:IbrFakeStore.Writes.Count | Should -Be $before
        $result.write | Should -BeNullOrEmpty
        { Invoke-IbrLiveRestoreScenario -Run (New-TestLiveRun -Name 'nowrite') -Catalog $script:Catalog -Source $script:Source -TargetTenantId $script:TargetTenant -RunRoot $script:RunRoot -ExpectedAction @() -ExpectedWrite @() -Execute -Confirm:$false } | Should -Throw '*at least one expected write*'
    }

    It 'with -Execute sends only the previewed writes, validates the object, checks idempotence and the prerequisites' {
        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-TestRestore -Change @{ Execute = $true }
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        @($script:IbrFakeStore.Writes | Select-Object -Skip $before | ForEach-Object { $_.Method }) | Should -Be @('POST', 'POST')
        @($result.write.sent).Count | Should -Be 2
        @($result.write.underCreatedObjects).Count | Should -Be 0
        @($result.write.items | Where-Object action -eq 'Create').validation | Should -BeIn @('Verified', 'Partial')
        $result.idempotence.result | Should -Be 'NoChange'
        $result.idempotence.writesNeeded | Should -Be 0
        @($result.prerequisites.after).Count | Should -Be 2
        $script:CreatedRun = $result
    }

    It 'fails after the writes when the post-restore validation is Partial and Partial is not accepted' {
        $validation = @($script:CreatedRun.write.items | Where-Object action -eq 'Create')[0].validation
        if ($validation -ne 'Partial') { Set-ItResult -Skipped -Because 'the fixture policy validated Verified'; return }
        $rollback = Invoke-IbrLiveRollbackScenario -Run (New-TestLiveRun -Name 'cleanup') -Catalog $script:Catalog -RunFolder $script:CreatedRun.write.runFolder -TargetTenantId $script:TargetTenant -ExpectedOperation @('CREATE:SettingsCatalogPolicy') -ExpectedWrite @('DELETE /beta/deviceManagement/configurationPolicies/' + (Get-CreatedId $script:CreatedRun)) -Execute -VerifyDelaySeconds 0 -Confirm:$false
        $rollback.status | Should -Be 'Passed'
        $strict = Invoke-TestRestore -Change @{ Execute = $true; AcceptPartial = $false }
        $strict.status | Should -Be 'Failed'
        @($strict.problems) | Should -BeLike '*post-restore validation Partial'
        $script:CreatedRun = $strict
    }

    It 'rolls back the creation: preview first, one DELETE, journal and tenant checked, prerequisites unchanged' {
        $runFolder = $script:CreatedRun.write.runFolder
        $targetId = Get-CreatedId $script:CreatedRun
        $delete = 'DELETE /beta/deviceManagement/configurationPolicies/' + $targetId
        $sha = (Get-FileHash -LiteralPath (Join-Path $runFolder 'journal.jsonl') -Algorithm SHA256).Hash
        $arguments = @{ Catalog = $script:Catalog; RunFolder = $runFolder; TargetTenantId = $script:TargetTenant; ExpectedOperation = @('CREATE:SettingsCatalogPolicy'); ExpectedWrite = @($delete); ExpectedJournalSha256 = $sha; PrerequisiteInventory = $script:Inventory; VerifyDelaySeconds = 0 }
        $dry = Invoke-IbrLiveRollbackScenario -Run (New-TestLiveRun -Name 'rbdry') @arguments -Confirm:$false
        $dry.status | Should -Be 'DryRunPassed'
        (Get-FileHash -LiteralPath (Join-Path $runFolder 'journal.jsonl') -Algorithm SHA256).Hash | Should -Be $sha
        $wrong = Invoke-IbrLiveRollbackScenario -Run (New-TestLiveRun -Name 'rbwrong') @arguments -ExpectedJournalSha256 ('0' * 64) -Execute -Confirm:$false
        $wrong.status | Should -Be 'Stopped'
        @($wrong.problems) | Should -BeLike 'The journal changed*'

        $before = $script:IbrFakeStore.Writes.Count
        $result = Invoke-IbrLiveRollbackScenario -Run (New-TestLiveRun -Name 'rb') @arguments -Execute -Confirm:$false
        $result.status | Should -Be 'Passed' -Because (@($result.problems) -join '; ')
        @($script:IbrFakeStore.Writes | Select-Object -Skip $before | ForEach-Object { '{0} {1}' -f $_.Method, $_.Path }) | Should -Be @("DELETE /deviceManagement/configurationPolicies/$targetId")
        $result.journal.prefixUnchanged | Should -BeTrue
        $result.journalStates.rollback | Should -Be @('Succeeded')
        $result.journalStates.verification | Should -Be @('Verified')
        $result.liveCheck.live | Should -Be @('Verified')
        @($result.liveCheck.details) | Should -BeLike 'GET HTTP 404*'

        # AlreadyRolledBack comes from the journal: nothing left to undo, and nothing is written.
        $again = Invoke-IbrLiveRollbackScenario -Run (New-TestLiveRun -Name 'rbagain') -Catalog $script:Catalog -RunFolder $runFolder -TargetTenantId $script:TargetTenant -ExpectedOperation @() -ExpectedWrite @() -Confirm:$false
        $again.status | Should -Be 'DryRunPassed'
        @($again.dryRun | Where-Object seq -eq 2).status | Should -Be 'AlreadyRolledBack'
    }

    It 'records a failed verification apart from the delete, then a read-only check reconciles it (append only)' {
        $created = Invoke-TestRestore -Change @{ Execute = $true }
        $created.status | Should -Be 'Passed' -Because (@($created.problems) -join '; ')
        $runFolder = $created.write.runFolder
        $targetId = Get-CreatedId $created
        $newError = ${function:New-IbrFakeHttpException}
        $deleted = [ref]$false
        $inner = $script:Transport
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if ($Method -eq 'DELETE') { $deleted.Value = $true; return (& $inner $Method $Uri $Body) }
            if ($deleted.Value -and $Method -eq 'GET' -and ([Uri]$Uri).AbsolutePath -like "*/configurationPolicies/$targetId*") { throw (& $newError -StatusCode 503 -Message 'Service unavailable') }
            & $inner $Method $Uri $Body
        }.GetNewClosure()
        try { $failed = Invoke-IbrLiveRollbackScenario -Run (New-TestLiveRun -Name 'rbfail') -Catalog $script:Catalog -RunFolder $runFolder -TargetTenantId $script:TargetTenant -ExpectedOperation @('CREATE:SettingsCatalogPolicy') -ExpectedWrite @("DELETE /beta/deviceManagement/configurationPolicies/$targetId") -Execute -VerifyAttempts 1 -VerifyDelaySeconds 0 -Confirm:$false }
        finally { Set-IbrGraphTransport -Transport $script:Transport }
        $failed.status | Should -Be 'Failed'
        $failed.journalStates.rollback | Should -Be @('Succeeded') -Because 'the delete itself succeeded'
        $failed.journalStates.verification | Should -Be @('Failed')
        $journal = @(Read-IbrRestoreJournal -RunFolder $runFolder | Where-Object { $_.operation -like '*ROLLBACK*' })
        @($journal | ForEach-Object { '{0} {1}' -f $_.operation, $_.status }) | Should -Be @('ROLLBACK_CREATE Started', 'ROLLBACK_CREATE Succeeded', 'VERIFY_ROLLBACK_CREATE Failed')

        $bytes = [IO.File]::ReadAllBytes((Join-Path $runFolder 'journal.jsonl'))
        $check = Invoke-IbrLiveVerifyScenario -Run (New-TestLiveRun -Name 'verify') -Catalog $script:Catalog -RunFolder $runFolder -TargetTenantId $script:TargetTenant -PrerequisiteInventory $script:Inventory -PrerequisiteBaseline (Join-Path $created.folder 'summary.json') -Confirm:$false
        $check.status | Should -Be 'Passed' -Because (@($check.problems) -join '; ')
        $check.liveCheck.live | Should -Be @('Verified')
        $check.liveCheck.journalVerification | Should -Be @('Failed')
        $check.journal.unchangedByChecks | Should -BeTrue
        $check.requests.other | Should -Be 0
        [IO.File]::ReadAllBytes((Join-Path $runFolder 'journal.jsonl')).Length | Should -Be $bytes.Length

        $whatIf = Invoke-IbrLiveVerifyScenario -Run (New-TestLiveRun -Name 'verifywhatif') -Catalog $script:Catalog -RunFolder $runFolder -TargetTenantId $script:TargetTenant -AppendReconciliation -WhatIf
        @($whatIf.journal.reconciliationSeq).Count | Should -Be 0
        $whatIf.requests.get | Should -BeGreaterThan 0 -Because 'the guard and the request journal are installed under -WhatIf too'
        Test-Path -LiteralPath (Join-Path $whatIf.folder 'summary.json') | Should -BeTrue -Because 'the evidence is written under -WhatIf too'
        [IO.File]::ReadAllBytes((Join-Path $runFolder 'journal.jsonl')).Length | Should -Be $bytes.Length

        $reconciled = Invoke-IbrLiveVerifyScenario -Run (New-TestLiveRun -Name 'reconcile') -Catalog $script:Catalog -RunFolder $runFolder -TargetTenantId $script:TargetTenant -AppendReconciliation -Confirm:$false
        $reconciled.status | Should -Be 'Passed' -Because (@($reconciled.problems) -join '; ')
        @($reconciled.journal.reconciliationSeq).Count | Should -Be 1
        $reconciled.journal.prefixUnchanged | Should -BeTrue
        $after = [IO.File]::ReadAllBytes((Join-Path $runFolder 'journal.jsonl'))
        [Linq.Enumerable]::SequenceEqual([byte[]]$after[0..($bytes.Length - 1)], [byte[]]$bytes) | Should -BeTrue
        $state = @(Get-IbrRollbackVerificationState -RunFolder $runFolder)[0]
        $state.verification | Should -Be 'Verified'
        $state.reconciled | Should -BeTrue
        @($state.failedVerifications).Count | Should -Be 1 -Because 'the failed verification stays in the journal'
    }

    It 'never writes during a read-only verification, and stops for a run folder of another tenant' {
        $other = Invoke-IbrLiveVerifyScenario -Run (New-TestLiveRun -Name 'other') -Catalog $script:Catalog -RunFolder $script:CreatedRun.write.runFolder -TargetTenantId $script:SourceTenant -Confirm:$false
        $other.status | Should -Be 'Stopped'
        @($other.problems) | Should -BeLike '*belongs to tenant*'
        $other.requests.total | Should -Be 0
    }
}

Describe 'Live validation scripts' {
    BeforeAll {
        $script:ToolFiles = @(Get-ChildItem -LiteralPath $script:ToolFolder -File | Where-Object { $_.Extension -in @('.ps1', '.psm1', '.md') })
        $script:Scripts = @($script:ToolFiles | Where-Object { $_.Extension -eq '.ps1' -and $_.Name -ne 'SmartM365-IntuneBackupRecovery-LiveCampaign.ps1' })
        $script:CampaignScript = @($script:ToolFiles | Where-Object Name -eq 'SmartM365-IntuneBackupRecovery-LiveCampaign.ps1')[0]
    }

    It 'has the three scripts and the campaign script, each parsing without error' {
        @($script:Scripts.Name) + @($script:CampaignScript.Name) | Sort-Object | Should -Be @('SmartM365-IntuneBackupRecovery-LiveCampaign.ps1', 'SmartM365-IntuneBackupRecovery-LiveRestore.ps1', 'SmartM365-IntuneBackupRecovery-LiveRollback.ps1', 'SmartM365-IntuneBackupRecovery-LiveVerify.ps1')
        foreach ($file in @($script:Scripts) + @($script:CampaignScript)) {
            $errors = $null
            [void][Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$errors)
            @($errors).Count | Should -Be 0 -Because $file.Name
        }
    }

    It 'requires -Tenant and -ConfirmTenant, signs in through the guarded connection, and writes only with -Execute' {
        foreach ($file in $script:Scripts) {
            $ast = [Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
            $mandatory = @($ast.ParamBlock.Parameters | Where-Object { @($_.Attributes | Where-Object { $_.Extent.Text -match 'Mandatory\s*=\s*\$true' }).Count -gt 0 } | ForEach-Object { $_.Name.VariablePath.UserPath })
            $mandatory | Should -Contain 'Tenant'
            $mandatory | Should -Contain 'ConfirmTenant'
            $text = Get-Content -LiteralPath $file.FullName -Raw
            $text | Should -Match 'Connect-IbrLiveTenant'
            $text | Should -Not -Match '(?<!Dis)Connect-IbrGraph|Connect-MgGraph|Invoke-MgGraphRequest|Set-IbrGraphWritePolicy|Set-IbrGraphTransport'
        }
        (Get-Content -LiteralPath (Join-Path $script:ToolFolder 'SmartM365-IntuneBackupRecovery-LiveVerify.ps1') -Raw) | Should -Not -Match '\$Execute'
        # The campaign signs in through Connect-IbrLiveTenant in its module and never touches the Graph session directly.
        $campaign = (Get-Content -LiteralPath $script:CampaignScript.FullName -Raw) + (Get-Content -LiteralPath (Join-Path $script:ToolFolder 'SmartM365.IntuneBackupRecovery.LiveCampaign.psm1') -Raw)
        $campaign | Should -Match 'Connect-IbrLiveTenant'
        $campaign | Should -Not -Match '(?<!Dis)Connect-IbrGraph|Connect-MgGraph|Invoke-MgGraphRequest|Set-IbrGraphWritePolicy|Set-IbrGraphTransport'
    }

    It 'asks for read permissions only in a dry run, whatever the scripts pass as write types ($null, empty)' {
        $types = @($script:Catalog.types | Where-Object key -in @('SettingsCatalogPolicy', 'ScopeTag', 'AssignmentFilter'))
        $read = @(Get-IbrLiveScope -ReadType $types -Prerequisites)
        @(Get-IbrLiveScope -ReadType $types -WriteType $null -Prerequisites) | Should -Be $read
        @(Get-IbrLiveScope -ReadType $types -WriteType @() -Prerequisites) | Should -Be $read
        @(Get-IbrLiveScope -ReadType $types -WriteType @($null) -Prerequisites) | Should -Be $read
        @($read | Where-Object { $_ -like '*ReadWrite*' }).Count | Should -Be 0
        @(Get-IbrLiveScope -ReadType $types -WriteType $types -Prerequisites | Where-Object { $_ -like '*ReadWrite*' }).Count | Should -BeGreaterThan 0
        foreach ($file in $script:Scripts) {
            (Get-Content -LiteralPath $file.FullName -Raw) | Should -Not -Match 'else \{ @\(\) \}' -Because ($file.Name + ': an if/else assignment whose else is an empty array gives $null, not an empty array')
        }
    }
    It 'contains no tenant or object id, no local path and no reference to a scratch folder' {
        foreach ($file in $script:ToolFiles) {
            $text = Get-Content -LiteralPath $file.FullName -Raw
            $text | Should -Not -Match '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}' -Because $file.Name
            $text | Should -Not -Match '(?i)[a-z]:\\(users|wch|tmp)|scratchpad|onmicrosoft\.com' -Because $file.Name
        }
    }

    It 'refuses a Production profile before any sign-in (exit code 1, no evidence folder)' {
        $configPath = Join-Path $TestDrive 'live-config.json'
        $template = Get-Content -LiteralPath (Join-Path $script:AppRoot 'SmartM365-IntuneBackupRecovery.config.json.template') -Raw | ConvertFrom-Json
        $template.Tenants.test.TenantId = $script:TargetTenant
        $template.Tenants.test.Environment = 'Production'
        $template.Paths.RunRoot = Join-Path $TestDrive 'script-runs'
        $template.Paths.LogDirectory = Join-Path $TestDrive 'script-logs'
        $template | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $configPath -Encoding utf8
        $output = & pwsh -NoProfile -NonInteractive -File (Join-Path $script:ToolFolder 'SmartM365-IntuneBackupRecovery-LiveRestore.ps1') -Tenant test -ConfirmTenant $script:TargetTenant -BackupPath $script:BackupPath -ExpectedAction 'Create:SettingsCatalogPolicy' -ConfigPath $configPath 2>&1
        $LASTEXITCODE | Should -Be 1 -Because ($output -join "`n")
        Test-Path -LiteralPath (Join-Path $TestDrive 'LiveValidation') | Should -BeFalse
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCq0895MfE2kN77
# 7KstH4yrvzYIR1aFZKQd04PiqvTW4qCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEICIeY1ikrjGcHYAVEjek9MbXAWpRAz3b1L64Km1z3+3XMA0GCSqG
# SIb3DQEBAQUABIIBgA+1DfWPFE4Sjih0e3th2RIVjA6BkF30RfehmhA+oL/+qRqW
# sTnOSUofUxlDedrLt1DBIB5aNFDk+UVANXsBQq0gXuEf67qGO6qexyfkFps9quas
# h2IYuTIH6WAT/Xo/9tFRpTSQQ1EZdCQ7PR+L+EG5DtWJ+BflNTbifCO6qOe8aoZy
# +wbFZVe8g9pXqJaWqVtVOtm5rY3X0nVQVSgEmwYLddyidARtg22GIR8QVU6MiiFt
# SnNupB7ghCirECKx1WC0Gt3N+A+WPloxcfsDzgHKkCuH3zKMWGniNyCrzk9cZXFq
# 8gd55t0/4OGejY5kJnom9Qov/CuTZ9//8WAafDdqn9zshHQpEKXhOFSy1iha3gqV
# U+NOTxpimnyyvgUWGFvRIb0hMCqhWwpjAOlpM3y8yHHcsvaU0F3yCchqbhFLXW65
# TWWQgoRaLXA6bzsjWvrxfSCUXQK/poarGcnawYSGSIX0GMQXFQBJShGn6dZvBhJk
# LW0ZJklg+RjVsEsrhqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTJaMC8GCSqGSIb3DQEJBDEiBCA+pPG+DhIIun63zzfaZlhEG8SINcLtbL5Z3wCw
# dAaaAzANBgkqhkiG9w0BAQEFAASCAgBOjRGC+cdsAJIlpgvpZ7GJGtZ0Xxx1t+N7
# ealaVXqxy1FjB5wf2twPlWaSsZrKDf5ZzY4tOyrw6gN5yy7aKpDLNNdL+cMcAOF+
# 0J1Q2oWnflMvbwNPO0XvxXXx37NcDt+mvcxpeOI8YzfL1UCEaLZMwcF+NB81JtDh
# JpPhV2hrWk7CDCINWscYW20ZHYVVG9XdRyPTtN+WOyy/QD3eqycc89uMGRtTRd10
# Fyte11fVU02x1QHNaZYa91RIt8+/7ZJHuM31I/dvwCv0hsJmwCs02RkRoX7LbwNM
# hxC5eQqJe2uBeCDS87TbCkOHEj8oeoFM5A/x4RSmNVAc3uZG1042RzYA0mP8s7PV
# gOfWGkY2/HIEDkwWJQAnvvcVIhPh9CRnwuf7Y9WFi6xS34i37Iz/bE7thnmGdpbK
# aZ3iKkgEmsl7+OzcBJ513EKpQu4M/S0Sb7aR7inTRUx/f6xwiJ9aIZo/EiZ4cjgN
# 6jNu2aQsKC6Blf9FLQjtH/LKQJoHyzaIwFuwcSDulFbPo8ICHelD8aQIumXTB5vV
# Zc9tuKMOOl9uz88k7cZhj4vnccBOyAKDFfRH+sE4hN7uJIGKjJkVTtQlNGAW3CMJ
# kc0j3yXaNVG0ETOI9MvP89tN/GG3IupnB/Yu+gEc3FmjfswTxSoL0RgfUqqV7Raw
# /iqZos7TOA==
# SIG # End signature block
