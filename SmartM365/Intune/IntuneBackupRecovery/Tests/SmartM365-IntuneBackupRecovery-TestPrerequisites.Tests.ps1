#Requires -Version 7.2
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    IBR-TEST prerequisite scripts, on a simulated tenant: definition checks, idempotent
    creation, inventory, ownership checks before any deletion, target and permission gates.
    No real tenant is contacted.
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    $script:ToolRoot = Join-Path $script:AppRoot 'Tools\TestPrerequisites'
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1') -Force
    Import-Module (Join-Path $script:ToolRoot 'SmartM365.IntuneBackupRecovery.TestPrerequisites.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0 -SleepMultiplier 0
    $script:DefinitionPath = Join-Path $script:ToolRoot 'SmartM365.IntuneBackupRecovery.TestPrerequisites.json'
    $script:Definition = Import-IbrPrereqDefinition -Path $script:DefinitionPath
    $script:TenantId = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'

    # Simulated tenant: three collections, every request recorded.
    function Initialize-PrereqFakeTenant {
        param([hashtable]$Seed = @{})
        $store = @{ Group = [Collections.Generic.List[object]]::new(); AssignmentFilter = [Collections.Generic.List[object]]::new(); ScopeTag = [Collections.Generic.List[object]]::new(); Requests = [Collections.Generic.List[string]]::new() }
        foreach ($kind in $Seed.Keys) { foreach ($item in $Seed[$kind]) { $store[$kind].Add([pscustomobject]$item) } }
        $script:PrereqStore = $store
        # The transport is a closure: it cannot see the functions of this file, so keep a reference.
        $newError = ${function:New-IbrFakeHttpException}
        $paths = @{ '/v1.0/groups' = 'Group'; '/beta/deviceManagement/assignmentFilters' = 'AssignmentFilter'; '/beta/deviceManagement/roleScopeTags' = 'ScopeTag' }
        $transport = {
            param($Method, $Uri, $Body)
            $parsed = [Uri]$Uri
            $path = $parsed.AbsolutePath
            $store.Requests.Add(('{0} {1}' -f $Method, $path))
            $collection = $paths.Keys | Where-Object { $path -eq $_ -or $path.StartsWith($_ + '/') } | Select-Object -First 1
            if (-not $collection) { throw (& $newError -StatusCode 404 -Message "No route $path") }
            $list = $store[$paths[$collection]]
            $id = if ($path.Length -gt $collection.Length) { $path.Substring($collection.Length + 1) } else { '' }
            if (-not $id) {
                if ($Method -eq 'GET') {
                    $values = @($list)
                    if ($parsed.Query -like '*startswith(displayName,*') { $values = @($values | Where-Object { $_.displayName.StartsWith('IBR-TEST') }) }
                    return (ConvertTo-Json -InputObject @{ value = $values } -Depth 10)
                }
                if ($Method -eq 'POST') {
                    $item = $Body | ConvertFrom-Json
                    $item | Add-Member -NotePropertyName id -NotePropertyValue ([guid]::NewGuid().ToString())
                    $list.Add($item)
                    return (ConvertTo-Json -InputObject $item -Depth 10)
                }
            }
            $found = @($list | Where-Object { $_.id -eq $id })
            if ($found.Count -eq 0) { throw (& $newError -StatusCode 404 -Message 'Not found') }
            if ($Method -eq 'GET') { return (ConvertTo-Json -InputObject $found[0] -Depth 10) }
            if ($Method -eq 'DELETE') { [void]$list.Remove($found[0]); return '' }
            throw (& $newError -StatusCode 405 -Message 'Not allowed')
        }.GetNewClosure()
        $script:PrereqTransport = $transport
        Set-IbrGraphTransport -Transport $transport
    }
    function New-PrereqRun {
        param([string]$InventoryPath)
        $inventory = Read-IbrPrereqInventory -Path $InventoryPath -TenantId $script:TenantId
        if ($null -eq $inventory) { $inventory = New-IbrPrereqInventory -TenantId $script:TenantId -TenantProfileName 'test' }
        $plan = @(New-IbrPrereqPlan -Definition $script:Definition -Existing (Get-IbrPrereqTenantObject) -Inventory $inventory)
        return [pscustomobject]@{ Inventory = $inventory; Plan = $plan }
    }
    function Get-Writes { @($script:PrereqStore.Requests | Where-Object { $_ -notlike 'GET *' }) }
}

AfterAll { Set-IbrGraphTransport -Transport $null }

Describe 'IBR-TEST definition' {
    It 'lists only fictitious IBR-TEST objects of the three kinds' {
        @($script:Definition.objects).Count | Should -Be 7
        foreach ($object in $script:Definition.objects) {
            $object.displayName | Should -BeLike 'IBR-TEST - *'
            $object.kind | Should -BeIn @('Group', 'AssignmentFilter', 'ScopeTag')
        }
        @($script:Definition.objects | Where-Object displayName -eq 'IBR-TEST - Duplicate').Count | Should -Be 2
        $script:Definition.mustNotExist[0].displayName | Should -Be 'IBR-TEST - Missing'
    }

    It 'refuses <Case>' -ForEach @(
        @{ Case = 'a name without the IBR-TEST prefix'; Change = { param($d) $d.objects[0].displayName = 'Devices' }; Message = '*must be named*' }
        @{ Case = 'a key used twice'; Change = { param($d) $d.objects[1].key = $d.objects[0].key }; Message = '*used twice*' }
        @{ Case = 'an unknown kind'; Change = { param($d) $d.objects[0].kind = 'User' }; Message = '*unknown kind*' }
        @{ Case = 'a shared name without allowDuplicateName'; Change = { param($d) $d.objects[1].displayName = $d.objects[0].displayName }; Message = '*allowDuplicateName*' }
        @{ Case = 'a group mailNickname without the ibr-test prefix'; Change = { param($d) $d.objects[0].mailNickname = 'devices' }; Message = '*mailNickname*' }
        @{ Case = 'a mustNotExist name without the prefix'; Change = { param($d) $d.mustNotExist[0].displayName = 'Missing' }; Message = '*mustNotExist*' }
    ) {
        $definition = Get-Content -LiteralPath $script:DefinitionPath -Raw | ConvertFrom-Json -Depth 20
        & $Change $definition
        $path = Join-Path $TestDrive ('definition-{0}.json' -f [guid]::NewGuid())
        $definition | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath $path -Encoding utf8
        { Import-IbrPrereqDefinition -Path $path } | Should -Throw $Message
    }
}

Describe 'Target and permission gates' {
    It 'refuses a <Name> tenant profile' -ForEach @(
        @{ Name = 'Production'; TenantProfile = [pscustomobject]@{ Name = 'prod'; Environment = 'Production'; Usage = 'BackupOnly'; AuthMode = 'Certificate' }; Message = '*Environment=Test*' }
        @{ Name = 'BackupOnly test'; TenantProfile = [pscustomobject]@{ Name = 'src'; Environment = 'Test'; Usage = 'BackupOnly'; AuthMode = 'Delegated' }; Message = '*BackupOnly*' }
        @{ Name = 'certificate test'; TenantProfile = [pscustomobject]@{ Name = 'app'; Environment = 'Test'; Usage = 'BackupAndRestore'; AuthMode = 'Certificate' }; Message = '*delegated*' }
    ) {
        { Assert-IbrPrereqTargetProfile -TenantProfile $TenantProfile } | Should -Throw $Message
    }

    It 'accepts a delegated Test profile that can restore' {
        { Assert-IbrPrereqTargetProfile -TenantProfile ([pscustomobject]@{ Name = 'test'; Environment = 'Test'; Usage = 'BackupAndRestore'; AuthMode = 'Delegated' }) } | Should -Not -Throw
    }

    It 'needs the target tenant id typed, as a GUID, equal to the connected tenant' {
        { Assert-IbrPrereqConfirmTenant -ConfirmTenant '' } | Should -Throw '*-ConfirmTenant*'
        { Assert-IbrPrereqConfirmTenant -ConfirmTenant 'contoso.onmicrosoft.com' } | Should -Throw '*GUID*'
        { Assert-IbrPrereqConfirmTenant -ConfirmTenant $script:TenantId -ConnectedTenantId '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64' } | Should -Throw '*does not match*'
        { Assert-IbrPrereqConfirmTenant -ConfirmTenant $script:TenantId -ConnectedTenantId $script:TenantId } | Should -Not -Throw
    }

    It 'asks read permissions for -WhatIf, write permissions to create, and finds the missing ones' {
        Get-IbrPrereqPermission | Should -Be @('Group.Read.All', 'DeviceManagementRBAC.Read.All', 'DeviceManagementConfiguration.Read.All')
        Get-IbrPrereqPermission -Write | Should -Be @('Group.ReadWrite.All', 'DeviceManagementRBAC.ReadWrite.All', 'DeviceManagementConfiguration.ReadWrite.All')
        Get-IbrPrereqMissingPermission -Required (Get-IbrPrereqPermission -Write) -Granted @('Group.ReadWrite.All', 'DeviceManagementRBAC.Read.All') | Should -Be @('DeviceManagementRBAC.ReadWrite.All', 'DeviceManagementConfiguration.ReadWrite.All')
        @(Get-IbrPrereqMissingPermission -Required (Get-IbrPrereqPermission) -Granted (Get-IbrPrereqPermission -Write)).Count | Should -Be 0
    }
}

Describe 'Creation' {
    It 'creates every object once with its marker and records it in the inventory' {
        Initialize-PrereqFakeTenant
        $inventoryPath = Join-Path $TestDrive 'create\inventory.json'
        $run = New-PrereqRun -InventoryPath $inventoryPath
        @($run.Plan | Where-Object action -eq 'Create').Count | Should -Be 7
        ($run.Plan | Where-Object displayName -eq 'IBR-TEST - Missing').action | Should -Be 'Absent'
        $results = @(Invoke-IbrPrereqCreate -Definition $script:Definition -Plan $run.Plan -Inventory $run.Inventory -InventoryPath $inventoryPath -Confirm:$false)
        @($results | Where-Object status -eq 'Created').Count | Should -Be 7
        $script:PrereqStore.Group.Count | Should -Be 5
        $script:PrereqStore.AssignmentFilter[0].rule | Should -Be '(device.deviceName -startsWith "IBR-TEST")'
        $group = $script:PrereqStore.Group | Where-Object mailNickname -eq 'ibr-test-devices'
        $group.securityEnabled | Should -BeTrue
        $group.mailEnabled | Should -BeFalse
        @($group.groupTypes).Count | Should -Be 0
        foreach ($kind in 'Group', 'AssignmentFilter', 'ScopeTag') { foreach ($object in $script:PrereqStore[$kind]) { Test-IbrPrereqOwned -Object $object | Should -BeTrue } }
        $saved = Read-IbrPrereqInventory -Path $inventoryPath -TenantId $script:TenantId
        @($saved.objects).Count | Should -Be 7
        foreach ($entry in $saved.objects) {
            $entry.status | Should -Be 'Created'
            $entry.verified | Should -Be 'Verified'
            @($script:PrereqStore[$entry.kind] | Where-Object id -eq $entry.id).Count | Should -Be 1
        }
        @(Get-Writes | Where-Object { $_ -like 'POST *' }).Count | Should -Be 7
    }

    It 'is idempotent: a second run plans nothing and writes nothing' {
        $before = $script:PrereqStore.Requests.Count
        $inventoryPath = Join-Path $TestDrive 'create\inventory.json'
        $run = New-PrereqRun -InventoryPath $inventoryPath
        @($run.Plan | Where-Object action -eq 'Exists').Count | Should -Be 7
        $null = Invoke-IbrPrereqCreate -Definition $script:Definition -Plan $run.Plan -Inventory $run.Inventory -InventoryPath $inventoryPath -Confirm:$false
        @($script:PrereqStore.Requests | Select-Object -Skip $before | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
        $script:PrereqStore.Group.Count | Should -Be 5
    }

    It 'adopts an object that carries its marker but is not in the inventory, without changing it' {
        $tag = @{ id = 'aa000001-0000-4000-8000-000000000001'; displayName = 'IBR-TEST - Tag'; description = (Get-IbrPrereqMarker -Key 'scopetag-tag') }
        Initialize-PrereqFakeTenant -Seed @{ ScopeTag = @($tag) }
        $inventoryPath = Join-Path $TestDrive 'adopt\inventory.json'
        $run = New-PrereqRun -InventoryPath $inventoryPath
        ($run.Plan | Where-Object key -eq 'scopetag-tag').action | Should -Be 'Adopt'
        $null = Invoke-IbrPrereqCreate -Definition $script:Definition -Plan $run.Plan -Inventory $run.Inventory -InventoryPath $inventoryPath -Confirm:$false
        @(Get-Writes | Where-Object { $_ -like '*roleScopeTags*' }).Count | Should -Be 0
        ((Read-IbrPrereqInventory -Path $inventoryPath).objects | Where-Object key -eq 'scopetag-tag').status | Should -Be 'Adopted'
    }

    It 'stops before any write when an object with the same name was not created by the script' {
        $foreign = @{ id = 'bb000001-0000-4000-8000-000000000001'; displayName = 'IBR-TEST - Devices'; description = 'Made by hand'; mailNickname = 'devices'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }
        Initialize-PrereqFakeTenant -Seed @{ Group = @($foreign) }
        $inventoryPath = Join-Path $TestDrive 'conflict\inventory.json'
        $run = New-PrereqRun -InventoryPath $inventoryPath
        $conflict = $run.Plan | Where-Object key -eq 'group-devices'
        $conflict.action | Should -Be 'Conflict'
        $conflict.reason | Should -BeLike '*did not create*'
        { Invoke-IbrPrereqCreate -Definition $script:Definition -Plan $run.Plan -Inventory $run.Inventory -InventoryPath $inventoryPath -Confirm:$false } | Should -Throw '*conflicts*'
        @(Get-Writes).Count | Should -Be 0
        Test-Path -LiteralPath $inventoryPath | Should -BeFalse
        $script:PrereqStore.Group[0].description | Should -Be 'Made by hand'
    }

    It 'still creates both duplicate groups next to a foreign group of that name, and reports a group that must not exist' {
        $foreign = @{ id = 'cc000001-0000-4000-8000-000000000001'; displayName = 'IBR-TEST - Duplicate'; description = ''; mailNickname = 'other'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }
        $missing = @{ id = 'cc000002-0000-4000-8000-000000000002'; displayName = 'IBR-TEST - Missing'; description = ''; mailNickname = 'missing'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }
        Initialize-PrereqFakeTenant -Seed @{ Group = @($foreign, $missing) }
        $run = New-PrereqRun -InventoryPath (Join-Path $TestDrive 'dup\inventory.json')
        @($run.Plan | Where-Object { $_.displayName -eq 'IBR-TEST - Duplicate' -and $_.action -eq 'Create' }).Count | Should -Be 2
        $warning = $run.Plan | Where-Object displayName -eq 'IBR-TEST - Missing'
        $warning.action | Should -Be 'Warning'
        $warning.id | Should -Be 'cc000002-0000-4000-8000-000000000002'
    }

    It 'refuses an inventory of another tenant' {
        $path = Join-Path $TestDrive 'other\inventory.json'
        Save-IbrPrereqInventory -Inventory (New-IbrPrereqInventory -TenantId '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64') -Path $path
        { Read-IbrPrereqInventory -Path $path -TenantId $script:TenantId } | Should -Throw '*belongs to tenant*'
    }

    It 'never writes when -WhatIf is used' {
        Initialize-PrereqFakeTenant
        $inventoryPath = Join-Path $TestDrive 'whatif\inventory.json'
        $run = New-PrereqRun -InventoryPath $inventoryPath
        $null = Invoke-IbrPrereqCreate -Definition $script:Definition -Plan $run.Plan -Inventory $run.Inventory -InventoryPath $inventoryPath -WhatIf
        @(Get-Writes).Count | Should -Be 0
        Test-Path -LiteralPath $inventoryPath | Should -BeFalse
    }
}

Describe 'Simulation lock (-WhatIf) in the engine' {
    AfterEach { Disable-IbrPrereqReadOnlyGuard; Set-IbrGraphSessionMode -Mode ReadWrite }

    It 'refuses POST, PATCH and DELETE in the engine and again in the transport, and journals every request' {
        Initialize-PrereqFakeTenant
        $fake = $script:PrereqStore
        $inner = { param($Method, $Uri, $Body) '{"value":[]}' }
        Enable-IbrPrereqReadOnlyGuard -InnerTransport $inner
        Get-IbrGraphSessionMode | Should -Be 'ReadOnly'
        foreach ($method in 'POST', 'PATCH', 'DELETE') {
            { Invoke-IbrGraphRequest -Method $method -Uri '/groups' -Api v1.0 -Body @{ displayName = 'IBR-TEST - X' } } | Should -Throw '*read only*'
        }
        @(Get-IbrPrereqRequestJournal).Count | Should -Be 0 -Because 'the engine refuses before the transport'
        # Even if the engine lock were lifted, the transport still refuses.
        Set-IbrGraphSessionMode -Mode ReadWrite
        { Invoke-IbrGraphRequest -Method POST -Uri '/groups' -Api v1.0 -Body @{ displayName = 'IBR-TEST - X' } } | Should -Throw '*Request guard*not an expected request of the Read mode*'
        $journal = @(Get-IbrPrereqRequestJournal)
        $journal.Count | Should -Be 1
        $journal[0].method | Should -Be 'POST'
        $journal[0].outcome | Should -Be 'Refused'
        Test-IbrPrereqGuardTripped | Should -BeTrue
    }

    It 'journals the GET requests of a simulation with their query' {
        Initialize-PrereqFakeTenant
        Enable-IbrPrereqReadOnlyGuard -InnerTransport { param($Method, $Uri, $Body) '{"value":[]}' }
        $null = Invoke-IbrGraphRequest -Method GET -Uri '/groups?$filter=startswith(displayName,''IBR-TEST'')' -Api v1.0
        { Invoke-IbrGraphRequest -Method GET -Uri '/users' -Api v1.0 } | Should -Throw '*Request guard*'
        $journal = @(Get-IbrPrereqRequestJournal)
        $journal[0].outcome | Should -Be 'OK'
        $journal[0].query | Should -BeLike "*startswith(displayName,'IBR-TEST')*"
        $journal[1].outcome | Should -Be 'Refused' -Because 'only the collections of the tool are read'
        $fake.Requests.Count | Should -Be 0 -Because 'nothing reached the simulated tenant'
    }

    It 'refuses to create or delete while the session is read only' {
        Initialize-PrereqFakeTenant
        $inventoryPath = Join-Path $TestDrive 'guard\inventory.json'
        $run = New-PrereqRun -InventoryPath $inventoryPath
        Enable-IbrPrereqReadOnlyGuard -InnerTransport { param($Method, $Uri, $Body) '{"value":[]}' }
        { Invoke-IbrPrereqCreate -Definition $script:Definition -Plan $run.Plan -Inventory $run.Inventory -InventoryPath $inventoryPath -Confirm:$false } | Should -Throw '*read only*'
        { Invoke-IbrPrereqRemove -Plan @([pscustomobject]@{ key = 'group-devices'; kind = 'Group'; displayName = 'IBR-TEST - Devices'; id = 'ee000001-0000-4000-8000-000000000001'; action = 'Remove'; reason = '' }) -Inventory $run.Inventory -InventoryPath $inventoryPath -Confirm:$false } | Should -Throw '*read only*'
        Test-Path -LiteralPath $inventoryPath | Should -BeFalse
        @(Get-Writes).Count | Should -Be 0
    }

    It 'lets a real run send only its own requests and stops at the first unexpected one' {
        Initialize-PrereqFakeTenant
        Enable-IbrPrereqRequestGuard -Mode Create -InnerTransport $script:PrereqTransport
        $created = Invoke-IbrGraphRequest -Method POST -Uri '/groups' -Api v1.0 -Body @{ displayName = 'IBR-TEST - X'; description = 'x' }
        $created.id | Should -Not -BeNullOrEmpty
        { Invoke-IbrGraphRequest -Method PATCH -Uri ('/groups/' + $created.id) -Api v1.0 -Body @{ description = 'y' } } | Should -Throw '*Request guard*'
        Test-IbrPrereqGuardTripped | Should -BeTrue
        { Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/assignmentFilters' -Api beta } | Should -Throw '*Request guard*' -Because 'nothing more is sent once the guard tripped'
        { Invoke-IbrGraphRequest -Method DELETE -Uri ('/groups/' + $created.id) -Api v1.0 } | Should -Throw '*Request guard*'
        @(Get-Writes) | Should -Be @('POST /v1.0/groups')
        @(Get-IbrPrereqRequestJournal | Where-Object outcome -eq 'Refused').Count | Should -Be 3
    }

    It 'reads every created object back, records it as verified, and stops at the first object that differs' {
        Initialize-PrereqFakeTenant
        $inventoryPath = Join-Path $TestDrive 'verify\inventory.json'
        $run = New-PrereqRun -InventoryPath $inventoryPath
        $fake = $script:PrereqTransport
        # The simulated tenant changes the second group: it comes back mail enabled.
        $altering = {
            param($Method, $Uri, $Body)
            $response = & $fake $Method $Uri $Body
            if ($Method -eq 'GET' -and $response -match '"mailNickname":\s*"ibr-test-users"') { $response = $response -replace '"mailEnabled":\s*false', '"mailEnabled": true' }
            return $response
        }.GetNewClosure()
        Enable-IbrPrereqRequestGuard -Mode Create -InnerTransport $altering
        $results = @(Invoke-IbrPrereqCreate -Definition $script:Definition -Plan $run.Plan -Inventory $run.Inventory -InventoryPath $inventoryPath -Confirm:$false)
        $results.Count | Should -Be 2
        $results[0].verified | Should -Be 'Verified'
        $results[1].status | Should -Be 'CreatedNotVerified'
        $results[1].message | Should -BeLike '*mailEnabled*'
        @(Get-Writes) | Should -Be @('POST /v1.0/groups', 'POST /v1.0/groups')
        $saved = Read-IbrPrereqInventory -Path $inventoryPath
        @($saved.objects | ForEach-Object verified) | Should -Be @('Verified', 'Different')
        @($saved.objects | ForEach-Object id) | Should -Be @($script:PrereqStore.Group | ForEach-Object id)
    }

    It 'checks the connected tenant against the profile tenant id or domain' {
        $resolver = { param($Domain) if ($Domain -eq 'fabrikam.example') { '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80' } else { throw 'unknown' } }
        Assert-IbrPrereqConnectedTenant -TenantProfile ([pscustomobject]@{ Name = 'test'; TenantId = 'fabrikam.example' }) -ConnectedTenantId $script:TenantId -Resolver $resolver | Should -Be $script:TenantId
        Assert-IbrPrereqConnectedTenant -TenantProfile ([pscustomobject]@{ Name = 'test'; TenantId = $script:TenantId }) -ConnectedTenantId $script:TenantId -Resolver $resolver | Should -Be $script:TenantId
        { Assert-IbrPrereqConnectedTenant -TenantProfile ([pscustomobject]@{ Name = 'test'; TenantId = 'fabrikam.example' }) -ConnectedTenantId '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64' -Resolver $resolver } | Should -Throw '*is not the tenant of profile*'
        { Assert-IbrPrereqConnectedTenant -TenantProfile ([pscustomobject]@{ Name = 'test'; TenantId = '' }) -ConnectedTenantId $script:TenantId -Resolver $resolver } | Should -Throw '*no TenantId*'
    }

    It 'enables the lock in both scripts whenever -WhatIf is used' {
        foreach ($name in 'Create', 'Remove') {
            $text = Get-Content -LiteralPath (Join-Path $script:ToolRoot "SmartM365-IntuneBackupRecovery-TestPrerequisites-$name.ps1") -Raw
            $text | Should -Match '(?s)if \(\$whatIf\) \{\s+Enable-IbrPrereqReadOnlyGuard'
            $text.IndexOf('Assert-IbrPrereqConnectedTenant') | Should -BeLessThan $text.IndexOf('Enable-IbrPrereqReadOnlyGuard')
            $text.IndexOf('Enable-IbrPrereqReadOnlyGuard') | Should -BeLessThan $text.IndexOf('Read-IbrPrereqInventory')
        }
    }
}

Describe 'Removal' {
    BeforeAll {
        Initialize-PrereqFakeTenant -Seed @{ Group = @(@{ id = 'dd000001-0000-4000-8000-000000000001'; displayName = 'IBR-TEST - Manual'; description = 'Not created by the script'; mailNickname = 'manual'; securityEnabled = $true; mailEnabled = $false; groupTypes = @() }) }
        $script:RemoveInventory = Join-Path $TestDrive 'remove\inventory.json'
        $run = New-PrereqRun -InventoryPath $script:RemoveInventory
        $null = Invoke-IbrPrereqCreate -Definition $script:Definition -Plan $run.Plan -Inventory $run.Inventory -InventoryPath $script:RemoveInventory -Confirm:$false
    }

    It 'plans the removal from the inventory only and skips objects changed since their creation' {
        $renamed = $script:PrereqStore.Group | Where-Object mailNickname -eq 'ibr-test-users'
        $renamed.displayName = 'Pilot users'
        $tag = $script:PrereqStore.ScopeTag[0]
        $tag.description = 'Reused for something else'
        $inventory = Read-IbrPrereqInventory -Path $script:RemoveInventory -TenantId $script:TenantId
        $plan = @(New-IbrPrereqRemovalPlan -Inventory $inventory)
        $plan.Count | Should -Be 7
        ($plan | Where-Object key -eq 'group-users').action | Should -Be 'Skip'
        ($plan | Where-Object key -eq 'scopetag-tag').action | Should -Be 'Skip'
        @($plan | Where-Object action -eq 'Remove').Count | Should -Be 5
        $plan[0].kind | Should -Be 'AssignmentFilter' -Because 'filters and scope tags go before groups'
        @($plan | Where-Object displayName -eq 'IBR-TEST - Manual').Count | Should -Be 0
    }

    It 'does not delete anything with -WhatIf' {
        $before = $script:PrereqStore.Requests.Count
        $inventory = Read-IbrPrereqInventory -Path $script:RemoveInventory -TenantId $script:TenantId
        $plan = @(New-IbrPrereqRemovalPlan -Inventory $inventory)
        $null = Invoke-IbrPrereqRemove -Plan $plan -Inventory $inventory -InventoryPath $script:RemoveInventory -WhatIf
        @($script:PrereqStore.Requests | Select-Object -Skip $before | Where-Object { $_ -like 'DELETE *' }).Count | Should -Be 0
    }

    It 'deletes by id only the objects it created and keeps the others' {
        $before = $script:PrereqStore.Requests.Count
        $inventory = Read-IbrPrereqInventory -Path $script:RemoveInventory -TenantId $script:TenantId
        $removable = @($inventory.objects | Where-Object { $_.key -notin @('group-users', 'scopetag-tag') } | ForEach-Object id)
        $plan = @(New-IbrPrereqRemovalPlan -Inventory $inventory)
        $results = @(Invoke-IbrPrereqRemove -Plan $plan -Inventory $inventory -InventoryPath $script:RemoveInventory -Confirm:$false)
        @($results | Where-Object status -eq 'Removed').Count | Should -Be 5
        $deletes = @($script:PrereqStore.Requests | Select-Object -Skip $before | Where-Object { $_ -like 'DELETE *' })
        $deletes.Count | Should -Be 5
        foreach ($delete in $deletes) { ($delete -split '/')[-1] | Should -BeIn $removable }
        @($script:PrereqStore.Group | ForEach-Object displayName) | Should -Be @('IBR-TEST - Manual', 'Pilot users')
        $script:PrereqStore.ScopeTag.Count | Should -Be 1
        $saved = Read-IbrPrereqInventory -Path $script:RemoveInventory
        @($saved.objects | Where-Object status -eq 'Removed').Count | Should -Be 5
        @($saved.objects | Where-Object status -eq 'Created').Count | Should -Be 2
    }

    It 'records an object already deleted by hand as gone' {
        $inventory = Read-IbrPrereqInventory -Path $script:RemoveInventory -TenantId $script:TenantId
        $entry = $inventory.objects | Where-Object key -eq 'group-users'
        [void]$script:PrereqStore.Group.Remove(($script:PrereqStore.Group | Where-Object id -eq $entry.id))
        $plan = @(New-IbrPrereqRemovalPlan -Inventory $inventory -Key 'group-users')
        $plan[0].action | Should -Be 'AlreadyGone' -Because $plan[0].reason
        $results = @(Invoke-IbrPrereqRemove -Plan $plan -Inventory $inventory -InventoryPath $script:RemoveInventory -Confirm:$false)
        $results[0].status | Should -Be 'AlreadyGone'
        ((Read-IbrPrereqInventory -Path $script:RemoveInventory).objects | Where-Object key -eq 'group-users').status | Should -Be 'Removed'
    }
}

Describe 'Scripts' {
    It 'lists the objects and permissions offline with -ListObjects' {
        $output = & (Get-Process -Id $PID).Path -NoProfile -File (Join-Path $script:ToolRoot 'SmartM365-IntuneBackupRecovery-TestPrerequisites-Create.ps1') -ListObjects 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 0
        $output | Should -BeLike '*IBR-TEST - Duplicate*'
        $output | Should -BeLike '*Group.ReadWrite.All*'
    }

    It '<Script> refuses a Production profile and a missing -ConfirmTenant before any connection' -ForEach @(
        @{ Script = 'SmartM365-IntuneBackupRecovery-TestPrerequisites-Create.ps1' }
        @{ Script = 'SmartM365-IntuneBackupRecovery-TestPrerequisites-Remove.ps1' }
    ) {
        $config = Join-Path $TestDrive ('config-{0}.json' -f [guid]::NewGuid())
        $tenants = @{
            prod = @{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; AuthMode = 'Delegated'; Environment = 'Production'; Usage = 'BackupOnly'; RequireEncryption = $true; BackupEncryption = 'Password' }
            test = @{ TenantId = $script:TenantId; AuthMode = 'Delegated'; Environment = 'Test'; Usage = 'BackupAndRestore'; BackupEncryption = 'None' }
        }
        $path = Join-Path $script:ToolRoot $Script
        foreach ($case in @(@{ Arguments = @('-Tenant', 'prod', '-ConfirmTenant', '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'); Expected = '*Environment=Test*' }, @{ Arguments = @('-Tenant', 'test'); Expected = '*-ConfirmTenant*' })) {
            $logs = Join-Path $TestDrive ('logs-{0}' -f [guid]::NewGuid())
            @{ Tenants = $tenants; Paths = @{ LogDirectory = $logs } } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $config -Encoding utf8
            $arguments = $case.Arguments
            & (Get-Process -Id $PID).Path -NoProfile -File $path -ConfigPath $config @arguments 2>&1 | Out-Null
            $LASTEXITCODE | Should -Be 1
            $log = (Get-ChildItem -LiteralPath $logs -Filter '*TestPrerequisites*.log' | Get-Content -Raw) -join ''
            $log | Should -BeLike $case.Expected
            $log | Should -Not -BeLike '*Connected tenant id:*'
        }
    }

    It 'contains no tenant id, domain or password' {
        foreach ($file in Get-ChildItem -LiteralPath $script:ToolRoot -File) {
            $text = Get-Content -LiteralPath $file.FullName -Raw
            $text | Should -Not -Match 'onmicrosoft\.com|[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}'
            $text | Should -Not -Match 'ConvertTo-SecureString|password\s*='
        }
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAub209LDRgsfUC
# 1ka4+dCg2CT23x1cVDBS6GxfxAJYr6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEII6ojxS903a3AwJSI6S21MJTzUyhrsWD33w+3NbyApbOMA0GCSqG
# SIb3DQEBAQUABIIBgF89W419AEpwvpPx2j7f9iA4Gx3Fz0Kpb6g4WHUV6YYeWYnA
# JD4hdqqWHJ0loWG8T3+vRGsZ2GftlQEkREOFG+x7HsixUSwDyS8VqrdhYrQy6snf
# 9aPWt0sBMkIDerKfzE4Jg01qObvTXq1XY5RUqNdDdfNKNlf6N2RHlqmzOEaw3Kme
# 7FOZo2DgZrBZK2NGg6Jho6/pGMNImFb90gRI92VeMV4wghhgiQJLRPs1L1ixwimO
# 40d7ZCyhYYfV3ZbFDTpGcDE6VIEnP3xVE/JnlWEEH/14UT+aw925nQPFggh0t+Ex
# 4fwKn5CUXELBhwdam1HQmpxR8HqJfVTTGHTt4vpJQcCw4VuCj6CL7bLVLLZ96wlO
# L+q/KdjOmR+61hkxu12iQdVZ32co/v8v8GZwKjed2siwL/7v95guXH/oZWRPKp54
# Qm3axvxzTOvvVM+4czdb/fv7yKK7C80iZdAj6uBvTPfypXe0oh1UgGE+LQoaGEiA
# kbpnYT8arTgRtJfYgaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzVaMC8GCSqGSIb3DQEJBDEiBCBvQkSCVnplOiY6aZVneuO6eZDhhDGEHiFMF5ix
# y0molTANBgkqhkiG9w0BAQEFAASCAgAc+vvKSMnRHB8WPt+fVTDmX+wd3FxY506K
# OmuiDkouDe9gXzRxDMp1x4wdatzXvzqH+1VbE+8DegR1j9/ORgGjaLHU8Gmsua+U
# rOoZSN4szGoWIYsHKETzRm+xzTpVM8cSdRUcukppUVsSm+eKu/mX8wEKGOzouAvT
# DIB/Nf6yVPXmmcNPaxT268PRWUMJWfO7W+O3oqjkEZTgt/+7XfXOxDINrCHNm0D7
# 424zcwx+QVHLoAIkcsEOss0UTfqUjg5gAbFuMbwdWvhAkt7RQiB1fl7ikoHSO0W9
# 2n9STpi1P4jyocYt95ZSz7f+59ginlvQA2CM0orM/zDUjpURXxPznKLPEk9HNqlL
# ohti8KISK9YCUL8akb4hhh97MkjxIIEakHlbqQWaLmv+FGFdIoWgxwMMLYJMruYV
# FJnl74PiLf8c4vUUuAMz5vaMjxD5wyFTlp+VtbRe2SZomjv7EmzVG/DjGqnPp8I7
# 6lAX2nh7MTaAKNwWQFurMocI0zXwpSZr0XSx86mMZmhmRptL1DQtYjZ6zmK5EOPr
# uWr6Bqh7dc5JgXrW+YbKy1fOAJulOZfF1BLimRN9034lkEilvNQc8I2xqoRlIu6K
# YBY1jBVojBTmMT6x8qou8bXYxiSsIdEqUbnHkljfaoLbPLuXnXARftjTnxL8dyHt
# rCEpLV2oAg==
# SIG # End signature block
