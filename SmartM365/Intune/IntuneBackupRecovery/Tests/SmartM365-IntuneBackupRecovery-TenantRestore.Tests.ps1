#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the restore of Intune roles, company portal profiles, policy sets, enrollment
    settings and device cleanup rules (types 33, 34, 36, 38, 39, 40). Fake tenant only, no connection.
.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Core', 'Graph', 'Catalog')) { Import-Module (Join-Path $script:AppRoot "SmartM365.IntuneBackupRecovery.$module.psm1") -Force -DisableNameChecking }
    Import-Module (Join-Path $script:AppRoot 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Force -DisableNameChecking
    foreach ($module in @('Backup', 'Mapping', 'Restore')) { Import-Module (Join-Path $script:AppRoot "SmartM365.IntuneBackupRecovery.$module.psm1") -Force -DisableNameChecking }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:Keys = @('ScopeTag', 'AssignmentFilter', 'AppCategory', 'AppWithoutContent', 'RoleDefinition', 'CompanyPortalBranding', 'PolicySet', 'EnrollmentSetting', 'TenantSetting', 'EnrollmentRestriction')
    $script:Admins = 'b1000001-6b7c-4d8e-9fa0-1b2c3d4e5f01'
    $script:Pilot = 'b1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02'
    $script:Groups = @(
        @{ id = $script:Admins; displayName = 'Contoso-Paris-Admins'; mailNickname = 'contoso-paris-admins'; securityEnabled = $true; mailEnabled = $false; groupTypes = @(); membershipRule = $null }
        @{ id = $script:Pilot; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership'); membershipRule = '(device.deviceOSType -eq "Windows")' }
    )

    function Get-Types([string[]]$Key) { @(Select-IbrCatalogType -Catalog $script:Catalog -Key $Key) }
    function New-Backup([scriptblock]$Mutate, [string[]]$Key = $script:Keys) {
        if ($Mutate) { Initialize-IbrFakeWritableGraph -Mutate $Mutate } else { Initialize-IbrFakeWritableGraph }
        $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types (Get-Types $Key) -BackupRoot (Join-Path $TestDrive ('b-' + [guid]::NewGuid().ToString('N'))) -TenantId $script:SourceTenant
        return $backup.Path
    }
    function New-Plan([string]$Path, [string]$Mode = 'MissingAndUpdate', [string[]]$Include = $script:Keys, [string]$AssignmentMode = 'Merge') {
        $script:Source = Import-IbrRestoreSource -Path $Path -Catalog $script:Catalog
        $script:Map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types (Get-Types $script:Keys)) -TargetTenantId $script:TargetTenant
        return (New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $script:Map -Mode $Mode -AssignmentMode $AssignmentMode -IncludeType $Include -TargetEnvironment Test -AllowUnvalidatedTypes)
    }
    function Invoke-Plan($Plan) {
        $script:Preview = @(Get-IbrPlanChangePreview -Plan $Plan -Source $script:Source -Map $script:Map)
        $writes = Get-IbrPlanWritePattern -Plan $Plan -Source $script:Source -Preview $script:Preview
        $before = $script:IbrFakeStore.Writes.Count
        if (@($writes.Allowed).Count -eq 0) { $script:Sent = @(); return }
        Set-IbrGraphDestination -Destination (Get-IbrGraphDestination -Catalog $script:Catalog)
        Set-IbrGraphWritePolicy -AllowedPattern @($writes.Allowed) -CreatePattern $writes.Create -Confirm:$false
        try { return (Invoke-IbrRestorePlan -Plan $Plan -Source $script:Source -Catalog $script:Catalog -Map $script:Map -RunRoot (Join-Path $TestDrive ('r-' + [guid]::NewGuid().ToString('N'))) -Confirm:$false) }
        finally {
            Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false; Set-IbrGraphDestination -Destination $null
            $script:Sent = @($script:IbrFakeStore.Writes | Select-Object -Skip $before)
        }
    }
    function Invoke-Undo($Run) {
        $folder = [string]$Run.RunFolder
        $script:UndoPreview = @(Get-IbrRollbackPreview -RunFolder $folder -Catalog $script:Catalog)
        $before = $script:IbrFakeStore.Writes.Count
        $patterns = @(Get-IbrRollbackWritePattern -Preview $script:UndoPreview)
        Set-IbrGraphDestination -Destination (Get-IbrGraphDestination -Catalog $script:Catalog)
        Set-IbrGraphWritePolicy -AllowedPattern $(if ($patterns.Count) { $patterns } else { @('^$') }) -Confirm:$false
        try { return (Invoke-IbrRestoreRollback -RunFolder $folder -Catalog $script:Catalog -VerifyAttempts 1 -VerifyDelaySeconds 0 -Confirm:$false) }
        finally {
            Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false; Set-IbrGraphDestination -Destination $null
            $script:Sent = @($script:IbrFakeStore.Writes | Select-Object -Skip $before)
        }
    }
    function Get-Item1($Plan, [string]$Key, [string]$Name) { @($Plan.items | Where-Object { $_.typeKey -eq $Key -and $_.displayName -eq $Name })[0] }
    function Get-Shape($Writes) { @($Writes | ForEach-Object { '{0} {1}' -f $_.Method, ($_.Path -replace '/[0-9a-f]{8}-[0-9a-f-]{27}', '/{id}') }) }
    function Set-Target { Initialize-IbrFakeWritableGraph -Empty -Groups $script:Groups }
    $script:BackupPath = New-Backup
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Restore of Intune roles' {
    BeforeEach {
        Set-Target
        $script:Plan = New-Plan $script:BackupPath -Include 'ScopeTag', 'RoleDefinition'
        $script:Run = Invoke-Plan $script:Plan
        $script:RoleWrites = @($script:Sent | Where-Object Path -Match 'role(Definitions|Assignments)')
        $script:Role = @(Get-IbrFakeStoredItem '/deviceManagement/roleDefinitions')[0]
    }

    It 'creates a custom role, then its assignment with the groups and the scope tag of the target' {
        Get-Shape $script:RoleWrites | Should -Be @('POST /deviceManagement/roleDefinitions', 'POST /deviceManagement/roleAssignments')
        $assignment = $script:RoleWrites[1].Body
        $assignment['members'] | Should -Be @($script:Admins)
        $assignment['resourceScopes'] | Should -Be @($script:Pilot)
        $assignment['scopeMembers'] | Should -Be @($script:Pilot)
        $assignment['roleScopeTagIds'] | Should -Be @([string]@(Get-IbrFakeStoredItem '/deviceManagement/roleScopeTags')[-1]['id'])
        $assignment.Contains('id') | Should -BeFalse
        @($script:Run.Report.items | Where-Object typeKey -EQ 'RoleDefinition' | Where-Object action -EQ 'Create').validation.status | Should -Be 'Verified'
    }

    It 'sends no property Intune derives from another one' {
        $script:RoleWrites[0].Body.Contains('permissions') | Should -BeFalse
        $script:RoleWrites[0].Body.Contains('roleAssignments') | Should -BeFalse
        $script:RoleWrites[0].Body.Contains('isBuiltIn') | Should -BeFalse
        $script:RoleWrites[0].Body['rolePermissions'][0]['resourceActions'][0]['allowedResourceActions'].Count | Should -Be 2
    }

    It 'announces both writes and says that the role gives administrator rights' {
        $preview = @($script:Preview | Where-Object { $_.typeKey -eq 'RoleDefinition' })[0]
        @($preview.writes) | Should -Be @('POST /beta/deviceManagement/roleDefinitions', 'POST /beta/deviceManagement/roleAssignments')
        ((Get-Item1 $script:Plan 'RoleDefinition' 'Contoso Site Operator').notes -join ' ') | Should -BeLike '*administrator rights*1 role assignment*'
    }

    It 'never writes a built-in role and says when its assignments are left out' {
        (Get-Item1 $script:Plan 'RoleDefinition' 'Contoso Built-in Reader').action | Should -Be 'Skip'
        $path = New-Backup -Key 'ScopeTag', 'RoleDefinition' -Mutate {
            param($store)
            $roles = 'beta /deviceManagement/roleDefinitions'
            $list = Get-IbrFakeChildList -ItemKey "$roles/c1000002-1a2b-4c3d-8e4f-5a6b7c8d9e02" -Suffix 'roleAssignments'
            Set-IbrFakeChildList -ItemKey "$roles/c1000001-1a2b-4c3d-8e4f-5a6b7c8d9e01" -Suffix 'roleAssignments' -Values @($list)
        }
        Set-Target
        $item = Get-Item1 (New-Plan $path -Include 'ScopeTag', 'RoleDefinition') 'RoleDefinition' 'Contoso Built-in Reader'
        $item.action | Should -Be 'Skip'
        $item.reasons -join ' ' | Should -BeLike '*1 role assignment*by hand*'
    }

    It 'writes nothing when the same restore runs again' {
        $null = Invoke-Plan (New-Plan $script:BackupPath -Include 'ScopeTag', 'RoleDefinition')
        $script:Sent.Count | Should -Be 0
    }

    It 'updates the permissions of an existing role and never its assignments' {
        $script:Role['rolePermissions'][0]['resourceActions'][0]['allowedResourceActions'] = @('Microsoft.Intune_Organization_Read')
        $list = Get-IbrFakeChildList -ItemKey ('beta /deviceManagement/roleDefinitions/' + $script:Role['id']) -Suffix 'roleAssignments'
        $list.Clear()
        $run = Invoke-Plan (New-Plan $script:BackupPath -Include 'ScopeTag', 'RoleDefinition')
        Get-Shape $script:Sent | Should -Be @('PATCH /deviceManagement/roleDefinitions/{id}')
        $item = @($run.Report.items | Where-Object action -EQ 'Update' | Where-Object typeKey -EQ 'RoleDefinition')[0]
        $item.limitations -join ' ' | Should -BeLike '*roleAssignments*never*'
        $item.validation.status | Should -Be 'Partial'
        $null = Invoke-Undo $run
        Get-Shape $script:Sent | Should -Be @('PATCH /deviceManagement/roleDefinitions/{id}')
        @($script:Role['rolePermissions'][0]['resourceActions'][0]['allowedResourceActions']).Count | Should -Be 1
    }

    It 'blocks a role whose member group is not in the target: nothing is written for it' {
        Initialize-IbrFakeWritableGraph -Empty -Groups @($script:Groups[1])
        $plan = New-Plan $script:BackupPath -Include 'ScopeTag', 'RoleDefinition'
        (Get-Item1 $plan 'RoleDefinition' 'Contoso Site Operator').action | Should -Be 'Blocked'
        $null = Invoke-Plan $plan
        @($script:Sent | Where-Object Path -Match 'role(Definitions|Assignments)').Count | Should -Be 0
    }

    It 'rolls back a creation: the assignment first, then the role' {
        $result = Invoke-Undo $script:Run
        $result.Status | Should -Be 'Completed'
        (Get-Shape $script:Sent)[0..1] | Should -Be @('DELETE /deviceManagement/roleAssignments/{id}', 'DELETE /deviceManagement/roleDefinitions/{id}')
        @(Get-IbrFakeStoredItem '/deviceManagement/roleDefinitions').Count | Should -Be 0
        @(Get-IbrFakeStoredItem '/deviceManagement/roleAssignments').Count | Should -Be 0
    }

    It 'keeps the role when it holds an assignment that the run did not make' {
        $null = Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/roleAssignments' -Api beta -Step 'other administrator' -Body ([pscustomobject]@{ displayName = 'Added later'; members = @($script:Admins); 'roleDefinition@odata.bind' = "https://graph.microsoft.com/beta/deviceManagement/roleDefinitions('$($script:Role['id'])')" })
        $result = Invoke-Undo $script:Run
        $result.Status | Should -Be 'CompletedWithErrors'
        @($script:Sent | Where-Object Path -Match 'role(Definitions|Assignments)').Count | Should -Be 0
        @(Get-IbrFakeStoredItem '/deviceManagement/roleAssignments').Count | Should -Be 2
    }

    It 'records the role when its assignment is refused, so that the rollback deletes it' {
        Set-Target
        $script:IbrFakeStore.ErrorPatterns['^POST beta /deviceManagement/roleAssignments$'] = 400
        $run = Invoke-Plan (New-Plan $script:BackupPath -Include 'ScopeTag', 'RoleDefinition')
        @($run.Report.items | Where-Object { $_.typeKey -eq 'RoleDefinition' -and $_.action -eq 'Create' })[0].status | Should -Be 'Failed'
        @(Get-IbrFakeStoredItem '/deviceManagement/roleDefinitions').Count | Should -Be 1
        $null = Invoke-Undo $run
        @(Get-IbrFakeStoredItem '/deviceManagement/roleDefinitions').Count | Should -Be 0
    }
}

Describe 'Restore of policy sets' {
    BeforeEach {
        Set-Target
        $script:Plan = New-Plan $script:BackupPath -Include 'ScopeTag', 'AssignmentFilter', 'AppCategory', 'AppWithoutContent', 'PolicySet'
        $script:Run = Invoke-Plan $script:Plan
        $script:SetWrites = @($script:Sent | Where-Object Path -Match 'policySets')
        $script:Set = @(Get-IbrFakeStoredItem '/deviceAppManagement/policySets')[0]
    }

    It 'saves the object each item points to as a reference' {
        $file = @(Get-ChildItem (Join-Path $script:BackupPath 'PolicySet') -Filter *.json | Where-Object Name -NotLike '*.assignments.json')[0]
        $references = @((Read-IbrJsonFile -Path $file.FullName).ibr.references | Where-Object path -EQ 'items[0].payloadId')
        $references.kind | Should -Be 'App'
    }

    It 'creates the policy set with the ids of the target, then assigns it with the update action' {
        Get-Shape $script:SetWrites | Should -Be @('POST /deviceAppManagement/policySets', 'POST /deviceAppManagement/policySets/{id}/update')
        $item = $script:SetWrites[0].Body['items'][0]
        $item['payloadId'] | Should -BeIn @(Get-IbrFakeStoredItem '/deviceAppManagement/mobileApps' | ForEach-Object { $_['id'] })
        foreach ($name in 'id', 'itemType', 'status', 'errorCode', 'displayName', 'createdDateTime') { $item.Contains($name) | Should -BeFalse -Because $name }
        $item['intent'] | Should -Be 'required'
        @($script:SetWrites[1].Body.Keys) | Should -Be @('assignments')
        $script:SetWrites[1].Body['assignments'][0]['target']['groupId'] | Should -Be $script:Pilot
        @($script:Run.Report.items | Where-Object typeKey -EQ 'PolicySet')[0].validation.status | Should -Be 'Verified'
    }

    It 'writes nothing when the same restore runs again' {
        $null = Invoke-Plan (New-Plan $script:BackupPath -Include 'ScopeTag', 'AssignmentFilter', 'AppCategory', 'AppWithoutContent', 'PolicySet')
        $script:Sent.Count | Should -Be 0
    }

    It 'puts back changed, missing and added items, and the rollback returns to the previous ones' {
        $script:Set['items'][0]['intent'] = 'available'
        $extra = Copy-IbrFakeValue $script:Set['items'][0]; $extra['id'] = [guid]::NewGuid().ToString(); $extra['payloadId'] = [guid]::NewGuid().ToString()
        $script:Set['items'] = @($script:Set['items'][0], $extra)
        $run = Invoke-Plan (New-Plan $script:BackupPath -Include 'ScopeTag', 'AssignmentFilter', 'AppCategory', 'AppWithoutContent', 'PolicySet')
        Get-Shape $script:Sent | Should -Be @('PATCH /deviceAppManagement/policySets/{id}', 'POST /deviceAppManagement/policySets/{id}/update')
        $script:Sent[0].Body.Contains('items') | Should -BeFalse
        $script:Sent[1].Body['deletedPolicySetItems'] | Should -Be @($extra['id'])
        @($script:Set['items']).Count | Should -Be 1
        $script:Set['items'][0]['intent'] | Should -Be 'required'
        @($run.Report.items | Where-Object typeKey -EQ 'PolicySet')[0].validation.status | Should -Be 'Verified'
        (Invoke-Undo $run).Status | Should -Be 'Completed'
        @($script:Set['items']).Count | Should -Be 2
        @($script:Set['items'] | ForEach-Object { $_['intent'] } | Select-Object -Unique) | Should -Be @('available')
    }

    It 'deletes the policy set it created' {
        (Invoke-Undo $script:Run).Status | Should -Be 'Completed'
        @(Get-IbrFakeStoredItem '/deviceAppManagement/policySets').Count | Should -Be 0
    }

    It 'blocks a policy set when an object it points to is not in the target' {
        Set-Target
        $plan = New-Plan $script:BackupPath -Include 'ScopeTag', 'PolicySet'
        (Get-Item1 $plan 'PolicySet' 'Contoso Policy set').action | Should -Be 'Blocked'
    }

    It 'blocks a policy set that holds an item the tool does not know' {
        $path = New-Backup -Mutate { param($store) $store.Collections['beta /deviceAppManagement/policySets']['c5000001-1a2b-4c3d-8e4f-5a6b7c8d9e01']['items'][0]['@odata.type'] = '#microsoft.graph.newKindPolicySetItem' }
        Set-Target
        $item = Get-Item1 (New-Plan $path -Include 'ScopeTag', 'AssignmentFilter', 'AppCategory', 'AppWithoutContent', 'PolicySet') 'PolicySet' 'Contoso Policy set'
        $item.action | Should -Be 'Blocked'
        $item.reasons -join ' ' | Should -BeLike '*newKindPolicySetItem*'
    }
}

Describe 'Restore of company portal profiles' {
    It 'sends again, after the creation, the values that Intune replaced' {
        $path = New-Backup -Key 'ScopeTag', 'CompanyPortalBranding' -Mutate {
            param($store)
            $portal = $store.Collections['beta /deviceManagement/intuneBrandingProfiles']['c3000001-1a2b-4c3d-8e4f-5a6b7c8d9e01']
            $portal['isFactoryResetDisabled'] = $true; $portal['isRemoveDeviceDisabled'] = $true; $portal['showConfigurationManagerApps'] = $true
            $portal['companyPortalBlockedActions'] = @([ordered]@{ platform = 'iOS'; ownerType = 'personal'; action = 'reset' })
        }
        Set-Target
        $run = Invoke-Plan (New-Plan $path -Include 'ScopeTag', 'CompanyPortalBranding')
        $writes = @($script:Sent | Where-Object Path -Match 'intuneBrandingProfiles')
        Get-Shape $writes | Should -Be @('POST /deviceManagement/intuneBrandingProfiles', 'PATCH /deviceManagement/intuneBrandingProfiles/{id}', 'POST /deviceManagement/intuneBrandingProfiles/{id}/assign')
        @($writes[1].Body.Keys | Sort-Object) | Should -Be @('companyPortalBlockedActions', 'isFactoryResetDisabled', 'isRemoveDeviceDisabled', 'showConfigurationManagerApps')
        # A target without filter is sent without filter values.
        $assignment = $writes[2].Body['assignments'][0]
        @($assignment.Keys) | Should -Be @('target')
        @($assignment['target'].Keys | Sort-Object) | Should -Be @('@odata.type', 'groupId')
        # A list of one value stays a list: Intune refuses a single object (HTTP 400, test tenant, 2026-12-26).
        ($writes[1].Body['companyPortalBlockedActions'] -is [array]) | Should -BeTrue
        @($run.Report.items | Where-Object { $_.typeKey -eq 'CompanyPortalBranding' -and $_.action -eq 'Create' })[0].validation.status | Should -Be 'Verified'
        $before = $script:IbrFakeStore.Writes.Count
        $null = Invoke-Plan (New-Plan $path -Include 'ScopeTag', 'CompanyPortalBranding')
        $script:IbrFakeStore.Writes.Count | Should -Be $before
    }

    It 'says that Intune keeps its own blocked actions when the backup has none' {
        Set-Target
        $plan = New-Plan $script:BackupPath -Include 'ScopeTag', 'CompanyPortalBranding'
        (Get-Item1 $plan 'CompanyPortalBranding' 'Contoso Portal').limitations -join ' ' | Should -BeLike '*blocked actions*'
        $run = Invoke-Plan $plan
        $item = @($run.Report.items | Where-Object { $_.typeKey -eq 'CompanyPortalBranding' -and $_.action -eq 'Create' })[0]
        $item.validation.status | Should -Be 'Partial'
        @($item.validation.undocumented).Count | Should -Be 0
        (Get-Item1 $plan 'CompanyPortalBranding' 'Default Branding profile.').action | Should -Be 'Skip'
    }
}

Describe 'Restore of enrollment restrictions by platform' {
    BeforeAll {
        $script:PlatformBackup = New-Backup -Key 'ScopeTag', 'EnrollmentRestriction' -Mutate {
            param($store)
            $list = $store.Collections['beta /deviceManagement/deviceEnrollmentConfigurations']
            foreach ($platform in @(@('1', 'android'), @('2', 'ios'))) {
                $id = 'e700000{0}-1a2b-4c3d-8e4f-5a6b7c8d9e01_SinglePlatformRestriction' -f $platform[0]
                $list[$id] = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceEnrollmentPlatformRestrictionConfiguration'; id = $id; displayName = 'Contoso platform'; description = ''; priority = 1; platformType = $platform[1]; platformRestriction = [ordered]@{ platformBlocked = $false; personalDeviceEnrollmentBlocked = $true; osMinimumVersion = '11.0' }; roleScopeTagIds = @('0'); version = 1 }
            }
        }
    }

    It 'never sends the platform in an update: Intune refuses it (HTTP 400, test tenant, 2026-12-26)' {
        Set-Target
        $null = Invoke-Plan (New-Plan $script:PlatformBackup -Include 'EnrollmentRestriction')
        $created = @(Get-IbrFakeStoredItem '/deviceManagement/deviceEnrollmentConfigurations' | Where-Object { $_['displayName'] -eq 'Contoso platform' })
        @($created | ForEach-Object { $_['platformType'] } | Sort-Object) | Should -Be @('android', 'ios')
        foreach ($item in $created) { $item['platformRestriction']['osMinimumVersion'] = '9.0' }
        $run = Invoke-Plan (New-Plan $script:PlatformBackup -Include 'EnrollmentRestriction')
        Get-Shape $script:Sent | ForEach-Object { $_ -replace '_\w+$', '' } | Select-Object -Unique | Should -Be @('PATCH /deviceManagement/deviceEnrollmentConfigurations/{id}')
        foreach ($write in $script:Sent) { $write.Body.Contains('platformType') | Should -BeFalse }
        @($run.Report.items | Where-Object action -EQ 'Update' | ForEach-Object { $_.validation.status } | Select-Object -Unique) | Should -Be @('Verified')
        (Invoke-Undo $run).Status | Should -Be 'Completed'
        foreach ($write in $script:Sent) { $write.Body.Contains('platformType') | Should -BeFalse }
        @($created | ForEach-Object { $_['platformRestriction']['osMinimumVersion'] } | Select-Object -Unique) | Should -Be @('9.0')
    }

    It 'never writes a restriction over one of the same name for another platform' {
        Set-Target
        $null = Invoke-Plan (New-Plan $script:PlatformBackup -Include 'EnrollmentRestriction')
        $list = $script:IbrFakeStore.Collections['beta /deviceManagement/deviceEnrollmentConfigurations']
        $ios = @($list.Values | Where-Object { $_['platformType'] -eq 'ios' })[0]
        foreach ($id in @($list.Keys | Where-Object { $list[$_]['platformType'] -eq 'android' })) { $list.Remove($id) }
        $ios['platformRestriction']['osMinimumVersion'] = '9.0'
        $plan = New-Plan $script:PlatformBackup -Mode 'MissingOnly' -Include 'EnrollmentRestriction'
        @($plan.items | Where-Object displayName -EQ 'Contoso platform' | ForEach-Object action | Sort-Object) | Should -Be @('Create', 'Skip')
        $null = Invoke-Plan $plan
        $ios['platformRestriction']['osMinimumVersion'] | Should -Be '9.0'
        @(Get-Shape $script:Sent | Where-Object { $_ -match '^(PATCH|DELETE|PUT)' }).Count | Should -Be 0
    }
}

Describe 'Restore of enrollment settings and tenant settings' {
    BeforeAll {
        $script:SettingBackup = New-Backup -Key 'ScopeTag', 'EnrollmentSetting', 'TenantSetting' -Mutate {
            param($store)
            $list = $store.Collections['beta /deviceManagement/deviceEnrollmentConfigurations']
            $list['e6000001-1a2b-4c3d-8e4f-5a6b7c8d9e01_WindowsHelloForBusiness'] = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceEnrollmentWindowsHelloForBusinessConfiguration'; id = 'e6000001-1a2b-4c3d-8e4f-5a6b7c8d9e01_WindowsHelloForBusiness'; displayName = 'Contoso Hello'; description = ''; priority = 1; pinMinimumLength = 8; state = 'enabled'; roleScopeTagIds = @('0'); version = 1 }
            $list['e6000003-1a2b-4c3d-8e4f-5a6b7c8d9e03_ComanagementAuthority'] = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceComanagementAuthorityConfiguration'; id = 'e6000003-1a2b-4c3d-8e4f-5a6b7c8d9e03_ComanagementAuthority'; displayName = 'Contoso co-management'; description = ''; priority = 1; managedDeviceAuthority = 0; installConfigurationManagerAgent = $true; configurationManagerAgentCommandLineArgument = 'SMSSITECODE=CTS'; roleScopeTagIds = @('0'); version = 1 }
            $list['e6000002-1a2b-4c3d-8e4f-5a6b7c8d9e02_EnrollmentNotificationsConfiguration'] = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceEnrollmentNotificationConfiguration'; id = 'e6000002-1a2b-4c3d-8e4f-5a6b7c8d9e02_EnrollmentNotificationsConfiguration'; displayName = 'Contoso notification'; priority = 1; notificationTemplates = @('email_1'); roleScopeTagIds = @('0'); version = 1 }
        }
    }
    BeforeEach {
        Set-Target
        $script:Plan = New-Plan $script:SettingBackup -Include 'ScopeTag', 'EnrollmentSetting', 'TenantSetting'
        $script:Run = Invoke-Plan $script:Plan
    }

    It 'creates the settings made for groups and the cleanup rules, nothing else' {
        Get-Shape @($script:Sent | Where-Object Path -NotMatch 'roleScopeTags') | Sort-Object | Should -Be @('POST /deviceManagement/deviceEnrollmentConfigurations', 'POST /deviceManagement/managedDeviceCleanupRules')
        @($script:Run.Report.items | Where-Object action -EQ 'Create' | ForEach-Object { $_.validation.status } | Select-Object -Unique) | Should -Be @('Verified')
    }

    It 'never writes a setting that applies to the whole tenant, in any mode' {
        foreach ($mode in @('MissingOnly', 'MissingAndUpdate', 'AssignmentsOnly', 'Copy')) {
            $plan = New-Plan $script:SettingBackup -Mode $mode -AssignmentMode Replace -Include 'EnrollmentSetting', 'TenantSetting'
            (Get-Item1 $plan 'EnrollmentSetting' 'All users and all devices').action | Should -Be 'Skip' -Because $mode
            (Get-Item1 $plan 'TenantSetting' 'Intune tenant settings').action | Should -Be 'Skip' -Because $mode
        }
        (Get-IbrGraphDestination -Catalog $script:Catalog).Write | Should -Not -Contain '/beta/deviceManagement/settings'
        (Get-IbrGraphDestination -Catalog $script:Catalog).Write | Should -Contain '/beta/deviceManagement/managedDeviceCleanupRules'
    }

    It 'blocks an enrollment notification, whose message templates are other objects' {
        $item = Get-Item1 $script:Plan 'EnrollmentSetting' 'Contoso notification'
        $item.action | Should -Be 'Blocked'
        $item.reasons -join ' ' | Should -BeLike '*notification*'
    }

    It 'blocks a second Windows Hello setting: Intune has one for the whole tenant and refuses another (HTTP 403, test tenant, 2026-12-26)' {
        $item = Get-Item1 $script:Plan 'EnrollmentSetting' 'Contoso Hello'
        $item.action | Should -Be 'Blocked'
        $item.reasons -join ' ' | Should -BeLike '*Windows Hello*whole tenant*'
    }

    It 'reads the scope tags of a co-management setting in the list: Intune leaves them out of the setting read alone (test tenant, 2026-12-26)' {
        $item = @($script:Run.Report.items | Where-Object displayName -EQ 'Contoso co-management')[0]
        $item.validation.status | Should -Be 'Verified'
        $null = Invoke-Plan (New-Plan $script:SettingBackup -Include 'EnrollmentSetting')
        $script:Sent.Count | Should -Be 0
        $stored = @(Get-IbrFakeStoredItem '/deviceManagement/deviceEnrollmentConfigurations' | Where-Object { $_['displayName'] -eq 'Contoso co-management' })[0]
        $stored['roleScopeTagIds'] = @('7')
        $update = Invoke-Plan (New-Plan $script:SettingBackup -Include 'EnrollmentSetting')
        Get-Shape $script:Sent | ForEach-Object { $_ -replace '_\w+$', '' } | Should -Be @('PATCH /deviceManagement/deviceEnrollmentConfigurations/{id}')
        @($stored['roleScopeTagIds']) | Should -Be @('0')
        (Invoke-Undo $update).Status | Should -Be 'Completed'
        @($stored['roleScopeTagIds']) | Should -Be @('7')
    }

    It 'says before a creation that Intune gives a co-management setting the default scope tag only (test tenant, 2026-12-26)' {
        (Get-Item1 $script:Plan 'EnrollmentSetting' 'Contoso co-management').limitations -join ' ' | Should -Not -BeLike '*scope tag*'
        $backup = New-Backup -Key 'ScopeTag', 'EnrollmentSetting' -Mutate {
            param($store)
            $tag = @($store.Collections['beta /deviceManagement/roleScopeTags'].Keys | Where-Object { $_ -ne '0' })[0]
            $store.Collections['beta /deviceManagement/deviceEnrollmentConfigurations']['e6000004-1a2b-4c3d-8e4f-5a6b7c8d9e04_ComanagementAuthority'] = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceComanagementAuthorityConfiguration'; id = 'e6000004-1a2b-4c3d-8e4f-5a6b7c8d9e04_ComanagementAuthority'; displayName = 'Contoso tagged'; description = ''; priority = 1; managedDeviceAuthority = 0; installConfigurationManagerAgent = $true; configurationManagerAgentCommandLineArgument = ''; roleScopeTagIds = @('0', $tag); version = 1 }
        }
        Set-Target
        $item = Get-Item1 (New-Plan $backup -Include 'ScopeTag', 'EnrollmentSetting') 'EnrollmentSetting' 'Contoso tagged'
        $item.action | Should -Be 'Create'
        $item.limitations -join ' ' | Should -BeLike '*Default scope tag only*'
    }

    It 'updates a cleanup rule, puts it back and deletes the one it created' {
        $rule = @(Get-IbrFakeStoredItem '/deviceManagement/managedDeviceCleanupRules')[0]
        $first = $script:Run
        $rule['deviceInactivityBeforeRetirementInDays'] = 200
        $update = Invoke-Plan (New-Plan $script:SettingBackup -Include 'TenantSetting')
        Get-Shape $script:Sent | Should -Be @('PATCH /deviceManagement/managedDeviceCleanupRules/{id}')
        $rule['deviceInactivityBeforeRetirementInDays'] | Should -Be 90
        (Invoke-Undo $update).Status | Should -Be 'Completed'
        $rule['deviceInactivityBeforeRetirementInDays'] | Should -Be 200
        (Invoke-Undo $first).Status | Should -Be 'Completed'
        @(Get-IbrFakeStoredItem '/deviceManagement/managedDeviceCleanupRules').Count | Should -Be 0
    }
}
