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
    foreach ($module in @('Core', 'Graph', 'Catalog')) { Import-Module (Join-Path $script:AppRoot "Modules\SmartM365.IntuneBackupRecovery.$module.psm1") -Force -DisableNameChecking }
    Import-Module (Join-Path $script:AppRoot 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Force -DisableNameChecking
    foreach ($module in @('Backup', 'Mapping', 'Restore')) { Import-Module (Join-Path $script:AppRoot "Modules\SmartM365.IntuneBackupRecovery.$module.psm1") -Force -DisableNameChecking }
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
    function New-Plan([string]$Path, [string]$Mode = 'MissingAndUpdate', [string[]]$Include = $script:Keys, [string]$AssignmentMode = 'Merge', $MappingFile = $null) {
        $script:Source = Import-IbrRestoreSource -Path $Path -Catalog $script:Catalog
        $script:Map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory (Get-IbrTargetInventory -Catalog $script:Catalog -Types (Get-Types $script:Keys)) -TargetTenantId $script:TargetTenant -MappingFile $MappingFile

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

    It 'blocks a role whose <Part> group of the target has the same name but other properties, until the mapping file names it' -ForEach @(
        @{ Part = 'member'; Index = 0; SourceId = 'a1000001-6b7c-4d8e-9fa0-1b2c3d4e5f01' }
        @{ Part = 'scope'; Index = 1; SourceId = 'a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02' }
    ) {
        $groups = @($script:Groups | ForEach-Object { $_.Clone() })
        $groups[$Index].mailNickname = 'someone-else'
        Initialize-IbrFakeWritableGraph -Empty -Groups $groups
        $item = Get-Item1 (New-Plan $script:BackupPath -Include 'ScopeTag', 'RoleDefinition') 'RoleDefinition' 'Contoso Site Operator'
        $item.action | Should -Be 'Blocked'
        $item.reasons -join ' ' | Should -BeLike "*$($groups[$Index].displayName)*mapping file*"
        $file = [pscustomobject]@{ entries = @([pscustomobject]@{ kind = 'Group'; sourceId = $SourceId; targetId = $groups[$Index].id }) }
        (Get-Item1 (New-Plan $script:BackupPath -Include 'ScopeTag', 'RoleDefinition' -MappingFile $file) 'RoleDefinition' 'Contoso Site Operator').action | Should -Be 'Create'
    }

    It 'names in the plan the groups of the target that get the rights, with their ids' {
        $notes = (Get-Item1 $script:Plan 'RoleDefinition' 'Contoso Site Operator').notes -join ' '
        $notes | Should -BeLike "*Contoso-Paris-Admins ($script:Admins)*"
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDYo/rbzsjv1RDi
# iHfmqIp+ueiMI5UMkGtsSuboO5sEFqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIFwC1kUkfzjEGaNx9aWUopReN9nnOFPrMDtPiR7Divf0MA0GCSqG
# SIb3DQEBAQUABIIBgA+PwMgLK5q+wqMvDaRMKfvZtPfTjn09jKrSFzr2fnUU02Ea
# W207mKr0en0CEVmWE2EplODYxkbu7X/m1ayg2yawvTSxPybnL+TjD2ROciBjW5oo
# +PH5mnyRwqVb7yA9Sfmcxx1TZ/x5WDe97NMEwpeuu3vxqsX840Vc50pC+ElEDHDN
# GH3oFR+1FxUzzziHc0Py3frGYEmAen6IpTbvj6ZtJDYRchGQiDjFcL/I2PJg0gE1
# EGxPqISpeHFuMpJVyoBD1zu76+pTrzV0XGEe53IczDBysoHXQyNKhgXgdAV1tsqk
# kMN5Wc3rhk7zjOnpTQz/EeuX8a1s2CgxGLsq28gnmW9txwvaUhHV+1hvSfBb0fWf
# AFea3u6u1LIwXhI0+EYhJdmhFuNKmEPeEmbAEaM1rud+z2XmmJC0L9GzznJxxJAS
# LZ32riMj6i+LCfDpkNYUgV7XSFkB/80CA97INeILmf0hhcIsOaM2R+S6xHV46RZk
# qpbv4vDF6CpUWhOFtaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MzRaMC8GCSqGSIb3DQEJBDEiBCCMwM+YHzqla2aD9JassutUzYbBulbYFNG7iYkJ
# EB9+yTANBgkqhkiG9w0BAQEFAASCAgBlqqv/l73OxQF4iiY66oDJaW2X05dAqplM
# 2HUtWDrHWbiClfjzxWqQwUOdtBrxURwDoIwDYayX7fgI4ZS3WRdZA5p7/qTECe3A
# 5EoN3JyO6lU1tgfIvCdcNUnaNOqIR7kRAirliqthJePYoDsq+HcF63YpcSNc/bAo
# Qk4azZHTPdMmCrpAMaSCCop1IKJOs0stYb0KoATI6j4gIyQCEgOnT2Uo672s/kXU
# PnOQgG0OzYdgfM34yl15SAlG5AAjWqGwtcuyqIwV1Bgcr37liNRsvUuzbKBesBlp
# QGhbcuvbId9qysE3zmvFmpRjH7FI8sHkXbTiFoGqqttvFotmqIwejAuIoYe0ZZ/Z
# qhnU6v3vkIemGnxd6O6KBfLTYVC+YD0rLRuHzBMTGsV4cZuqDvJdQdLv9A9zeH6e
# KLPzm1GD6BlbBbC58VssF022E7MaW9HMJ8kqIyEEAACWSUCs7hHbm1/pan/joipJ
# mPQvtmc3gXdPbRRB7ZkEM3bStQALnmmf1SpLAI/Zps3W81xtheda5XlKhI0stbEa
# lHl9yuiVsldCcXusYjM9Cc7s2Y56ImbCQyJY2N1tliPDbCayLk2m/E+pNI+g1pn0
# badC7ibIOw19CpJg9064KM/EsHbyqdbfPhnpHaSIXWfIdiBVIX6WFyFkcR4oGG6x
# 6KgipGVCqg==
# SIG # End signature block
