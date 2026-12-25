#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the types 33 to 40: Intune roles, company portal, terms, policy sets, device
    categories, enrollment settings and tenant settings. Fake tenant only, no connection.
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
    $script:ReadOnlyTypes = @('RoleDefinition', 'PolicySet', 'EnrollmentSetting', 'TenantSetting')
    $script:RestoredTypes = @('CompanyPortalBranding', 'TermsAndConditions', 'DeviceCategory', 'EnrollmentRestriction')
    $script:Keys = $script:ReadOnlyTypes + $script:RestoredTypes
    $script:Groups = @(
        @{ id = 'b1000001-6b7c-4d8e-9fa0-1b2c3d4e5f01'; displayName = 'Contoso-Paris-Admins'; mailNickname = 'contoso-paris-admins'; securityEnabled = $true; mailEnabled = $false; groupTypes = @(); membershipRule = $null }
        @{ id = 'b1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02'; displayName = 'Contoso-Devices-Pilot'; mailNickname = 'contoso-devices-pilot'; securityEnabled = $true; mailEnabled = $false; groupTypes = @('DynamicMembership'); membershipRule = '(device.deviceOSType -eq "Windows")' }
    )

    function Get-Types([string[]]$Key) { @(Select-IbrCatalogType -Catalog $script:Catalog -Key $Key) }
    function Get-Saved([string]$Key, [string]$Name) {
        foreach ($file in @(Get-ChildItem -LiteralPath (Join-Path $script:Backup.Path $Key) -Filter '*.json' | Where-Object Name -notlike '*.assignments.json')) {
            $envelope = Read-IbrJsonFile -Path $file.FullName
            if ([string]$envelope.ibr.displayName -eq $Name) { return $envelope }
        }
        throw "$Key '$Name' is not in the backup."
    }
    function New-Plan([string]$Mode = 'MissingAndUpdate', [string]$AssignmentMode = 'Merge') {
        $script:Source = Import-IbrRestoreSource -Path $script:Backup.Path -Catalog $script:Catalog
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types (Get-Types ($script:Keys + 'ScopeTag'))
        $script:Map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant
        return (New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $script:Map -Mode $Mode -AssignmentMode $AssignmentMode -IncludeType $script:Keys -TargetEnvironment Test -AllowUnvalidatedTypes)
    }
    function Invoke-Plan($Plan) {
        $script:Preview = @(Get-IbrPlanChangePreview -Plan $Plan -Source $script:Source -Map $script:Map)
        $writes = Get-IbrPlanWritePattern -Plan $Plan -Source $script:Source -Preview $script:Preview
        Set-IbrGraphWritePolicy -AllowedPattern @($writes.Allowed) -CreatePattern $writes.Create -Confirm:$false
        try { return (Invoke-IbrRestorePlan -Plan $Plan -Source $script:Source -Catalog $script:Catalog -Map $script:Map -RunRoot (Join-Path $TestDrive ('runs-' + [guid]::NewGuid().ToString('N'))) -Confirm:$false) }
        finally { Set-IbrGraphWritePolicy -AllowedPattern $null -Confirm:$false }
    }

    Initialize-IbrFakeGraph
    $script:Backup = Invoke-IbrBackup -Catalog $script:Catalog -Types (Get-Types ($script:Keys + 'ScopeTag')) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId $script:SourceTenant
    $script:BackupRequests = @($script:IbrFakeRequests)
}

AfterAll { Clear-IbrFakeGraph }

Describe 'Backup of the types 33 to 40' {
    It 'reads the assignments of a policy set with $expand: Graph has no route for the assignments alone' {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $script:Backup.Path 'PolicySet') -Filter '*.assignments.json')
        $files.Count | Should -Be 1
        @((Read-IbrJsonFile -Path $files[0].FullName).assignments).Count | Should -Be 1
        @($script:BackupRequests | Where-Object { $_ -match 'policySets/[^/?]+/assignments' }).Count | Should -Be 0
    }

    It 'is complete, read only and leaves no unknown object of these lists' {
        $script:Backup.Status | Should -Be 'Complete'
        @($script:Backup.Manifest.unclassified).Count | Should -Be 0
        @($script:BackupRequests | Where-Object { $_ -notlike 'GET *' }).Count | Should -Be 0
        (Test-IbrBackupIntegrity -Path $script:Backup.Path).Valid | Should -BeTrue
    }

    It 'saves a role with its permissions and the members of each assignment, which the list of the role does not give' {
        $role = Get-Saved 'RoleDefinition' 'Contoso Site Operator'
        @($role.object.rolePermissions[0].resourceActions[0].allowedResourceActions).Count | Should -Be 2
        @($role.object.roleAssignments).Count | Should -Be 1
        $assignment = @($role.object.roleAssignments)[0]
        $assignment.displayName | Should -Be 'Contoso Paris operators'
        @($assignment.members) | Should -Be @('a1000001-6b7c-4d8e-9fa0-1b2c3d4e5f01')
        @($assignment.resourceScopes) | Should -Be @('a1000002-6b7c-4d8e-9fa0-1b2c3d4e5f02')
        @($assignment.roleScopeTagIds) | Should -Be @('1')
        @($role.ibr.references | Where-Object kind -eq 'Group' | ForEach-Object id | Sort-Object -Unique).Count | Should -Be 2
        @($role.ibr.references | Where-Object kind -eq 'ScopeTag').Count | Should -Be 2
        @((Get-Saved 'RoleDefinition' 'Contoso Built-in Reader').ibr.flags) | Should -Contain 'BuiltIn'
    }

    It 'saves the names of the groups of the role assignments' {
        $references = Read-IbrJsonFile -Path (Join-Path $script:Backup.Path 'references.json')
        ($references | ConvertTo-Json -Depth 20) | Should -BeLike '*Contoso-Paris-Admins*'
    }

    It 'fails the object, never saves it as whole, when a role assignment cannot be read' {
        Initialize-IbrFakeGraph -Mutate { param($tenant) $tenant.errors['GET beta /deviceManagement/roleAssignments/c2000001-1a2b-4c3d-8e4f-5a6b7c8d9e01'] = @{ status = 403; message = 'Forbidden' } }
        $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types (Get-Types 'RoleDefinition') -BackupRoot (Join-Path $TestDrive 'refused') -TenantId $script:SourceTenant
        $backup.Status | Should -Be 'Incomplete'
        $result = @($backup.Manifest.types | Where-Object key -eq 'RoleDefinition')[0]
        $result.count, $result.failed | Should -Be @(1, 1)
    }

    It 'names a portal profile by its profile name and reads its images by id' {
        $portal = Get-Saved 'CompanyPortalBranding' 'Contoso Portal'
        $portal.object.displayName | Should -Be 'Contoso'
        $portal.object.lightBackgroundLogo.value | Should -Be 'iVBORw0KGgo='
        $portal.ibr.assignmentsFile | Should -Not -BeNullOrEmpty
        @((Get-Saved 'CompanyPortalBranding' 'Default Branding profile.').ibr.flags) | Should -Contain 'BuiltIn'
    }

    It 'saves a policy set with its items' {
        @((Get-Saved 'PolicySet' 'Contoso Policy set').object.items).payloadId | Should -Be 'a0000001-c8d9-4e0f-b1a2-b3c4d5e6f701'
    }

    It 'separates the restrictions from the other enrollment settings and marks the default ones' {
        (Get-Saved 'EnrollmentRestriction' 'Contoso Block personal Android').object.platformRestriction.personalDeviceEnrollmentBlocked | Should -BeTrue
        @((Get-Saved 'EnrollmentRestriction' 'All users and all devices').ibr.flags) | Should -Contain 'BuiltIn'
        (Get-Saved 'EnrollmentSetting' 'All users and all devices').object.pinMinimumLength | Should -Be 6
    }

    It 'saves the settings of the tenant, which are one object and not a list' {
        $settings = Get-Saved 'TenantSetting' 'Intune tenant settings'
        $settings.object.deviceComplianceCheckinThresholdDays | Should -Be 30
        $settings.ibr.sourceId | Should -Be 'deviceManagementSettings'
        $settings.object.PSObject.Properties['@odata.context'] | Should -BeNullOrEmpty
        (Get-Saved 'TenantSetting' 'Contoso cleanup').object.deviceInactivityBeforeRetirementInDays | Should -Be 90
    }

    It 'fails the settings of the tenant when Graph answers a list' {
        Initialize-IbrFakeGraph -Mutate { param($tenant) $tenant.routes['GET beta /deviceManagement/settings'] = @{ value = @() } }
        $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types (Get-Types 'TenantSetting') -BackupRoot (Join-Path $TestDrive 'list') -TenantId $script:SourceTenant
        $backup.Status | Should -Be 'Incomplete'
    }
}

Describe 'Restore of the types 33 to 40' {
    BeforeAll {
        Initialize-IbrFakeWritableGraph -Empty -Groups $script:Groups
        $script:Plan = New-Plan
        $script:Run = Invoke-Plan $script:Plan
        $script:Writes = @($script:IbrFakeStore.Writes)
    }

    It 'never writes roles, policy sets, enrollment settings or tenant settings, in any mode' {
        foreach ($mode in @('MissingOnly', 'MissingAndUpdate', 'AssignmentsOnly', 'Copy')) {
            $items = @((New-Plan -Mode $mode -AssignmentMode Replace).items | Where-Object { $_.typeKey -in $script:ReadOnlyTypes })
            @($items.typeKey | Sort-Object -Unique).Count | Should -Be 4 -Because $mode
            @($items.action | Sort-Object -Unique) | Should -Be @('Blocked') -Because $mode
            foreach ($item in $items) { ($item.reasons -join ' ') | Should -BeLike '*export only*' }
        }
        foreach ($type in (Get-Types $script:ReadOnlyTypes)) { $type.restore | Should -BeNullOrEmpty; $type.supportTarget | Should -Be 'ExportOnly' }
        @($script:Writes | Where-Object { $_.Path -match 'role(Definitions|Assignments)|policySets|/settings$|CleanupRules' }).Count | Should -Be 0
    }

    It 'refuses a write to the lists of a type without restore, even with an open write policy' {
        $destination = Get-IbrGraphDestination -Catalog $script:Catalog
        foreach ($path in @('roleDefinitions', 'roleAssignments', 'settings', 'managedDeviceCleanupRules' | ForEach-Object { '/beta/deviceManagement/' + $_ }) + '/beta/deviceAppManagement/policySets') {
            $destination.Read | Should -Contain $path
            $destination.Write | Should -Not -Contain $path
        }
        Set-IbrGraphDestination -Destination $destination
        $before = $script:IbrFakeStore.Writes.Count
        try {
            { Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/roleDefinitions' -Api beta -Body ([pscustomobject]@{ displayName = 'x' }) -Step 'test' } | Should -Throw
            { Invoke-IbrGraphRequest -Method PATCH -Uri '/deviceManagement/settings' -Api beta -Body ([pscustomobject]@{ secureByDefault = $true }) -Step 'test' } | Should -Throw
        }
        finally { Set-IbrGraphDestination -Destination $null }
        $script:IbrFakeStore.Writes.Count | Should -Be $before
    }

    It 'never touches the default portal profile nor the default restrictions' {
        $default = @($script:Plan.items | Where-Object { $_.typeKey -in $script:RestoredTypes -and $_.displayName -in @('Default Branding profile.', 'All users and all devices') })
        $default.Count | Should -Be 2
        @($default.action | Sort-Object -Unique) | Should -Be @('Skip')
    }

    It 'creates each other object with only the previewed writes' {
        @($script:Run.Report.items | Where-Object status -ne 'Succeeded' | Where-Object action -in @('Create', 'Update', 'Assign')).Count | Should -Be 0
        @($script:Writes | Where-Object Method -eq 'POST' | ForEach-Object { $_.Path -replace '/[0-9a-f-]{36}', '/{id}' } | Sort-Object) | Should -Be @(
            '/deviceManagement/deviceCategories', '/deviceManagement/deviceEnrollmentConfigurations', '/deviceManagement/intuneBrandingProfiles',
            '/deviceManagement/intuneBrandingProfiles/{id}/assign', '/deviceManagement/termsAndConditions', '/deviceManagement/termsAndConditions/{id}/assignments')
        @($script:Writes | Where-Object Method -ne 'POST').Count | Should -Be 0
    }

    It 'sends no server value: ids, dates, version, priority, default marks' {
        foreach ($write in @($script:Writes | Where-Object { $_.Path -notmatch '/assign' })) {
            foreach ($name in @('id', 'createdDateTime', 'lastModifiedDateTime', 'modifiedDateTime', 'priority', 'isDefaultProfile')) { $write.Body.Contains($name) | Should -BeFalse -Because "$($write.Path) $name" }
        }
        @($script:Writes | Where-Object Path -eq '/deviceManagement/intuneBrandingProfiles')[0].Body.lightBackgroundLogo.value | Should -Be 'iVBORw0KGgo='
    }

    It 'sends the version of terms and conditions on create only, and of no other type' {
        $posts = @($script:Writes | Where-Object { $_.Path -notmatch '/assign' })
        foreach ($write in $posts) { $write.Body.Contains('version') | Should -Be ($write.Path -eq '/deviceManagement/termsAndConditions') -Because $write.Path }
        $type = @(Get-Types 'TermsAndConditions')[0]
        $object = [pscustomobject]@{ id = 'x'; displayName = 'Terms'; version = 3 }
        (ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Create).version | Should -Be 3
        (ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Update).PSObject.Properties.Name | Should -Not -Contain 'version'
    }

    It 'leaves disableClientTelemetry out of the update of a portal profile and sends it on create' {
        $type = @(Get-Types 'CompanyPortalBranding')[0]
        $object = [pscustomobject]@{ id = 'x'; profileName = 'Portal'; disableClientTelemetry = $false }
        (ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Create).PSObject.Properties.Name | Should -Contain 'disableClientTelemetry'
        (ConvertTo-IbrWriteBody -InputObject $object -Type $type -Operation Update).PSObject.Properties.Name | Should -Not -Contain 'disableClientTelemetry'
    }

    It 'refuses a catalog whose sendOnCreate names a property that is not server managed' {
        $catalog = Get-Content -LiteralPath (Get-IbrTestCatalogPath) -Raw | ConvertFrom-Json -Depth 60
        (@($catalog.types) | Where-Object key -EQ 'TermsAndConditions').restore | Add-Member -NotePropertyName sendOnCreate -NotePropertyValue @('id') -Force
        $path = Join-Path $TestDrive 'send-on-create.json'
        $catalog | ConvertTo-Json -Depth 60 | Set-Content -LiteralPath $path
        { Import-IbrCatalog -Path $path -KnownAdapters (Get-IbrAdapterName) } | Should -Throw '*sendOnCreate*'
    }

    It 'maps the groups of the assignments by name' {
        $assign = @($script:Writes | Where-Object { $_.Path -match '/assign' })
        foreach ($write in $assign) { ($write.Body | ConvertTo-Json -Depth 10) | Should -BeLike '*b1000001-6b7c-4d8e-9fa0-1b2c3d4e5f01*' }
    }

    It 'writes nothing when the same restore runs again' {
        $before = $script:IbrFakeStore.Writes.Count
        $null = Invoke-Plan (New-Plan)
        $script:IbrFakeStore.Writes.Count | Should -Be $before
    }

    It 'adds the copy suffix to the profile name of a portal profile, not to the name users see' {
        $before = $script:IbrFakeStore.Writes.Count
        $null = Invoke-Plan (New-Plan -Mode 'Copy')
        $copy = @($script:IbrFakeStore.Writes | Select-Object -Skip $before | Where-Object Path -eq '/deviceManagement/intuneBrandingProfiles')[0]
        $copy.Body.profileName | Should -Be 'Contoso Portal (restored)'
        $copy.Body.displayName | Should -Be 'Contoso'
    }
}
