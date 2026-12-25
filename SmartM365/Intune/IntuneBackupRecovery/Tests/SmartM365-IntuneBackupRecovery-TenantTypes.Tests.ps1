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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAYymWmWSwiNtuK
# PlcjyuG4yqS3ut5y5buF9zfN7L+EaKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDSWEC1+X199WBwyth/czHD9MZf57FYKeJqIZcYEZuaxMA0GCSqG
# SIb3DQEBAQUABIIBgBs5QBsKuMls/cCmp1aMPQZRQvG2ftqMTN6+yvm1YQUgEnpm
# +kXKWfTi+PQhhDzp+ZmdHyRupfNNlKOlL8zd2rnPLOLk37+3MmEner9OS4F5UdDW
# 6UphqloVKMrVJppZ/A6ClMh3pJDyzHeYuVNrMzCszBgMi2mw1vvcpMDnRRNHcmBU
# AiNeC8uFGOZUy0RhraWH5CZFFWIZ8oD/R1OpiT9uC+rYMiHnPJTFJLcfzqoWw58d
# Ogi2xR6xHKfylWxMaIe/x4NwQoEC8xaqLqbXC4W4e0ft0T3YGL6kVk4SzSgyTRhD
# MjcGACSlJLKz+m5LZptVI+Y3fVHdF08NmJ0STU/tLXnlyvLaRr3RiJLgSmTdYfbR
# /xv37ifSQWs1HlKlYHWpbbU64AsrJH9aZrb2CG0lyul/bgxH0OPUxYC5lOpBku/e
# SyvcSv1Qec+uImJ1KWJnCB0QVH9qHVz2tQe/zPdeWjIsx5n+jr724aIMY9NmTY9k
# 2PN8eA79ctkQ90iaFKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjUxOTU1
# MDNaMC8GCSqGSIb3DQEJBDEiBCBClO5Gvc1vr3LinMIZ1mBPYOKQM5XJo+2tfF4r
# DvIuQjANBgkqhkiG9w0BAQEFAASCAgBu6Wcvg5mbOddyYOYYlG58op9Hmi+kC0IL
# eL+sC6uPat8VbG0m4OCkHQ1zzr4wXILABeAKpRISJQ5RXYuYv9LZX969e6OX0PQq
# BzyPSUQN2Gz131DzPhAFaAounuf/nFt4netp7lR6rSlD0pXUFO/zShzDqo+AXKG7
# nOalOtKXcXjuHFXm3jiZ9BjuESwTta/WsAI3qNF+tiQqVI+DgMM5p48Qwk7QzGdN
# NnQmxQOWhGnNjTCT8p97VER01HC4VOR6K+sAmWMtHFRtFDZRBjMwUB2w5qduN43m
# EIFClQiTPGXBIpc4MDN86pV13ilxGYVb1yoWfl36rpHN68UUk7QkDj3IHIJhSRL9
# 9Zc/L3szUxFdduyktFLMz27Dio6nNG9q9Sk4FW5uAaqkol2KTxH6RRZTI91D9KSX
# 8p4hpCA7COrm5q9mMhAvfhMV593gJj/Wpbf/tFsukZABkwow7oKVIezVZxJUORrG
# COd0kSAmtzLWmUi7k8oovYkV2dGqdmMHiur1pBcc+L2bmo/Yl2tIsFfjA1lSJL+2
# JaFcLCcZh9V8WH3pbLWxi50bjiaGSs8Y1bl/ZhJAzDiosDWTs31w2+MFN5ixuzEi
# wqiR3LxgXFaE3LlAeo6QF0ZD29nw6IDo4WHZz5Lg0I+zvgavLf6N8CxxmdCirAJe
# 7+WYpIRv+Q==
# SIG # End signature block
