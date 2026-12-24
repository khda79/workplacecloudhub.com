#Requires -Version 7.5
<#
.SYNOPSIS
    Menu of the backup viewer: where each catalog type is shown, in an order close to the Intune
    admin center.

.DESCRIPTION
    Dot-sourced by the viewer. Display only: the catalog, the backup format and the support levels
    do not depend on it. A type that is not placed here is shown under "Other", never dropped.

.VERSION
    0.4.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

$script:IbrViewerOtherMenu = 'Other'
$script:IbrViewerMenu = [ordered]@{
    'Devices'               = [ordered]@{
        'Configuration'            = @('DeviceConfiguration', 'SettingsCatalogPolicy', 'AdministrativeTemplate', 'ImportedAdmxFile')
        'Compliance'               = @('CompliancePolicy', 'SettingsCatalogCompliancePolicy', 'DeviceComplianceScript', 'NotificationMessageTemplate')
        'Scripts and remediations' = @('PowerShellScript', 'ShellScript', 'Remediation', 'CustomAttributeScript')
        'Windows updates'          = @('WindowsUpdateRing', 'FeatureUpdateProfile', 'QualityUpdateProfile', 'QualityUpdatePolicy', 'DriverUpdateProfile')
        'Enrollment'               = @('AutopilotProfile', 'AutopilotDevicePreparationPolicy', 'EnrollmentStatusPage')
    }
    'Apps'                  = [ordered]@{
        'All apps'          = @('AppWithoutContent', 'AppWithContent', 'AppStoreSynced')
        'App categories'    = @('AppCategory')
        'App protection'    = @('AppProtectionPolicy', 'WindowsInformationProtection')
        'App configuration' = @('ManagedDeviceAppConfiguration', 'ManagedAppConfiguration')
    }
    'Endpoint security'     = [ordered]@{
        'Policies'         = @('EndpointSecurityPolicy')
        'Legacy baselines' = @('EndpointSecurityIntent')
    }
    'Tenant administration' = [ordered]@{
        'Scope tags'         = @('ScopeTag')
        'Assignment filters' = @('AssignmentFilter')
    }
}

function Get-IbrViewerMenuPlace {
    <#
    .SYNOPSIS
        Menu and submenu of a type. An unknown type goes to Other, under its own key.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$TypeKey)
    foreach ($menu in $script:IbrViewerMenu.Keys) {
        foreach ($subMenu in $script:IbrViewerMenu[$menu].Keys) {
            if ($script:IbrViewerMenu[$menu][$subMenu] -contains $TypeKey) { return [pscustomobject]@{ Menu = $menu; SubMenu = $subMenu; Known = $true } }
        }
    }
    return [pscustomobject]@{ Menu = $script:IbrViewerOtherMenu; SubMenu = $(if ($TypeKey) { $TypeKey } else { 'Unknown type' }); Known = $false }
}

function New-IbrViewerMenuTree {
    <#
    .SYNOPSIS
        Menu with the number of objects of the opened backup in each entry. Empty entries stay
        visible (0). Other is there only when an object needs it.
    #>
    param([AllowEmptyCollection()][object[]]$Row = @())
    $counts = @{}
    foreach ($item in $Row) { $key = '{0}|{1}' -f $item.Menu, $item.SubMenu; $counts[$key] = 1 + [int]$counts[$key] }
    $tree = [ordered]@{}
    foreach ($menu in $script:IbrViewerMenu.Keys) { $tree[$menu] = @($script:IbrViewerMenu[$menu].Keys) }
    $other = @($Row | Where-Object { $_.Menu -eq $script:IbrViewerOtherMenu } | ForEach-Object SubMenu | Sort-Object -Unique)
    if ($other.Count) { $tree[$script:IbrViewerOtherMenu] = $other }
    foreach ($menu in $tree.Keys) {
        $children = @(foreach ($subMenu in $tree[$menu]) { [pscustomobject]@{ Name = $subMenu; Menu = $menu; SubMenu = $subMenu; Count = [int]$counts['{0}|{1}' -f $menu, $subMenu] } })
        [pscustomobject]@{ Name = $menu; Menu = $menu; SubMenu = ''; Count = [int]($children | Measure-Object -Property Count -Sum).Sum; Children = $children }
    }
}
