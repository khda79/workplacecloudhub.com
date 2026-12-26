#Requires -Version 7.5
<#
.SYNOPSIS
    Development aid: checks in a test tenant what the documentation does not say. GET requests only.

.DESCRIPTION
    Reads setting definitions, a few policies and the state of the planned addresses. Writes the
    answers in a local folder, never in Git. Shows no tenant value. Refuses a production profile.

.VERSION
    0.2.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
param([Parameter(Mandatory = $true)][string]$Tenant, [Parameter(Mandatory = $true)][string]$OutputPath)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
foreach ($name in 'Core', 'Config', 'Graph') { Import-Module (Join-Path $root "SmartM365.IntuneAssessmentDesign.$name.psm1") }
$tenantProfile = Get-IadTenantProfile -Name $Tenant
if ($tenantProfile.Environment -ne 'Test') { throw 'This script accepts a test profile only.' }
[void](Assert-IadOutputFolder -Path $OutputPath)
[void](New-Item -ItemType Directory -Force $OutputPath)
Set-IadGraphReadPath -Path '/deviceManagement', '/deviceAppManagement', '/organization', '/subscribedSkus', '/policies/mobileDeviceManagementPolicies'
$rows = [Collections.Generic.List[object]]::new()
function Add-Row { param($Area, $Item, $Status, $Detail) $row = [pscustomobject]@{ area = $Area; item = $Item; status = $Status; detail = $Detail }; $rows.Add($row) }
function Read-One { param([string]$Area, [string]$Item, [string]$Path, [scriptblock]$Detail, [string]$Language = 'en-US', [string]$Api = 'beta')
    try { $answer = Invoke-IadGraphGet -Path $Path -Language $Language -Api $Api; Add-Row $Area $Item 'OK' (& $Detail $answer); return $answer }
    catch { Add-Row $Area $Item "HTTP $(Get-IadGraphStatus $_)" $_.Exception.Message; return $null }
}
$scopes = 'DeviceManagementConfiguration', 'DeviceManagementApps', 'DeviceManagementServiceConfig', 'DeviceManagementScripts', 'DeviceManagementRBAC', 'DeviceManagementManagedDevices', 'Group', 'Organization' | ForEach-Object { "$_.Read.All" }
try {
    $session = Connect-IadGraph -TenantProfile $tenantProfile -Scope $scopes
    Add-Row 'Rights' 'write rights' 'OK' ($session.WriteRights -join ', ')
    Add-Row 'Rights' 'missing' 'OK' ($session.MissingRights -join ', ')

    # 1. Setting ids of the first rules, names in English and in French.
    $factMap = Read-IadJsonFile (Join-Path $root 'Rules\SmartM365.IntuneAssessmentDesign.FactMap.json')
    foreach ($id in @($factMap.facts | ForEach-Object { Get-IadObjectPropertyOrDefault $_ 'settingDefinitionId' '' } | Where-Object { $_ })) {
        $en = Read-One 'Definition' $id "/deviceManagement/configurationSettings/$id" { param($a) @{ name = $a.displayName; options = @(Get-IadObjectPropertyOrDefault $a 'options' @() | ForEach-Object { @{ id = $_.itemId; name = $_.displayName } }) } }
        if ($en) { [void](Read-One 'Definition fr' $id "/deviceManagement/configurationSettings/$id" { param($a) $a.displayName } -Language 'fr-FR') }
    }
    foreach ($list in 'configurationSettings', 'complianceSettings', 'reusableSettings', 'configurationCategories', 'complianceCategories') {
        [void](Read-One 'Definition list' $list "/deviceManagement/${list}?`$top=3" { param($a) @($a.value | ForEach-Object { $_.id + ' = ' + $_.displayName }) })
    }
    # 2. Tenant settings: names of the properties, not their values.
    [void](Read-One 'Tenant' 'settings' '/deviceManagement/settings' { param($a) @($a.PSObject.Properties.Name) })

    # 3. Real policies: do settings and definitions come in one request?
    $policies = Get-IadGraphCollection -Path '/deviceManagement/configurationPolicies' -MaxItems 200
    Add-Row 'Policies' 'configurationPolicies' 'OK' @($policies | Group-Object { $_.templateReference.templateFamily } | ForEach-Object { "$($_.Name): $($_.Count)" })
    foreach ($policy in @($policies | Select-Object -First 5)) {
        [void](Read-One 'Policy' $policy.templateReference.templateFamily "/deviceManagement/configurationPolicies/$($policy.id)/settings?`$expand=settingDefinitions" { param($a) @($a.value | Select-Object -First 3 | ForEach-Object { $_.settingInstance.settingDefinitionId; Get-IadObjectPropertyOrDefault $_ 'settingDefinitions' @() | Select-Object -First 2 | ForEach-Object { '  ' + $_.displayName } }) })
    }
    # 4. Planned addresses: status, number of objects, property names.
    $probe = {
        param($a)
        $one = if ($a.PSObject.Properties['value']) { @($a.value) | Select-Object -First 1 } else { $a }
        @{ count = $(if ($a.PSObject.Properties['value']) { @($a.value).Count } else { 1 }); properties = $(if ($one) { @($one.PSObject.Properties.Name) } else { @() }) }
    }
    foreach ($path in 'operationApprovalPolicies', 'applePushNotificationCertificate', 'depOnboardingSettings', 'androidManagedStoreAccountEnterpriseSettings', 'androidDeviceOwnerEnrollmentProfiles', 'mobileThreatDefenseConnectors', 'complianceManagementPartners', 'deviceManagementPartners', 'ndesConnectors', 'certificateConnectorDetails', 'domainJoinConnectors', 'microsoftTunnelConfigurations', 'remoteAssistanceSettings', 'windowsAutopilotSettings', 'managedDeviceOverview', 'templates', 'reusablePolicySettings', 'managedDeviceCleanupRules') { [void](Read-One 'Address' $path "/deviceManagement/$path" $probe) }
    [void](Read-One 'Address' 'vppTokens' '/deviceAppManagement/vppTokens' $probe)
    [void](Read-One 'Address' 'organization' '/organization?$select=id' $probe -Api 'v1.0')
    [void](Read-One 'Address' 'subscribedSkus' '/subscribedSkus' $probe -Api 'v1.0')
    [void](Read-One 'Address' 'mobileDeviceManagementPolicies' '/policies/mobileDeviceManagementPolicies' $probe)
}
finally {
    Disconnect-IadGraph
    Save-IadJsonFile -Path (Join-Path $OutputPath 'trial.json') -InputObject $rows
    Save-IadJsonFile -Path (Join-Path $OutputPath 'journal.json') -InputObject (Get-IadGraphJournal)
}
$rows | Group-Object area, status | ForEach-Object { '{0,3}  {1}' -f $_.Count, $_.Name }
'Requests: ' + ((Get-IadGraphJournal | Group-Object method | ForEach-Object { "$($_.Name) $($_.Count)" }) -join ', ')
