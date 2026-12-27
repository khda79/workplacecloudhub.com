#Requires -Version 7.2
<#
.SYNOPSIS
    Writes a synthetic backup (fictitious objects only) with the real backup engine, for the
    restore validation scenarios on a Test tenant.

.DESCRIPTION
    No tenant is contacted: the backup engine reads an in-memory simulated tenant through the
    Graph transport hook, so the backup has the same format, hashes and manifest as a real one.
    The source tenant id is fictitious. Scenarios:
    - S1: one Settings Catalog policy 'IBR-TEST - S1 Settings Catalog', Windows, one
      non-sensitive choice setting (Experience > Allow Cortana = Block), no assignment, no
      secret, Default scope tag only.
    - S2: the same policy (same name, platform, technology, description) with the same setting
      set to Allow (value _1) instead of Block: restored with -Mode MissingAndUpdate it updates
      one non-sensitive value; S1 restored the same way puts the initial value back.
    - S3: the S1 policy (value Block) assigned to the IBR-TEST - Devices group (include) and to
      the IBR-TEST - Exclusion group (exclude), no filter: restored with -Mode AssignmentsOnly.
      The source group ids are fictitious; the restore maps the groups by name and properties
      (security groups, mailNickname of the IBR-TEST prerequisites).
    - S5: a second policy 'IBR-TEST - S5 Settings Catalog multi', Windows, four setting kinds
      (choice, simple string, simple integer, simple string collection), scope tag
      IBR-TEST - Tag, assignments: IBR-TEST - Devices (include) with the assignment filter
      IBR-TEST - Windows (include mode), IBR-TEST - Exclusion (exclude). The scope tag, the
      filter and the groups have fictitious source ids and are in the backup with the names and
      properties of the IBR-TEST prerequisites: the cross-tenant restore maps all of them by
      name (restore it with -IncludeType SettingsCatalogPolicy: the prerequisites are never
      written). Non-sensitive values only.
    - S6: the S5 policy with the string, integer and collection values changed (same name,
      assignments, scope tag): restored with -Mode MissingAndUpdate it updates the policy; the
      rollback of that run puts the S5 values back (ROLLBACK_UPDATE).
    - S7: the S5 policy with one assignment only (IBR-TEST - Devices with the filter):
      restored with -Mode AssignmentsOnly -AssignmentMode Replace it removes the exclusion; with
      Merge it writes nothing; the rollback of the Replace run puts both assignments back.

    - S11: the simple types of step 1 (VALIDATION-MATRIX 5.1), new IBR-TEST - S11 objects only:
      app category 'IBR-TEST - S11 Category'; scope tag 'IBR-TEST - S11 Tag' (no group
      auto-assignment) next to the built-in Default (Skipped) and the IBR-TEST - Tag
      prerequisite; assignment filter 'IBR-TEST - S11 Windows'; compliance script
      'IBR-TEST - S11 Compliance script' (harmless detection script, side file); notification
      template 'IBR-TEST - S11 Notification' with two languages (en-US default, fr-FR). The filter,
      the script and the template carry the scope tags Default and IBR-TEST - Tag (fictitious
      source id 912, mapped by name to the prerequisite). Restore one object at a time with
      -IncludeKey: the prerequisite tag in the backup is never written.
    - S12: S11 with one change per type that has an updatable property: scope tag description,
      filter description and rule, script description, content and 32-bit option, template
      branding and the en-US subject. The app category has no property besides its name (its
      match key): it is the same as in S11.

    - G1 to G4: the global campaign data set (Tools\GlobalCampaign), one fictitious
      'IBR-TEST - G ...' object per catalog type (41 types): G1 for the creation, G2 with one
      change per updatable property, G3 = G2 with the merge assignment set (include and
      exclusion), G4 = G2 with the replace set (include only). Prerequisites (scope tag, filter,
      groups) carry fictitious ids and are mapped by name; they are never written.

    - G5 to G8: the same variants for the F2 data set of the global campaign: a second
      'IBR-TEST - G F2 ...' object, with a richer parameter set, for the types the test tenant can
      cover (criterion F2); the other types keep their G object.

    The setting definition ids of S5 are candidates: the dry run reads each of them in the
    target tenant (GET /deviceManagement/configurationSettings/{id}) before any write and stops
    with nothing written when one is unknown.

    The backup is written outside the repository:
    %LOCALAPPDATA%\SmartM365\IntuneBackupRecovery\SyntheticBackups\<source tenant id>\<timestamp>

.EXAMPLE
    pwsh -NoProfile -File .\SmartM365-IntuneBackupRecovery-New-SyntheticBackup.ps1 -Scenario S1
#>
[CmdletBinding()]
param(
    [ValidateSet('S1', 'S2', 'S3', 'S5', 'S6', 'S7', 'S11', 'S12', 'G1', 'G2', 'G3', 'G4', 'G5', 'G6', 'G7', 'G8')][string]$Scenario = 'S1',
    [string]$OutputRoot = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$appRoot = Split-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -Parent
foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1')) {
    Import-Module (Join-Path $appRoot $module) -Force
}

# Fictitious source tenant (the anonymized test fixture tenant), never a real one.
$sourceTenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
if (-not $OutputRoot) { $OutputRoot = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SmartM365\IntuneBackupRecovery\SyntheticBackups' }

# S1, S2 and S3 are the same fictitious policy at different times.
switch ($Scenario) {
    { $_ -in @('G1', 'G2', 'G3', 'G4', 'G5', 'G6', 'G7', 'G8') } {
        Import-Module (Join-Path $appRoot 'Tools\GlobalCampaign\SmartM365.IntuneBackupRecovery.GlobalCampaign.psm1') -Force
        $globalCatalog = Import-IbrCatalog -Path (Join-Path $appRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
        $typeKey = @($globalCatalog.types | ForEach-Object key)
        # G5 to G8: the F2 data set (second objects) in the variants G1 to G4.
        $variant = $Scenario
        if ($Scenario -in @('G5', 'G6', 'G7', 'G8')) { Set-IbrGlobalDataSet -Name F2 -Confirm:$false; $variant = 'G' + ([int]$Scenario.Substring(1) - 4) }
        $routes = Get-IbrGlobalSyntheticRoute -Variant $variant -Catalog $globalCatalog
    }
    { $_ -in @('S1', 'S2', 'S3') } {
        $typeKey = 'SettingsCatalogPolicy'
        $policyId = 'a1b2c3d4-0001-4000-8000-1b7e57000001'
        $policy = [ordered]@{
            id                   = $policyId
            name                 = 'IBR-TEST - S1 Settings Catalog'
            description          = 'Fictitious IBR-TEST policy for the first restore scenario. One non-sensitive setting, no assignment. Safe to delete.'
            platforms            = 'windows10'
            technologies         = 'mdm'
            settingCount         = 1
            creationSource       = $null
            roleScopeTagIds      = @('0')
            isAssigned           = $false
            priorityMetaData     = $null
            createdDateTime      = '2026-12-18T09:00:00Z'
            lastModifiedDateTime = '2026-12-18T09:00:00Z'
            templateReference    = [ordered]@{ templateId = ''; templateFamily = 'none'; templateDisplayName = $null; templateDisplayVersion = $null }
        }
        $settings = @(
            [ordered]@{
                id              = '0'
                settingInstance = [ordered]@{
                    '@odata.type'                    = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance'
                    settingDefinitionId              = 'device_vendor_msft_policy_config_experience_allowcortana'
                    settingInstanceTemplateReference = $null
                    # As Graph returns it: no @odata.type on the value (non-polymorphic property).
                    choiceSettingValue               = [ordered]@{
                        value                         = $(if ($Scenario -eq 'S2') { 'device_vendor_msft_policy_config_experience_allowcortana_1' } else { 'device_vendor_msft_policy_config_experience_allowcortana_0' })
                        settingValueTemplateReference = $null
                        children                      = @()
                    }
                }
            }
        )
        $assignments = @()
        $groups = @()
        if ($Scenario -eq 'S3') {
            # Fictitious source group ids; names and properties of the IBR-TEST prerequisite groups.
            $devicesGroupId = 'a1b2c3d4-0003-4000-8000-1b7e57000011'
            $exclusionGroupId = 'a1b2c3d4-0003-4000-8000-1b7e57000012'
            $groups = @(
                [ordered]@{ id = $devicesGroupId; displayName = 'IBR-TEST - Devices'; mailNickname = 'ibr-test-devices'; securityEnabled = $true; mailEnabled = $false; groupTypes = @(); membershipRule = $null }
                [ordered]@{ id = $exclusionGroupId; displayName = 'IBR-TEST - Exclusion'; mailNickname = 'ibr-test-exclusion'; securityEnabled = $true; mailEnabled = $false; groupTypes = @(); membershipRule = $null }
            )
            $assignments = @(
                [ordered]@{ id = '{0}_{1}' -f $policyId, $devicesGroupId; source = 'direct'; sourceId = $policyId; target = [ordered]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none'; groupId = $devicesGroupId } }
                [ordered]@{ id = '{0}_{1}' -f $policyId, $exclusionGroupId; source = 'direct'; sourceId = $policyId; target = [ordered]@{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none'; groupId = $exclusionGroupId } }
            )
            $policy.isAssigned = $true
        }
        $routes = @{
            '/beta/deviceManagement/configurationPolicies'                         = @{ value = @($policy) }
            "/beta/deviceManagement/configurationPolicies/$policyId"               = $policy
            "/beta/deviceManagement/configurationPolicies/$policyId/settings"      = @{ value = $settings }
            "/beta/deviceManagement/configurationPolicies/$policyId/assignments"   = @{ value = @($assignments) }
            '/v1.0/groups'                                                         = @{ value = @($groups) }
        }
    }
    { $_ -in @('S5', 'S6', 'S7') } {
        $typeKey = @('SettingsCatalogPolicy', 'ScopeTag', 'AssignmentFilter')
        $policyId = 'a1b2c3d4-0005-4000-8000-1b7e57000005'
        # Fictitious source ids of the IBR-TEST prerequisites (scope tag, filter, groups).
        $tagId = '901'
        $filterId = 'a1b2c3d4-0005-4000-8000-1b7e57000031'
        $devicesGroupId = 'a1b2c3d4-0005-4000-8000-1b7e57000011'
        $exclusionGroupId = 'a1b2c3d4-0005-4000-8000-1b7e57000012'
        $changed = $Scenario -eq 'S6'
        $policy = [ordered]@{
            id                   = $policyId
            name                 = 'IBR-TEST - S5 Settings Catalog multi'
            description          = 'Fictitious IBR-TEST policy for the Settings Catalog validation campaign. Four non-sensitive settings. Safe to delete.'
            platforms            = 'windows10'
            technologies         = 'mdm'
            settingCount         = 4
            creationSource       = $null
            roleScopeTagIds      = @('0', $tagId)
            isAssigned           = $true
            priorityMetaData     = $null
            createdDateTime      = '2026-12-19T09:00:00Z'
            lastModifiedDateTime = '2026-12-19T09:00:00Z'
            templateReference    = [ordered]@{ templateId = ''; templateFamily = 'none'; templateDisplayName = $null; templateDisplayVersion = $null }
        }
        $settings = @(
            [ordered]@{
                id              = '0'
                settingInstance = [ordered]@{
                    '@odata.type'                    = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance'
                    settingDefinitionId              = 'device_vendor_msft_policy_config_experience_allowcortana'
                    settingInstanceTemplateReference = $null
                    choiceSettingValue               = [ordered]@{ value = 'device_vendor_msft_policy_config_experience_allowcortana_0'; settingValueTemplateReference = $null; children = @() }
                }
            }
            [ordered]@{
                id              = '1'
                settingInstance = [ordered]@{
                    '@odata.type'                    = '#microsoft.graph.deviceManagementConfigurationSimpleSettingInstance'
                    settingDefinitionId              = 'device_vendor_msft_policy_config_localpoliciessecurityoptions_interactivelogon_messagetitleforusersattemptingtologon'
                    settingInstanceTemplateReference = $null
                    simpleSettingValue               = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationStringSettingValue'; value = $(if ($changed) { 'IBR-TEST notice (changed)' } else { 'IBR-TEST notice' }); settingValueTemplateReference = $null }
                }
            }
            [ordered]@{
                id              = '2'
                settingInstance = [ordered]@{
                    '@odata.type'                    = '#microsoft.graph.deviceManagementConfigurationSimpleSettingInstance'
                    settingDefinitionId              = 'device_vendor_msft_policy_config_defender_avgcpuloadfactor'
                    settingInstanceTemplateReference = $null
                    simpleSettingValue               = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationIntegerSettingValue'; value = $(if ($changed) { 40 } else { 50 }); settingValueTemplateReference = $null }
                }
            }
            [ordered]@{
                id              = '3'
                settingInstance = [ordered]@{
                    '@odata.type'                    = '#microsoft.graph.deviceManagementConfigurationSimpleSettingCollectionInstance'
                    settingDefinitionId              = 'device_vendor_msft_policy_config_privacy_letappsaccesscamera_forcedenytheseapps'
                    settingInstanceTemplateReference = $null
                    simpleSettingCollectionValue     = @(
                        @([ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationStringSettingValue'; value = 'IBRTEST.FictitiousAppOne_0ibrtest0001'; settingValueTemplateReference = $null }) +
                        @(if ($changed) { [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationStringSettingValue'; value = 'IBRTEST.FictitiousAppTwo_0ibrtest0002'; settingValueTemplateReference = $null } })
                    )
                }
            }
        )
        $groups = @(
            [ordered]@{ id = $devicesGroupId; displayName = 'IBR-TEST - Devices'; mailNickname = 'ibr-test-devices'; securityEnabled = $true; mailEnabled = $false; groupTypes = @(); membershipRule = $null }
            [ordered]@{ id = $exclusionGroupId; displayName = 'IBR-TEST - Exclusion'; mailNickname = 'ibr-test-exclusion'; securityEnabled = $true; mailEnabled = $false; groupTypes = @(); membershipRule = $null }
        )
        $include = [ordered]@{ id = '{0}_{1}' -f $policyId, $devicesGroupId; source = 'direct'; sourceId = $policyId; target = [ordered]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; deviceAndAppManagementAssignmentFilterId = $filterId; deviceAndAppManagementAssignmentFilterType = 'include'; groupId = $devicesGroupId } }
        $exclude = [ordered]@{ id = '{0}_{1}' -f $policyId, $exclusionGroupId; source = 'direct'; sourceId = $policyId; target = [ordered]@{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none'; groupId = $exclusionGroupId } }
        $assignments = if ($Scenario -eq 'S7') { @($include) } else { @($include, $exclude) }
        $tag = [ordered]@{ id = $tagId; displayName = 'IBR-TEST - Tag'; description = ''; isBuiltIn = $false }
        $filter = [ordered]@{ id = $filterId; displayName = 'IBR-TEST - Windows'; description = ''; platform = 'windows10AndLater'; rule = '(device.deviceName -startsWith "IBR-TEST")'; roleScopeTags = @('0'); assignmentFilterManagementType = 'devices'; createdDateTime = '2026-12-19T09:00:00Z'; lastModifiedDateTime = '2026-12-19T09:00:00Z' }
        $routes = @{
            '/beta/deviceManagement/configurationPolicies'                         = @{ value = @($policy) }
            "/beta/deviceManagement/configurationPolicies/$policyId"               = $policy
            "/beta/deviceManagement/configurationPolicies/$policyId/settings"      = @{ value = $settings }
            "/beta/deviceManagement/configurationPolicies/$policyId/assignments"   = @{ value = @($assignments) }
            '/beta/deviceManagement/roleScopeTags'                                 = @{ value = @($tag) }
            "/beta/deviceManagement/roleScopeTags/$tagId/assignments"              = @{ value = @() }
            '/beta/deviceManagement/assignmentFilters'                             = @{ value = @($filter) }
            '/v1.0/groups'                                                         = @{ value = @($groups) }
        }
    }
    { $_ -in @('S11', 'S12') } {
        $typeKey = @('AppCategory', 'ScopeTag', 'AssignmentFilter', 'DeviceComplianceScript', 'NotificationMessageTemplate')
        $changed = $Scenario -eq 'S12'
        # Fictitious source ids; '912' is the source id of the IBR-TEST - Tag prerequisite in this backup.
        $categoryId = 'a1b2c3d4-0011-4000-8000-1b7e57000101'
        $tagId = '911'
        $prerequisiteTagId = '912'
        $filterId = 'a1b2c3d4-0011-4000-8000-1b7e57000103'
        $scriptId = 'a1b2c3d4-0011-4000-8000-1b7e57000104'
        $templateId = 'a1b2c3d4-0011-4000-8000-1b7e57000105'
        $category = [ordered]@{ id = $categoryId; displayName = 'IBR-TEST - S11 Category'; lastModifiedDateTime = '2026-12-19T09:00:00Z' }
        $tags = @(
            [ordered]@{ id = '0'; displayName = 'Default'; description = 'Built-in scope tag'; isBuiltIn = $true }
            [ordered]@{ id = $tagId; displayName = 'IBR-TEST - S11 Tag'; description = $(if ($changed) { 'IBR-TEST S11 tag (changed). Safe to delete.' } else { 'IBR-TEST S11 tag. Safe to delete.' }); isBuiltIn = $false }
            [ordered]@{ id = $prerequisiteTagId; displayName = 'IBR-TEST - Tag'; description = ''; isBuiltIn = $false }
        )
        $filter = [ordered]@{
            id = $filterId; displayName = 'IBR-TEST - S11 Windows'
            description = $(if ($changed) { 'IBR-TEST S11 filter (changed). Safe to delete.' } else { 'IBR-TEST S11 filter. Safe to delete.' })
            platform = 'windows10AndLater'
            rule = $(if ($changed) { '(device.deviceName -startsWith "IBR-TEST-S11") or (device.osVersion -startsWith "10.0.26")' } else { '(device.deviceName -startsWith "IBR-TEST-S11") and (device.deviceOwnership -eq "Corporate")' })
            roleScopeTags = @('0', $prerequisiteTagId); assignmentFilterManagementType = 'devices'; createdDateTime = '2026-12-19T09:00:00Z'; lastModifiedDateTime = '2026-12-19T09:00:00Z'
        }
        $scriptText = $(if ($changed) { "# IBR-TEST S11 compliance detection script (changed). Fictitious, harmless.`r`n`$result = @{ IbrTestS11 = 'changed' }`r`nreturn (`$result | ConvertTo-Json -Compress)`r`n" } else { "# IBR-TEST S11 compliance detection script. Fictitious, harmless.`r`n`$result = @{ IbrTestS11 = 'initial' }`r`nreturn (`$result | ConvertTo-Json -Compress)`r`n" })
        $script = [ordered]@{
            id = $scriptId; displayName = 'IBR-TEST - S11 Compliance script'
            description = $(if ($changed) { 'IBR-TEST S11 compliance script (changed). Safe to delete.' } else { 'IBR-TEST S11 compliance script. Safe to delete.' })
            publisher = 'IBR-TEST'; runAsAccount = 'system'; enforceSignatureCheck = $false; runAs32Bit = $changed
            roleScopeTagIds = @('0', $prerequisiteTagId); version = '1'; createdDateTime = '2026-12-19T09:00:00Z'; lastModifiedDateTime = '2026-12-19T09:00:00Z'
            detectionScriptContent = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($scriptText))
        }
        $template = [ordered]@{
            id = $templateId; displayName = 'IBR-TEST - S11 Notification'; description = 'IBR-TEST S11 notification template. Safe to delete.'
            defaultLocale = 'en-US'; brandingOptions = $(if ($changed) { 'includeCompanyLogo,includeCompanyName,includeContactInformation' } else { 'includeCompanyLogo,includeCompanyName' })
            roleScopeTagIds = @('0', $prerequisiteTagId); lastModifiedDateTime = '2026-12-19T09:00:00Z'
        }
        $messages = @(
            [ordered]@{ id = "${templateId}_en-US"; lastModifiedDateTime = '2026-12-19T09:00:00Z'; locale = 'en-US'; subject = $(if ($changed) { 'IBR-TEST S11 notice (changed)' } else { 'IBR-TEST S11 notice' }); messageTemplate = 'This is a fictitious IBR-TEST notification. No action needed.'; isDefault = $true }
            [ordered]@{ id = "${templateId}_fr-FR"; lastModifiedDateTime = '2026-12-19T09:00:00Z'; locale = 'fr-FR'; subject = 'Avis IBR-TEST S11'; messageTemplate = 'Notification IBR-TEST fictive. Aucune action requise.'; isDefault = $false }
        )
        $scriptListItem = [ordered]@{}
        foreach ($name in $script.Keys) { if ($name -ne 'detectionScriptContent') { $scriptListItem[$name] = $script[$name] } }
        $routes = @{
            '/beta/deviceAppManagement/mobileAppCategories'                                          = @{ value = @($category) }
            '/beta/deviceManagement/roleScopeTags'                                                   = @{ value = @($tags) }
            "/beta/deviceManagement/roleScopeTags/0/assignments"                                     = @{ value = @() }
            "/beta/deviceManagement/roleScopeTags/$tagId/assignments"                                = @{ value = @() }
            "/beta/deviceManagement/roleScopeTags/$prerequisiteTagId/assignments"                    = @{ value = @() }
            '/beta/deviceManagement/assignmentFilters'                                               = @{ value = @($filter) }
            '/beta/deviceManagement/deviceComplianceScripts'                                         = @{ value = @($scriptListItem) }
            "/beta/deviceManagement/deviceComplianceScripts/$scriptId"                               = $script
            '/beta/deviceManagement/notificationMessageTemplates'                                    = @{ value = @($template) }
            "/beta/deviceManagement/notificationMessageTemplates/$templateId"                        = $template
            "/beta/deviceManagement/notificationMessageTemplates/$templateId/localizedNotificationMessages" = @{ value = @($messages) }
        }
    }
}
# Simulated tenant: GET only, known paths only; every request is listed.
$requests = [Collections.Generic.List[string]]::new()
Set-IbrGraphTransport -Transport {
    param($Method, $Uri, $Body)
    $path = ([Uri]$Uri).AbsolutePath
    $requests.Add(('{0} {1}' -f $Method, ([Uri]$Uri).PathAndQuery))
    if ($Method -ne 'GET') { throw "Synthetic tenant: $Method refused." }
    if (-not $routes.ContainsKey($path)) {
        $exception = [Exception]::new("Response status code does not indicate success: 404. Synthetic tenant has no $path")
        $exception | Add-Member -NotePropertyName Response -NotePropertyValue ([pscustomobject]@{ StatusCode = 404; Headers = @{} })
        throw $exception
    }
    # Like Graph: $expand=assignments returns the assignments in the item (shell and custom attribute scripts).
    if ([Uri]::UnescapeDataString(([Uri]$Uri).Query) -match '[?&]\$expand=assignments(&|$)' -and $routes.ContainsKey($path + '/assignments')) {
        $item = [ordered]@{}
        foreach ($entry in $routes[$path].GetEnumerator()) { $item[$entry.Key] = $entry.Value }
        $item['assignments'] = @($routes[$path + '/assignments'].value)
        return (ConvertTo-Json -InputObject $item -Depth 30)
    }
    return (ConvertTo-Json -InputObject $routes[$path] -Depth 30)
}.GetNewClosure()
Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 0
Set-IbrGraphSessionMode -Mode ReadOnly -Confirm:$false
Set-IbrLogPath -Path ''

try {
    $catalog = Import-IbrCatalog -Path (Join-Path $appRoot 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json') -KnownAdapters (Get-IbrAdapterName)
    $types = @(Select-IbrCatalogType -Catalog $catalog -Key @($typeKey))
    $result = Invoke-IbrBackup -Catalog $catalog -Types $types -BackupRoot $OutputRoot -TenantId $sourceTenantId -TenantDisplayName ("Synthetic source ({0})" -f $Scenario) -Identity 'synthetic' -Timestamp ([datetime]::UtcNow)
    $check = Test-IbrBackupIntegrity -Path $result.Path
    [pscustomobject]@{
        Scenario  = $Scenario
        Path      = $result.Path
        Status    = $result.Status
        Valid     = $check.Valid
        Objects   = @($result.Manifest.types | Measure-Object -Property count -Sum).Sum
        Warnings  = (@($check.Warnings) -join ' | ')
        Errors    = (@($check.Errors) -join ' | ')
        Requests  = ($requests -join ' ; ')
    } | Format-List | Out-Host
    if (-not $check.Valid) { exit 2 }
}
finally {
    Set-IbrGraphTransport -Transport $null
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
}
exit 0

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDB3cIUn22wAJNQ
# Yv3On0tsBVYqXahCcjJ/d5/aYG/5N6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIIDO+DIUrHJSfa3lfLQ/GSG7191ng9wMnTYDXGOMAtQzMA0GCSqG
# SIb3DQEBAQUABIIBgGoleyHsX4szXpbA9i1ucdurdc3NziUyYiXn3l9MkHAn7xeZ
# bbvJ0hcbHjbhVGZrN8kM81mlz6zMn11SEVrPAstxUNTZ6S9BORPauK88mOujUd7S
# k0Vw5NuG/3qLhBxeL96/d4CRpM37TDgyeHs8DUv0s+NJ8v266kQv8kRgKzW2JKDq
# nZjqJAVStJ+tRlrvDONhDc0873IDX9QUpeltTz6wA+t2nz1hM4TwdtWFADankCgY
# tFNP2TtFPTTKaE8W19cxOtLdUOEvLhmE4VBzqObbEDtA08dYj4YEuHddIQWD+ybE
# nVJqTuK+t6tLq4RlA7OnaUzqoJC1X6R4Yl2CnBQ4jsBaO1OerEu4iWmzWrL441eY
# xdJGs/GacpA0gpAIiYXY1WdY+n4jInVkKvcZLSvRAdEvDhsBblTMUdz+kUMefXD9
# RRx3EhMmuYYhdrihqYHy/cq3JkqhiNbPk0HTYUE/yk9lX2WLLqsPfemVcedpRfN9
# FhgDN7hqhK7cAb3dhKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MjJaMC8GCSqGSIb3DQEJBDEiBCCBCpeqAkX7hlnRYYnE6P64wt8Y9bGZAiISg5+2
# BEb0zTANBgkqhkiG9w0BAQEFAASCAgB7qoSuhj7/udBCszyu9j0UeKxpRKJR6atp
# MY8L4LD/G0Pfu7PAFfTSTcXYhgbodYubdR31dRm9X4T7ruFmop75H++PW8Mv8b6E
# PVGnMPio+FymGdPdsUyJHpFG7uxsQiozq3tBIly3JkdKeGLky31ZDzkcS6l3JiQQ
# gLoe+tJivlV/zJWq+HW/QwAcX7JnM6gMniH3JgjDXT3leruWTxaKS59xO12Ud9ZN
# ynMCsECDO9cGOP4Kk37fHSMSDTqcWEJI+PUinPokviVfJmIdbkBhskyqpP7ZSjWW
# V3ay8di1HPThobNpvPJeRepiitLX/+kZ1nJLq4tvRPBIcsOSll2gQOCi5oJ287Jm
# GUxwjzeB1llfez2daSY7qQWRg12784jbDWAXjXtbIQ9A3PlKCJMMX72UMltQxliI
# TTc1PKt7nAJXFJtwAqpntM2aAICtYwGMqGKdB42HNeXlbEuSaB231/JW1s7kfu7E
# E7KD+EevBNTXuytcuYw4U0QksP1q3d+rBMLA+E+3GT3n/8/sCOC5i7GIqXmQAl+v
# cuEgdtxPlNm5WfFemMEKHy9q49IpW94+N86m11rpUV38qaqJdscc174WIzNOFdpN
# d0ET3gfOhYxoR7cO7PszEPp/TDcgoQliKmsXZSyH86bM/G1v38Mj6sEaXqupFUiP
# NrWkxQwg3g==
# SIG # End signature block
