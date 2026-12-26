#Requires -Version 7.5
<#
.SYNOPSIS
    Global live validation campaign of the 41 catalog types: synthetic data set (fictitious
    IBR-TEST - G objects), campaign generator, write plan and campaign report.

.DESCRIPTION
    The data set describes one fictitious object per catalog type in four variants:
    G1 (creation), G2 (one change per updatable property), G3 (G2 with the merge assignment set)
    and G4 (G2 with the replace assignment set, a subset of G3). The synthetic backup tool writes
    each variant with the real backup engine (no tenant is contacted).

    New-IbrGlobalCampaign builds one campaign for the live campaign runner
    (SmartM365.IntuneBackupRecovery.LiveCampaign.psm1): one sign-in, one PowerShell process,
    steps in dependency order, a dry run right before each write, an allow list of methods,
    endpoints and objects, a check after each operation, a stop at the first unexpected result
    and no automatic rollback. Each type gets the scenarios its capabilities allow:
    - Write: preflight dry run, create, update, assignments merge and replace, backup of the type
      and round trip dry run from that backup, then (in reverse dependency order) rollback of the
      assignments, of the update and of the creation, and a read-only check of the absence.
    - DryRunOnly: preflight dry run only (the reason is in the plan).
    - BackupOnly: covered by the baseline and final backups only (the reason is in the plan).
    - ExportOnly: preflight dry run that must plan no write, and the backups.
    The campaign never raises a support level: the report says what passed, the product owner
    decides.

.VERSION
    0.1.0
#>

Set-StrictMode -Version Latest

$script:IbrGlobalPrefix = 'IBR-TEST - G '
$script:IbrGlobalSourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
# Fictitious source ids of the IBR-TEST prerequisites, as in the S5 synthetic backup.
$script:IbrGlobalTags = @('0', '912')
# Data set of the builders: G (G1 to G4) or F2 (second objects, backups G5 to G8).
$script:IbrGlobalDataSet = 'G'
$script:IbrGlobalPrereq = [ordered]@{
    Tag = '912'; Filter = 'a1b2c3d4-0005-4000-8000-1b7e57000031'
    Devices = 'a1b2c3d4-0005-4000-8000-1b7e57000011'; Exclusion = 'a1b2c3d4-0005-4000-8000-1b7e57000012'; Users = 'a1b2c3d4-0020-4000-8000-1b7e57000013'
}

#region Data set

function Get-IbrGlobalObjectId {
    <#
    .SYNOPSIS
        Fictitious source id of the global campaign object of a matrix id.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][int]$MatrixId)
    if ($MatrixId -eq 1) { return '921' }
    return ('a1b2c3d4-0020-4000-8000-1b7e570002{0:00}' -f $MatrixId)
}

function Get-IbrGlobalText {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Variant, [string]$What = 'object')
    if ($Variant -eq 'G1') { return ('Fictitious IBR-TEST global campaign {0}. Safe to delete.' -f $What) }
    return ('Fictitious IBR-TEST global campaign {0} (changed). Safe to delete.' -f $What)
}

function ConvertTo-IbrGlobalBase64 {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Text)
    return [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($Text))
}

function New-IbrGlobalAssignment {
    <#
    .SYNOPSIS
        Assignments of an object in a variant: none in G1 and G2; in G3 an include and an exclusion
        (or two includes for a scope tag); in G4 the include only.
    .PARAMETER Kind
        Device (IBR-TEST - Devices), DeviceFilter (Devices with the IBR-TEST - Windows filter),
        User (IBR-TEST - Users), Tag (scope tag auto-assignment: Devices and Users, no exclusion) or
        DeviceUser (same two includes: Enrollment Status Page, whose exclusions the engine refuses).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Variant,
        [Parameter(Mandatory = $true)][string]$ObjectId,
        [Parameter(Mandatory = $true)][ValidateSet('Device', 'DeviceFilter', 'User', 'Tag', 'DeviceUser')][string]$Kind,
        [hashtable]$Extra = @{}
    )
    if ($Variant -notin @('G3', 'G4')) { return @() }
    $p = $script:IbrGlobalPrereq
    $target = {
        param([string]$Group, [bool]$Exclude, [bool]$Filter)
        $t = [ordered]@{ '@odata.type' = $(if ($Exclude) { '#microsoft.graph.exclusionGroupAssignmentTarget' } else { '#microsoft.graph.groupAssignmentTarget' }); deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none'; groupId = $Group }
        if ($Filter) { $t.deviceAndAppManagementAssignmentFilterId = $p.Filter; $t.deviceAndAppManagementAssignmentFilterType = 'include' }
        return $t
    }
    $new = {
        param([string]$Group, [bool]$Exclude, [bool]$Filter)
        $a = [ordered]@{ id = ('{0}_{1}' -f $ObjectId, $Group); target = (& $target $Group $Exclude $Filter) }
        foreach ($name in @($Extra.Keys)) { $a[$name] = $Extra[$name] }
        return $a
    }
    $list = switch ($Kind) {
        { $_ -in @('Tag', 'DeviceUser') } { @((& $new $p.Devices $false $false)) + @(if ($Variant -eq 'G3') { & $new $p.Users $false $false }) }
        'User' { @((& $new $p.Users $false $false)) + @(if ($Variant -eq 'G3') { & $new $p.Exclusion $true $false }) }
        'DeviceFilter' { @((& $new $p.Devices $false $true)) + @(if ($Variant -eq 'G3') { & $new $p.Exclusion $true $false }) }
        default { @((& $new $p.Devices $false $false)) + @(if ($Variant -eq 'G3') { & $new $p.Exclusion $true $false }) }
    }
    return @($list)
}

function Add-IbrGlobalF2Stamp {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true, Position = 0)][Collections.Specialized.OrderedDictionary]$Object)
    $Object['createdDateTime'] = '2026-12-21T09:00:00Z'
    $Object['lastModifiedDateTime'] = '2026-12-21T09:00:00Z'
    return $Object
}

function New-IbrGlobalF2Choice {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true, Position = 0)][string]$Definition, [Parameter(Mandatory = $true, Position = 1)][string]$Value, [Parameter(Position = 2)][object[]]$Children = @())
    return [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance'; settingDefinitionId = $Definition; settingInstanceTemplateReference = $null; choiceSettingValue = [ordered]@{ value = $Value; settingValueTemplateReference = $null; children = @($Children) } }
}

function New-IbrGlobalF2Simple {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true, Position = 0)][string]$Definition, [Parameter(Mandatory = $true, Position = 1)][ValidateSet('Integer', 'String')][string]$Kind, [Parameter(Mandatory = $true, Position = 2)]$Value)
    return [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationSimpleSettingInstance'; settingDefinitionId = $Definition; settingInstanceTemplateReference = $null; simpleSettingValue = [ordered]@{ '@odata.type' = ('#microsoft.graph.deviceManagementConfiguration{0}SettingValue' -f $Kind); value = $Value; settingValueTemplateReference = $null } }
}
function Set-IbrGlobalDataSet {
    <#
    .SYNOPSIS
        Selects the data set of the global campaign: G (one object per type, backups G1 to G4) or F2
        (a second object per type with a richer parameter set, criterion F2; its backups are G5 to G8).
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory = $true)][ValidateSet('G', 'F2')][string]$Name)
    if ($PSCmdlet.ShouldProcess($Name, 'Select the global campaign data set')) { $script:IbrGlobalDataSet = $Name }
}

function Get-IbrGlobalDataSet {
    [CmdletBinding()]
    [OutputType([string])]
    param()
    return [string]$script:IbrGlobalDataSet
}

function Get-IbrGlobalF2Definition {
    <#
    .SYNOPSIS
        Criterion F2: second object of the types the test tenant can cover without new prerequisites
        (no secret, certificate, imported ADMX or signed script), by wave (A: simple bodies, B: setting
        definitions, subtypes and references), and the part of the parameter set of each Partial type
        that stays out of reach (never counted as validated).
    .NOTES
        Shapes taken from objects Intune accepted on the test tenant (Windows Autopatch policies, iOS
        store apps and compliance), with fictitious values. Builders take the same variants as the G
        data set (G1 creation, G2 update, G3 and G4 assignments).
    #>
    [CmdletBinding()]
    param()
    return @(
        @{ Key = 'ScopeTag'; Wave = 'A'; Covers = 'second tag with an empty description, then a description; group auto-assignment'; Gap = ''
            Build = { param($v, $id) @{ Collection = '/deviceManagement/roleScopeTags'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 Tag'; description = $(if ($v -eq 'G1') { '' } else { 'Fictitious IBR-TEST F2 scope tag. Safe to delete.' }); isBuiltIn = $false } } } }
        @{ Key = 'AssignmentFilter'; Wave = 'A'; Covers = 'iOS platform, rule with two conditions joined by -and, then -or'; Gap = ''
            Build = { param($v, $id) @{ Collection = '/deviceManagement/assignmentFilters'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 iOS filter'; description = (Get-IbrGlobalText -Variant $v -What 'F2 filter'); platform = 'iOS'; rule = $(if ($v -eq 'G1') { '(device.deviceName -startsWith "IBR-TEST-F2") -and (device.manufacturer -eq "Apple")' } else { '(device.deviceName -startsWith "IBR-TEST-F2") -or (device.manufacturer -eq "Apple")' }); roleScopeTags = $script:IbrGlobalTags; assignmentFilterManagementType = 'devices' })) } } }
        @{ Key = 'WindowsUpdateRing'; Wave = 'A'; Covers = 'Windows default automatic update mode, quality and feature deferrals, deadlines and grace period, user pause disabled'; Gap = 'one ring per channel (one F2 ring only)'
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceConfigurations'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ '@odata.type' = '#microsoft.graph.windowsUpdateForBusinessConfiguration'; id = $id; displayName = 'IBR-TEST - G F2 Update ring'; description = (Get-IbrGlobalText -Variant $v -What 'F2 update ring'); roleScopeTagIds = $script:IbrGlobalTags; supportsScopeTags = $true; version = 1
                            deliveryOptimizationMode = 'userDefined'; prereleaseFeatures = 'userDefined'; automaticUpdateMode = 'windowsDefault'; microsoftUpdateServiceAllowed = $true; driversExcluded = $false; installationSchedule = $null; qualityUpdatesDeferralPeriodInDays = $(if ($v -eq 'G1') { 3 } else { 4 }); featureUpdatesDeferralPeriodInDays = 7; qualityUpdatesPaused = $false; featureUpdatesPaused = $false; businessReadyUpdatesOnly = 'userDefined'; skipChecksBeforeRestart = $false; featureUpdatesRollbackWindowInDays = 30
                            deadlineForFeatureUpdatesInDays = 5; deadlineForQualityUpdatesInDays = $(if ($v -eq 'G1') { 2 } else { 3 }); deadlineGracePeriodInDays = 2; postponeRebootUntilAfterDeadline = $false; userPauseAccess = 'disabled'; userWindowsUpdateScanAccess = 'enabled'; updateNotificationLevel = 'defaultNotifications'; allowWindows11Upgrade = $false })) } } }
        @{ Key = 'FeatureUpdateProfile'; Wave = 'A'; Covers = 'other offered version (Windows 11, version 25H2), gradual rollout with start, end and interval'; Gap = ''
            Build = { param($v, $id) @{ Collection = '/deviceManagement/windowsFeatureUpdateProfiles'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 Feature update'; description = (Get-IbrGlobalText -Variant $v -What 'F2 feature update profile'); featureUpdateVersion = 'Windows 11, version 25H2'; installFeatureUpdatesOptional = $false; installLatestWindows10OnWindows11IneligibleDevice = $false; roleScopeTagIds = $script:IbrGlobalTags; rolloutSettings = [ordered]@{ offerStartDateTimeInUTC = '2027-02-01T00:00:00Z'; offerEndDateTimeInUTC = '2027-03-01T00:00:00Z'; offerIntervalInDays = $(if ($v -eq 'G1') { 7 } else { 14 }) } })) } } }
        @{ Key = 'QualityUpdatePolicy'; Wave = 'A'; Covers = 'hotpatch disabled, then enabled (the G object covers the reverse)'; Gap = ''
            Build = { param($v, $id) @{ Collection = '/deviceManagement/windowsQualityUpdatePolicies'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 Hotpatch policy'; description = (Get-IbrGlobalText -Variant $v -What 'F2 hotpatch policy'); hotpatchEnabled = ($v -ne 'G1'); roleScopeTagIds = $script:IbrGlobalTags })) } } }
        @{ Key = 'DriverUpdateProfile'; Wave = 'A'; Covers = 'automatic approval with deferral days'; Gap = 'driver approvals and inventories (need devices)'
            Build = { param($v, $id) @{ Collection = '/deviceManagement/windowsDriverUpdateProfiles'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 Driver update'; description = (Get-IbrGlobalText -Variant $v -What 'F2 driver update profile'); approvalType = 'automatic'; deploymentDeferralInDays = $(if ($v -eq 'G1') { 7 } else { 14 }); roleScopeTagIds = $script:IbrGlobalTags })) } } }
        @{ Key = 'DeviceComplianceScript'; Wave = 'A'; Covers = 'run as the signed-in user, 64-bit, then 32-bit; second script body'; Gap = 'use by a type 12 policy (custom compliance rules)'
            Build = { param($v, $id)
                $text = "# IBR-TEST F2 compliance detection script. Fictitious, harmless.`r`n`$result = @{ IbrTestF2 = '$v' }`r`nreturn (`$result | ConvertTo-Json -Compress)`r`n"
                @{ Collection = '/deviceManagement/deviceComplianceScripts'; List = 'detectionScriptContent'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 Compliance script'; description = (Get-IbrGlobalText -Variant $v -What 'F2 compliance script'); publisher = 'IBR-TEST F2'; runAsAccount = 'user'; enforceSignatureCheck = $false; runAs32Bit = ($v -ne 'G1'); roleScopeTagIds = $script:IbrGlobalTags; version = '1'; detectionScriptContent = (ConvertTo-IbrGlobalBase64 -Text $(if ($v -eq 'G1') { $text } else { $text.Replace("'$v'", "'changed'") })) })) } } }
        @{ Key = 'PowerShellScript'; Wave = 'A'; Covers = 'run as the signed-in user, 64-bit, then 32-bit; second script'; Gap = 'signature check on (needs a signed script)'
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceManagementScripts'; List = 'scriptContent'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 PowerShell script'; description = (Get-IbrGlobalText -Variant $v -What 'F2 PowerShell script'); scriptContent = (ConvertTo-IbrGlobalBase64 -Text "# IBR-TEST F2 script. Fictitious, harmless.`r`nexit 0`r`n"); runAsAccount = 'user'; enforceSignatureCheck = $false; fileName = 'IbrTestF2.ps1'; runAs32Bit = ($v -ne 'G1'); roleScopeTagIds = $script:IbrGlobalTags })) } } }
        @{ Key = 'ShellScript'; Wave = 'A'; Covers = 'run as root (system), daily frequency, retry count, notifications shown'; Gap = ''
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceShellScripts'; List = 'scriptContent'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 Shell script'; description = (Get-IbrGlobalText -Variant $v -What 'F2 shell script'); scriptContent = (ConvertTo-IbrGlobalBase64 -Text "#!/bin/sh`n# IBR-TEST F2 script. Fictitious, harmless.`nexit 0`n"); runAsAccount = 'system'; fileName = 'ibrtestf2.sh'; executionFrequency = 'P1D'; retryCount = $(if ($v -eq 'G1') { 2 } else { 3 }); blockExecutionNotifications = $false; roleScopeTagIds = $script:IbrGlobalTags })) } } }
        @{ Key = 'Remediation'; Wave = 'A'; Covers = 'run as the signed-in user; assignment that runs the detection only, with a once schedule'; Gap = 'detection script without remediation script (an empty script body is not sent)'
            AssignExtra = @{ runRemediationScript = $false; runSchedule = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceHealthScriptRunOnceSchedule'; interval = 1; useUtc = $false; time = '02:00:00.0000000'; date = '2027-01-15' } }
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceHealthScripts'; List = 'detectionScriptContent,remediationScriptContent'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 Remediation'; description = (Get-IbrGlobalText -Variant $v -What 'F2 remediation'); publisher = 'IBR-TEST F2'; detectionScriptContent = (ConvertTo-IbrGlobalBase64 -Text "# IBR-TEST F2 detection. Fictitious, harmless.`r`nexit 0`r`n"); remediationScriptContent = (ConvertTo-IbrGlobalBase64 -Text "# IBR-TEST F2 remediation. Fictitious, harmless.`r`nexit 0`r`n"); runAsAccount = 'user'; enforceSignatureCheck = $false; runAs32Bit = ($v -ne 'G1'); deviceHealthScriptType = 'deviceHealthScript'; detectionScriptParameters = @(); remediationScriptParameters = @(); isGlobalScript = $false; roleScopeTagIds = $script:IbrGlobalTags })) } } }
        @{ Key = 'AppCategory'; Wave = 'A'; Covers = 'second category, used by the F2 app of type 26 (wave B)'; Gap = ''
            Build = { param($v, $id) @{ Collection = '/deviceAppManagement/mobileAppCategories'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 Category'; lastModifiedDateTime = '2026-12-21T09:00:00Z' } } } }
        @{ Key = 'ManagedAppConfiguration'; Wave = 'A'; Covers = 'Microsoft Outlook and Microsoft Edge targeted, one custom key of each'; Gap = ''
            Build = { param($v, $id) @{ Collection = '/deviceAppManagement/targetedManagedAppConfigurations'; List = 'apps'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; displayName = 'IBR-TEST - G F2 App configuration'; description = (Get-IbrGlobalText -Variant $v -What 'F2 app configuration'); roleScopeTagIds = $script:IbrGlobalTags; version = '1'; isAssigned = ($v -in @('G3', 'G4')); deployedAppCount = 0; appGroupType = 'selectedPublicApps'
                            customSettings = @([ordered]@{ name = 'com.microsoft.outlook.Mail.FocusedInbox'; value = 'true' }, [ordered]@{ name = 'com.microsoft.intune.mam.managedbrowser.homepage'; value = $(if ($v -eq 'G1') { 'https://learn.microsoft.com/' } else { 'https://learn.microsoft.com/mem/' }) })
                            apps = @([ordered]@{ id = 'com.microsoft.office.outlook.ios'; version = '1'; mobileAppIdentifier = [ordered]@{ '@odata.type' = '#microsoft.graph.iosMobileAppIdentifier'; bundleId = 'com.microsoft.office.outlook' } }, [ordered]@{ id = 'com.microsoft.msedge.ios'; version = '1'; mobileAppIdentifier = [ordered]@{ '@odata.type' = '#microsoft.graph.iosMobileAppIdentifier'; bundleId = 'com.microsoft.msedge' } }) })) } } }
        @{ Key = 'DeviceConfiguration'; Wave = 'B'; Covers = 'second subtype: iOS device restrictions (three properties), assigned without filter'; Gap = 'encrypted OMA-URI value (secrets), trusted root certificate and a profile that references it, Wi-Fi with a pre-shared key, macOS or iOS custom profile, Windows device restrictions'; Assign = 'Device'
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceConfigurations'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ '@odata.type' = '#microsoft.graph.iosGeneralDeviceConfiguration'; id = $id; displayName = 'IBR-TEST - G F2 iOS restrictions'; description = (Get-IbrGlobalText -Variant $v -What 'F2 iOS restrictions profile'); roleScopeTagIds = $script:IbrGlobalTags; supportsScopeTags = $true; version = 1; gameCenterBlocked = $true; gamingBlockMultiplayer = ($v -eq 'G1'); siriBlockedWhenLocked = $false })) } } }
        @{ Key = 'SettingsCatalogPolicy'; Wave = 'B'; Covers = 'four settings of four kinds: choice, choice with a choice child, choice with an integer child, choice with a string child (Microsoft 365 Apps update settings)'; Gap = 'simple collection and group collection settings, templateReference (covered by type 16), secret setting, second page of settings'
            Build = { param($v, $id)
                $office = 'device_vendor_msft_policy_config_office16v'
                $settings = @(
                    (New-IbrGlobalF2Choice 'device_vendor_msft_policy_config_controlpolicyconflict_mdmwinsovergp' 'device_vendor_msft_policy_config_controlpolicyconflict_mdmwinsovergp_1')
                    (New-IbrGlobalF2Choice 'pdates~policy~l_microsoftofficemachine~l_updates_l_updatebranch' 'pdates~policy~l_microsoftofficemachine~l_updates_l_updatebranch_1' @((New-IbrGlobalF2Choice 'pdates~policy~l_microsoftofficemachine~l_updates_l_updatebranch_l_updatebranchid' 'pdates~policy~l_microsoftofficemachine~l_updates_l_updatebranch_l_updatebranchid_monthlyenterprise')))
                    (New-IbrGlobalF2Choice ($office + '3~policy~l_microsoftofficemachine~l_updates_l_deferupdatedays') ($office + '3~policy~l_microsoftofficemachine~l_updates_l_deferupdatedays_1') @((New-IbrGlobalF2Simple ($office + '3~policy~l_microsoftofficemachine~l_updates_l_deferupdatedays_l_deferupdatedaysid') 'Integer' $(if ($v -eq 'G1') { 3 } else { 5 }))))
                    (New-IbrGlobalF2Choice ($office + '2~policy~l_microsoftofficemachine~l_updates_l_updatedeadline') ($office + '2~policy~l_microsoftofficemachine~l_updates_l_updatedeadline_1') @((New-IbrGlobalF2Simple ($office + '2~policy~l_microsoftofficemachine~l_updates_l_updatedeadline_l_updatedeadlineid') 'String' '4'))))
                $index = 0
                $children = @($settings | ForEach-Object { [ordered]@{ id = [string]($index++); settingInstance = $_ } })
                $policy = Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; name = 'IBR-TEST - G F2 Settings Catalog'; description = (Get-IbrGlobalText -Variant $v -What 'F2 policy'); platforms = 'windows10'; technologies = 'mdm'; settingCount = $children.Count; creationSource = $null; roleScopeTagIds = $script:IbrGlobalTags; isAssigned = ($v -in @('G3', 'G4')); priorityMetaData = $null; templateReference = [ordered]@{ templateId = ''; templateFamily = 'none'; templateDisplayName = $null; templateDisplayVersion = $null } })
                @{ Collection = '/deviceManagement/configurationPolicies'; Object = $policy; Children = @{ settings = $children } } } }
        @{ Key = 'CompliancePolicy'; Wave = 'B'; Covers = 'Windows policy with password (length, type, simple passwords blocked), BitLocker, Secure Boot and code integrity; block action'; Gap = 'custom compliance script (type 14 reference), notify action with a template (type 15 excluded), iOS or Android policy'
            Build = { param($v, $id)
                $actions = @([ordered]@{ id = "${id}_rule"; ruleName = $null; scheduledActionConfigurations = @([ordered]@{ id = "${id}_block"; actionType = 'block'; gracePeriodHours = 0; notificationTemplateId = '00000000-0000-0000-0000-000000000000'; notificationMessageCCList = @() }) })
                @{ Collection = '/deviceManagement/deviceCompliancePolicies'; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ '@odata.type' = '#microsoft.graph.windows10CompliancePolicy'; id = $id; displayName = 'IBR-TEST - G F2 Compliance'; description = (Get-IbrGlobalText -Variant $v -What 'F2 compliance policy'); roleScopeTagIds = $script:IbrGlobalTags; version = 1; passwordRequired = $true; passwordBlockSimple = $true; passwordMinimumLength = $(if ($v -eq 'G1') { 8 } else { 10 }); passwordRequiredType = 'alphanumeric'; bitLockerEnabled = $true; secureBootEnabled = $true; codeIntegrityEnabled = $true; scheduledActionsForRule = $actions })) } } }
        @{ Key = 'SettingsCatalogCompliancePolicy'; Wave = 'B'; Covers = 'Linux policy with three settings of two kinds (choice and integers)'; Gap = ''
            Build = { param($v, $id)
                $settings = @((New-IbrGlobalF2Choice 'linux_deviceencryption_required' 'linux_deviceencryption_required_true'), (New-IbrGlobalF2Simple 'linux_passwordpolicy_minimumlength' 'Integer' $(if ($v -eq 'G1') { 8 } else { 10 })), (New-IbrGlobalF2Simple 'linux_passwordpolicy_minimumdigits' 'Integer' 1))
                $index = 0
                $children = @($settings | ForEach-Object { [ordered]@{ id = [string]($index++); settingInstance = $_ } })
                $policy = Add-IbrGlobalF2Stamp ([ordered]@{ id = $id; name = 'IBR-TEST - G F2 Linux compliance'; description = (Get-IbrGlobalText -Variant $v -What 'F2 compliance policy'); platforms = 'linux'; technologies = 'linuxMdm'; settingCount = $children.Count; creationSource = $null; roleScopeTagIds = $script:IbrGlobalTags; isAssigned = ($v -in @('G3', 'G4')) })
                @{ Collection = '/deviceManagement/compliancePolicies'; Object = $policy; Children = @{ settings = $children } } } }
        @{ Key = 'AppWithoutContent'; Wave = 'B'; Covers = 'second subtype: iOS store app (Microsoft Edge) with the F2 category, available to IBR-TEST - Users'; Gap = 'Microsoft 365 Apps, Microsoft Edge for Windows, Store (new) app, required and uninstall intents'
            Build = { param($v, $id)
                $category = Get-IbrGlobalObjectId -MatrixId 25
                @{ Collection = '/deviceAppManagement/mobileApps'; List = 'categories'; Children = @{ relationships = @() }; Object = (Add-IbrGlobalF2Stamp ([ordered]@{ '@odata.type' = '#microsoft.graph.iosStoreApp'; id = $id; displayName = 'IBR-TEST - G F2 iOS store app'; description = (Get-IbrGlobalText -Variant $v -What 'F2 iOS store app'); publisher = 'IBR-TEST F2'; isFeatured = $false; roleScopeTagIds = $script:IbrGlobalTags; publishingState = 'published'; isAssigned = ($v -in @('G3', 'G4')); dependentAppCount = 0; supersedingAppCount = 0; supersededAppCount = 0; uploadState = 1
                            bundleId = 'com.microsoft.msedge'; appStoreUrl = 'https://apps.apple.com/us/app/microsoft-edge/id1288723196'; applicableDeviceType = [ordered]@{ iPad = $true; iPhoneAndIPod = $true }; minimumSupportedOperatingSystem = [ordered]@{ v8_0 = $false; v9_0 = $false; v10_0 = $false; v11_0 = $false; v12_0 = $false; v13_0 = $false; v14_0 = $false; v15_0 = $false; v16_0 = $true; v17_0 = $false; v18_0 = $false; v26_0 = $false; v27_0 = $false }
                            categories = @([ordered]@{ id = $category; displayName = 'IBR-TEST - G F2 Category'; lastModifiedDateTime = '2026-12-21T09:00:00Z' }) })) } } }
        @{ Key = 'AdministrativeTemplate'; Wave = ''; Covers = ''; Gap = 'enabled and disabled definitions with presentations: not prepared, a definition id is global Microsoft data that cannot be checked offline and no policy of the test tenant gives one; definitions of an imported ADMX need an imported file' }
        @{ Key = 'EndpointSecurityPolicy'; Wave = ''; Covers = ''; Gap = 'firewall, attack surface reduction and disk encryption templates: not prepared, their setting template ids are not checked yet (no policy of the test tenant uses them); EDR onboarding is a documented limitation' }
    )
}

function Get-IbrGlobalTypeDefinition {
    <#
    .SYNOPSIS
        The 41 type definitions of the global campaign, in matrix order: campaign mode and reason,
        risk on a real tenant, update and assignment capabilities, dependencies on other campaign
        objects, extra writes of the engine (children, side writes, actions) and the object builder.
    .NOTES
        Build: scriptblock (Variant, Id) returning Collection (API path without version), Object
        (full object as Graph returns it), List (object in the collection read, optional) and
        Children (child path suffix -> items).
    #>
    [CmdletBinding()]
    param()
    $definitions = @(
        @{ Key = 'ScopeTag'; Short = 'tag'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Same shape as the validated S11 scope tag; the auto-assignment is new.'; Update = $true; Assign = 'Tag'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/roleScopeTags'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Tag'; description = (Get-IbrGlobalText -Variant $v -What 'scope tag'); isBuiltIn = $false } } } }
        @{ Key = 'AssignmentFilter'; Short = 'filter'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Rule syntax of the IBR-TEST prerequisite filter.'; Update = $true; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/assignmentFilters'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Windows filter'; description = (Get-IbrGlobalText -Variant $v -What 'filter'); platform = 'windows10AndLater'; rule = $(if ($v -eq 'G1') { '(device.deviceName -startsWith "IBR-TEST-G1")' } else { '(device.deviceName -startsWith "IBR-TEST-G2")' }); roleScopeTags = $script:IbrGlobalTags; assignmentFilterManagementType = 'devices'; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'DeviceConfiguration'; Short = 'devcfg'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Custom OMA-URI profile with one integer setting (no secret); isEncrypted false as Intune returns it on every OMA-URI setting (global-run5). Assignments carry intent apply, as Graph returns it on every device configuration assignment (global-run9).'; Update = $true; Assign = 'DeviceFilter'; AssignExtra = @{ intent = 'apply' }; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceConfigurations'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.windows10CustomConfiguration'; id = $id; displayName = 'IBR-TEST - G Device configuration'; description = (Get-IbrGlobalText -Variant $v -What 'profile'); roleScopeTagIds = $script:IbrGlobalTags; supportsScopeTags = $true; version = 1; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; omaSettings = @([ordered]@{ '@odata.type' = '#microsoft.graph.omaSettingInteger'; displayName = 'IBR-TEST Allow Cortana'; description = 'Fictitious IBR-TEST setting.'; omaUri = './Device/Vendor/MSFT/Policy/Config/Experience/AllowCortana'; value = $(if ($v -eq 'G1') { 0 } else { 1 }); isReadOnly = $false; isEncrypted = $false }) } } } }
        @{ Key = 'SettingsCatalogPolicy'; Short = 'sc'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Same setting as the validated S1 policy.'; Update = $true; Assign = 'DeviceFilter'; DependsOn = @()
            Build = { param($v, $id)
                $policy = [ordered]@{ id = $id; name = 'IBR-TEST - G Settings Catalog'; description = (Get-IbrGlobalText -Variant $v -What 'policy'); platforms = 'windows10'; technologies = 'mdm'; settingCount = 1; creationSource = $null; roleScopeTagIds = $script:IbrGlobalTags; isAssigned = ($v -in @('G3', 'G4')); priorityMetaData = $null; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; templateReference = [ordered]@{ templateId = ''; templateFamily = 'none'; templateDisplayName = $null; templateDisplayVersion = $null } }
                $setting = [ordered]@{ id = '0'; settingInstance = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance'; settingDefinitionId = 'device_vendor_msft_policy_config_experience_allowcortana'; settingInstanceTemplateReference = $null; choiceSettingValue = [ordered]@{ value = $(if ($v -eq 'G1') { 'device_vendor_msft_policy_config_experience_allowcortana_0' } else { 'device_vendor_msft_policy_config_experience_allowcortana_1' }); settingValueTemplateReference = $null; children = @() } } }
                @{ Collection = '/deviceManagement/configurationPolicies'; Object = $policy; Children = @{ settings = @($setting) } } } }
        @{ Key = 'AdministrativeTemplate'; Short = 'admx'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Policy without definition value: a definition id is global Microsoft data that cannot be checked offline (definition values stay a limitation).'; Update = $true; Assign = 'DeviceFilter'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/groupPolicyConfigurations'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Administrative template'; description = (Get-IbrGlobalText -Variant $v -What 'administrative template'); roleScopeTagIds = $script:IbrGlobalTags; policyConfigurationIngestionType = 'builtIn'; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' }; Children = @{ definitionValues = @() } } } }
        @{ Key = 'ImportedAdmxFile'; Short = 'admxfile'; Mode = 'ExportOnly'; Reason = 'Export only: Graph needs the ADMX and ADML file content to import a file; the backup keeps the metadata.'; Risk = 'None'; Update = $false; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/groupPolicyUploadedDefinitionFiles'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Imported ADMX'; fileName = 'IBR-TEST - G ibrtestg.admx'; description = (Get-IbrGlobalText -Variant 'G1' -What 'ADMX file'); languageCodes = @('en-US'); targetPrefix = 'ibrtestg'; targetNamespace = 'IbrTest.Policies.G'; policyType = 'admxIngested'; revision = '1.0'; status = 'available'; uploadDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'WindowsUpdateRing'; Short = 'ring'; Mode = 'Write'; Risk = 'Medium'; RiskNote = 'Update ring with explicit values; Graph may ask for more properties on create. Assignments carry intent apply, as Graph returns it on every update ring assignment.'; Update = $true; Assign = 'Device'; AssignExtra = @{ intent = 'apply' }; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceConfigurations'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.windowsUpdateForBusinessConfiguration'; id = $id; displayName = 'IBR-TEST - G Update ring'; description = (Get-IbrGlobalText -Variant $v -What 'update ring'); roleScopeTagIds = $script:IbrGlobalTags; supportsScopeTags = $true; version = 1; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'
                        deliveryOptimizationMode = 'userDefined'; prereleaseFeatures = 'userDefined'; automaticUpdateMode = 'autoInstallAtMaintenanceTime'; microsoftUpdateServiceAllowed = $true; driversExcluded = $false; qualityUpdatesDeferralPeriodInDays = $(if ($v -eq 'G1') { 0 } else { 1 }); featureUpdatesDeferralPeriodInDays = 0; qualityUpdatesPaused = $false; featureUpdatesPaused = $false; businessReadyUpdatesOnly = 'userDefined'; skipChecksBeforeRestart = $false; featureUpdatesRollbackWindowInDays = 10; userPauseAccess = 'enabled'; userWindowsUpdateScanAccess = 'enabled'; updateNotificationLevel = 'defaultNotifications'; allowWindows11Upgrade = $false
                        installationSchedule = [ordered]@{ '@odata.type' = '#microsoft.graph.windowsUpdateActiveHoursInstall'; activeHoursStart = '08:00:00.0000000'; activeHoursEnd = '17:00:00.0000000' } } } } }
        @{ Key = 'FeatureUpdateProfile'; Short = 'feature'; Mode = 'Write'; Risk = 'Medium'; RiskNote = 'Needs Windows Enterprise licenses in the test tenant; the version must be offered.'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/windowsFeatureUpdateProfiles'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Feature update'; description = (Get-IbrGlobalText -Variant $v -What 'feature update profile'); featureUpdateVersion = 'Windows 11, version 24H2'; installFeatureUpdatesOptional = $false; installLatestWindows10OnWindows11IneligibleDevice = $false; roleScopeTagIds = $script:IbrGlobalTags; rolloutSettings = [ordered]@{ offerStartDateTimeInUTC = $null; offerEndDateTimeInUTC = $null; offerIntervalInDays = $null }; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'QualityUpdateProfile'; Short = 'expedite'; Mode = 'DryRunOnly'; Reason = 'An expedited quality update names a release that Intune offers at that time; it cannot be chosen offline, so the campaign plans it and writes nothing.'; Risk = 'High'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/windowsQualityUpdateProfiles'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Expedited update'; description = (Get-IbrGlobalText -Variant $v -What 'expedited update profile'); roleScopeTagIds = $script:IbrGlobalTags; expeditedUpdateSettings = [ordered]@{ qualityUpdateRelease = '2026-12-08T00:00:00Z'; daysUntilForcedReboot = 2 }; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'QualityUpdatePolicy'; Short = 'hotpatch'; Mode = 'Write'; Risk = 'Medium'; RiskNote = 'Hotpatch policies need eligible licenses; creation itself targets no device.'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/windowsQualityUpdatePolicies'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Hotpatch policy'; description = (Get-IbrGlobalText -Variant $v -What 'hotpatch policy'); hotpatchEnabled = ($v -eq 'G1'); roleScopeTagIds = $script:IbrGlobalTags; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'DriverUpdateProfile'; Short = 'driver'; Mode = 'Write'; Risk = 'Medium'; RiskNote = 'Driver update profiles need Windows Enterprise licenses.'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/windowsDriverUpdateProfiles'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Driver update'; description = (Get-IbrGlobalText -Variant $v -What 'driver update profile'); approvalType = 'manual'; roleScopeTagIds = $script:IbrGlobalTags; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'CompliancePolicy'; Short = 'compliance'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Windows compliance with the block action only (no notification template), so that type 12 is validated without type 15; the reference to a template is tested offline.'; Update = $true; Assign = 'DeviceFilter'; DependsOn = @()
            Build = { param($v, $id)
                # Block action only: the template id is the empty id Intune writes when no template is chosen (never a reference).
                $actions = @([ordered]@{ id = "${id}_rule"; ruleName = $null; scheduledActionConfigurations = @(
                            [ordered]@{ id = "${id}_block"; actionType = 'block'; gracePeriodHours = 0; notificationTemplateId = '00000000-0000-0000-0000-000000000000'; notificationMessageCCList = @() }) })
                @{ Collection = '/deviceManagement/deviceCompliancePolicies'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.windows10CompliancePolicy'; id = $id; displayName = 'IBR-TEST - G Compliance'; description = (Get-IbrGlobalText -Variant $v -What 'compliance policy'); roleScopeTagIds = $script:IbrGlobalTags; version = 1; passwordRequired = $false; osMinimumVersion = $(if ($v -eq 'G1') { '10.0.19045' } else { '10.0.22631' }); scheduledActionsForRule = $actions; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'SettingsCatalogCompliancePolicy'; Short = 'sccompl'; Mode = 'Write'; Risk = 'High'; RiskNote = 'Linux compliance setting definition and the scheduled actions of Settings Catalog compliance are not yet verified live.'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id)
                $policy = [ordered]@{ id = $id; name = 'IBR-TEST - G Linux compliance'; description = (Get-IbrGlobalText -Variant $v -What 'compliance policy'); platforms = 'linux'; technologies = 'linuxMdm'; settingCount = 1; creationSource = $null; roleScopeTagIds = $script:IbrGlobalTags; isAssigned = ($v -in @('G3', 'G4')); createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' }
                $setting = [ordered]@{ id = '0'; settingInstance = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance'; settingDefinitionId = 'linux_deviceencryption_required'; settingInstanceTemplateReference = $null; choiceSettingValue = [ordered]@{ value = $(if ($v -eq 'G1') { 'linux_deviceencryption_required_true' } else { 'linux_deviceencryption_required_false' }); settingValueTemplateReference = $null; children = @() } } }
                @{ Collection = '/deviceManagement/compliancePolicies'; Object = $policy; Children = @{ settings = @($setting) } } } }
        @{ Key = 'DeviceComplianceScript'; Short = 'complscript'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Same shape as the S11 compliance script (harmless detection script).'; Update = $true; Assign = $null; DependsOn = @()
            Build = { param($v, $id)
                $text = "# IBR-TEST global campaign compliance detection script. Fictitious, harmless.`r`n`$result = @{ IbrTestG = '$v' }`r`nreturn (`$result | ConvertTo-Json -Compress)`r`n"
                $object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Compliance script'; description = (Get-IbrGlobalText -Variant $v -What 'compliance script'); publisher = 'IBR-TEST'; runAsAccount = 'system'; enforceSignatureCheck = $false; runAs32Bit = ($v -ne 'G1'); roleScopeTagIds = $script:IbrGlobalTags; version = '1'; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; detectionScriptContent = (ConvertTo-IbrGlobalBase64 -Text $(if ($v -eq 'G1') { $text } else { $text.Replace("'$v'", "'changed'") })) }
                @{ Collection = '/deviceManagement/deviceComplianceScripts'; Object = $object; List = 'detectionScriptContent' } } }
        @{ Key = 'NotificationMessageTemplate'; Short = 'notify'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Same shape as the S11 template (two languages).'; Update = $true; Assign = $null; DependsOn = @()
            Build = { param($v, $id)
                $object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Notification'; description = (Get-IbrGlobalText -Variant 'G1' -What 'notification template'); defaultLocale = 'en-US'; brandingOptions = $(if ($v -eq 'G1') { 'includeCompanyLogo,includeCompanyName' } else { 'includeCompanyLogo,includeCompanyName,includeContactInformation' }); roleScopeTagIds = $script:IbrGlobalTags; lastModifiedDateTime = '2026-12-20T09:00:00Z' }
                $messages = @(
                    [ordered]@{ id = "${id}_en-US"; lastModifiedDateTime = '2026-12-20T09:00:00Z'; locale = 'en-US'; subject = $(if ($v -eq 'G1') { 'IBR-TEST G notice' } else { 'IBR-TEST G notice (changed)' }); messageTemplate = 'This is a fictitious IBR-TEST notification. No action needed.'; isDefault = $true }
                    [ordered]@{ id = "${id}_fr-FR"; lastModifiedDateTime = '2026-12-20T09:00:00Z'; locale = 'fr-FR'; subject = 'Avis IBR-TEST G'; messageTemplate = 'Notification IBR-TEST fictive. Aucune action requise.'; isDefault = $false })
                @{ Collection = '/deviceManagement/notificationMessageTemplates'; Object = $object; Children = @{ localizedNotificationMessages = $messages } } } }
        @{ Key = 'EndpointSecurityPolicy'; Short = 'esp-av'; Mode = 'Write'; Risk = 'High'; RiskNote = 'Templated policy (Microsoft Defender Antivirus): the setting carries the template references of template 804339ad-1553-4478-a742-138fb5807418_1 (read on the test tenant 2026-12-21).'; Update = $true; Assign = 'DeviceFilter'; DependsOn = @()
            Build = { param($v, $id)
                $policy = [ordered]@{ id = $id; name = 'IBR-TEST - G Defender antivirus'; description = (Get-IbrGlobalText -Variant $v -What 'endpoint security policy'); platforms = 'windows10'; technologies = 'mdm,microsoftSense'; settingCount = 1; creationSource = $null; roleScopeTagIds = $script:IbrGlobalTags; isAssigned = ($v -in @('G3', 'G4')); priorityMetaData = $null; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; templateReference = [ordered]@{ templateId = '804339ad-1553-4478-a742-138fb5807418_1'; templateFamily = 'endpointSecurityAntivirus'; templateDisplayName = 'Microsoft Defender Antivirus'; templateDisplayVersion = 'Version 1' } }
                $setting = [ordered]@{ id = '0'; settingInstance = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationChoiceSettingInstance'; settingDefinitionId = 'device_vendor_msft_policy_config_defender_allowrealtimemonitoring'; settingInstanceTemplateReference = [ordered]@{ settingInstanceTemplateId = 'f0790e28-9231-4d37-8f44-84bb47ca1b3e' }; choiceSettingValue = [ordered]@{ value = $(if ($v -eq 'G1') { 'device_vendor_msft_policy_config_defender_allowrealtimemonitoring_1' } else { 'device_vendor_msft_policy_config_defender_allowrealtimemonitoring_0' }); settingValueTemplateReference = [ordered]@{ settingValueTemplateId = '0492c452-1069-4b91-9363-93b8e006ab12'; useTemplateDefault = $false }; children = @() } } }
                @{ Collection = '/deviceManagement/configurationPolicies'; Object = $policy; Children = @{ settings = @($setting) } } } }
        @{ Key = 'EndpointSecurityIntent'; Short = 'intent'; Mode = 'BackupOnly'; Reason = 'Legacy endpoint security templates (intents) are being retired by Microsoft; a new instance needs a template still offered by the tenant. Covered by the backups; restore stays offline-tested.'; Risk = 'High'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/intents'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Legacy intent'; description = (Get-IbrGlobalText -Variant $v -What 'intent'); templateId = 'd1174162-1dd2-4976-affc-6667049ab0ae'; isAssigned = $false; isMigratingToConfigurationPolicy = $false; roleScopeTagIds = $script:IbrGlobalTags; lastModifiedDateTime = '2026-12-20T09:00:00Z' }; Children = @{ settings = @([ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementBooleanSettingInstance'; id = "${id}_s1"; definitionId = 'deviceConfiguration--windows10EndpointProtectionConfiguration_bitLockerEncryptDevice'; valueJson = 'true'; value = $true }); categories = @() } } } }
        @{ Key = 'PowerShellScript'; Short = 'ps1'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Harmless script, assigned only to IBR-TEST groups.'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceManagementScripts'; List = 'scriptContent'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G PowerShell script'; description = (Get-IbrGlobalText -Variant $v -What 'PowerShell script'); scriptContent = (ConvertTo-IbrGlobalBase64 -Text "# IBR-TEST global campaign script. Fictitious, harmless.`r`nexit 0`r`n"); runAsAccount = 'system'; enforceSignatureCheck = $false; fileName = 'IbrTestG.ps1'; runAs32Bit = ($v -ne 'G1'); roleScopeTagIds = $script:IbrGlobalTags; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'ShellScript'; Short = 'sh'; Mode = 'Write'; Risk = 'Medium'; RiskNote = 'macOS shell script; Graph may refuse it without macOS management prerequisites.'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceShellScripts'; List = 'scriptContent'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Shell script'; description = (Get-IbrGlobalText -Variant $v -What 'shell script'); scriptContent = (ConvertTo-IbrGlobalBase64 -Text "#!/bin/sh`n# IBR-TEST global campaign script. Fictitious, harmless.`nexit 0`n"); runAsAccount = 'user'; fileName = 'ibrtestg.sh'; executionFrequency = 'PT0S'; retryCount = $(if ($v -eq 'G1') { 0 } else { 1 }); blockExecutionNotifications = $true; roleScopeTagIds = $script:IbrGlobalTags; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'Remediation'; Short = 'remed'; Mode = 'Write'; Risk = 'Medium'; RiskNote = 'Remediations need eligible licenses; the assignment carries a daily schedule.'; Update = $true; Assign = 'Device'; AssignExtra = @{ runRemediationScript = $true; runSchedule = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceHealthScriptDailySchedule'; interval = 1; useUtc = $false; time = '01:00:00.0000000' } }; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceHealthScripts'; List = 'detectionScriptContent,remediationScriptContent'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Remediation'; description = (Get-IbrGlobalText -Variant $v -What 'remediation'); publisher = 'IBR-TEST'; detectionScriptContent = (ConvertTo-IbrGlobalBase64 -Text "# IBR-TEST detection. Fictitious, harmless.`r`nexit 0`r`n"); remediationScriptContent = (ConvertTo-IbrGlobalBase64 -Text "# IBR-TEST remediation. Fictitious, harmless.`r`nexit 0`r`n"); runAsAccount = 'system'; enforceSignatureCheck = $false; runAs32Bit = ($v -ne 'G1'); deviceHealthScriptType = 'deviceHealthScript'; detectionScriptParameters = @(); remediationScriptParameters = @(); isGlobalScript = $false; roleScopeTagIds = $script:IbrGlobalTags; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'CustomAttributeScript'; Short = 'attr'; Mode = 'Write'; Risk = 'Medium'; RiskNote = 'macOS custom attribute; Graph may refuse it without macOS management prerequisites.'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceCustomAttributeShellScripts'; List = 'scriptContent'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Custom attribute'; description = (Get-IbrGlobalText -Variant $v -What 'custom attribute'); customAttributeName = 'IbrTestG'; customAttributeType = 'string'; scriptContent = (ConvertTo-IbrGlobalBase64 -Text "#!/bin/sh`n# IBR-TEST custom attribute. Fictitious, harmless.`necho IBR-TEST`n"); runAsAccount = 'system'; fileName = 'ibrtestg-attribute.sh'; roleScopeTagIds = $script:IbrGlobalTags; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'AutopilotProfile'; Short = 'autopilot'; Mode = 'BackupOnly'; Reason = 'Intune refuses a hyphen in the name and the description of an Autopilot profile, and every object of this campaign is named IBR-TEST - G: the plan blocks it. Validated by its own campaign with a name without a hyphen.'; Risk = 'Medium'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/windowsAutopilotDeploymentProfiles'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.azureADWindowsAutopilotDeploymentProfile'; id = $id; displayName = 'IBR-TEST - G Autopilot'; description = (Get-IbrGlobalText -Variant $v -What 'Autopilot profile'); language = 'os-default'; deviceNameTemplate = ''; deviceType = 'windowsPc'; enableWhiteGlove = $false; extractHardwareHash = $false; roleScopeTagIds = $script:IbrGlobalTags; outOfBoxExperienceSettings = [ordered]@{ hidePrivacySettings = $true; hideEULA = $true; userType = 'standard'; deviceUsageType = 'singleUser'; skipKeyboardSelectionPage = $false; hideEscapeLink = $true }; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'AutopilotDevicePreparationPolicy'; Short = 'devprep'; Mode = 'BackupOnly'; Reason = 'Needs a device security group owned by the Intune Provisioning Client service principal; no IBR-TEST prerequisite has that owner. Covered by the backups; restore stays offline-tested.'; Risk = 'High'; Update = $true; Assign = 'User'; DependsOn = @()
            Build = { param($v, $id)
                $policy = [ordered]@{ id = $id; name = 'IBR-TEST - G Device preparation'; description = (Get-IbrGlobalText -Variant $v -What 'device preparation policy'); platforms = 'windows10'; technologies = 'enrollment'; settingCount = 1; creationSource = $null; roleScopeTagIds = $script:IbrGlobalTags; isAssigned = $false; priorityMetaData = $null; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; templateReference = [ordered]@{ templateId = '80d33118-b7b4-40d8-b15f-81be745e053f_1'; templateFamily = 'enrollmentConfiguration'; templateDisplayName = 'Windows Autopilot device preparation'; templateDisplayVersion = 'Version 1' } }
                $setting = [ordered]@{ id = '0'; settingInstance = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationSimpleSettingInstance'; settingDefinitionId = 'enrollment_autopilot_dpp_timeout'; settingInstanceTemplateReference = $null; simpleSettingValue = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationIntegerSettingValue'; value = 60; settingValueTemplateReference = $null } } }
                @{ Collection = '/deviceManagement/configurationPolicies'; Object = $policy; Children = @{ settings = @($setting) } } } }
        @{ Key = 'EnrollmentStatusPage'; Short = 'esp'; Mode = 'Write'; Risk = 'Medium'; RiskNote = 'Enrollment Status Page without tracked app; the priority is given by Intune.'; AcceptPartial = 'The engine reports Partial after setPriority: Intune shifts the priority of the other profiles (documented limitation).'; Update = $true; Assign = 'DeviceUser'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceEnrollmentConfigurations'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.windows10EnrollmentCompletionPageConfiguration'; id = $id; displayName = 'IBR-TEST - G Enrollment Status Page'; description = (Get-IbrGlobalText -Variant $v -What 'Enrollment Status Page'); priority = 1; version = 1; roleScopeTagIds = $script:IbrGlobalTags; showInstallationProgress = $true; blockDeviceSetupRetryByUser = $false; allowDeviceResetOnInstallFailure = $false; allowLogCollectionOnInstallFailure = $false; customErrorMessage = 'IBR-TEST fictitious message.'; installProgressTimeoutInMinutes = $(if ($v -eq 'G1') { 60 } else { 90 }); allowDeviceUseOnInstallFailure = $false; selectedMobileAppIds = @(); trackInstallProgressForAutopilotOnly = $false; disableUserStatusTrackingAfterFirstUser = $false; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'AppCategory'; Short = 'category'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Validated type (Partial).'; Update = $false; UpdateNote = 'The display name is the match key: a renamed category is a new object.'; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceAppManagement/mobileAppCategories'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Category'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'AppWithoutContent'; Short = 'webapp'; Mode = 'Write'; Risk = 'Low'; RiskNote = 'Web link to a Microsoft documentation page, available to IBR-TEST - Users; category of the campaign (cross-type mapping).'; Update = $true; Assign = 'User'; AssignExtra = @{ '@odata.type' = '#microsoft.graph.mobileAppAssignment'; intent = 'available'; settings = $null }; DependsOn = @('AppCategory')
            Build = { param($v, $id)
                $category = Get-IbrGlobalObjectId -MatrixId 25
                @{ Collection = '/deviceAppManagement/mobileApps'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.webApp'; id = $id; displayName = 'IBR-TEST - G Web link'; description = (Get-IbrGlobalText -Variant $v -What 'web link'); publisher = 'IBR-TEST'; appUrl = 'https://learn.microsoft.com/mem/intune/'; useManagedBrowser = $false; isFeatured = $false; roleScopeTagIds = $script:IbrGlobalTags; publishingState = 'published'; isAssigned = ($v -in @('G3', 'G4')); dependentAppCount = 0; supersedingAppCount = 0; supersededAppCount = 0; uploadState = 1; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; categories = @([ordered]@{ id = $category; displayName = 'IBR-TEST - G Category'; lastModifiedDateTime = '2026-12-20T09:00:00Z' }) }; List = 'categories'; Children = @{ relationships = @() } } } }
        @{ Key = 'AppWithContent'; Short = 'win32'; Mode = 'ExportOnly'; Reason = 'Assignments only, not written by this campaign: the app is never created, its content (package) is not in the backup.'; Risk = 'None'; Update = $false; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceAppManagement/mobileApps'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.win32LobApp'; id = $id; displayName = 'IBR-TEST - G Win32 app'; description = (Get-IbrGlobalText -Variant 'G1' -What 'Win32 app'); publisher = 'IBR-TEST'; fileName = 'ibrtestg.intunewin'; setupFilePath = 'setup.cmd'; installCommandLine = 'setup.cmd'; uninstallCommandLine = 'setup.cmd /u'; roleScopeTagIds = $script:IbrGlobalTags; publishingState = 'published'; isAssigned = $false; dependentAppCount = 0; supersedingAppCount = 0; supersededAppCount = 0; uploadState = 1; committedContentVersion = '1'; size = 1024; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; categories = @() }; List = 'categories'; Children = @{ relationships = @() } } } }
        @{ Key = 'AppStoreSynced'; Short = 'vpp'; Mode = 'ExportOnly'; Reason = 'Export only: store apps are synced by the store connection (VPP, managed Google Play), never created by Graph.'; Risk = 'None'; Update = $false; Assign = 'User'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceAppManagement/mobileApps'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.iosVppApp'; id = $id; displayName = 'IBR-TEST - G Store app'; description = (Get-IbrGlobalText -Variant 'G1' -What 'store app'); publisher = 'IBR-TEST'; bundleId = 'com.ibrtest.g'; usedLicenseCount = 0; totalLicenseCount = 0; roleScopeTagIds = $script:IbrGlobalTags; publishingState = 'published'; isAssigned = $false; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; categories = @() }; List = 'categories' } } }
        @{ Key = 'AppProtectionPolicy'; Short = 'mam'; Mode = 'Write'; Risk = 'Medium'; RiskNote = 'iOS app protection for Microsoft Outlook, assigned to IBR-TEST - Users only; the targeted apps are written by targetApps.'; Update = $true; Assign = 'User'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceAppManagement/iosManagedAppProtections'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.iosManagedAppProtection'; id = $id; displayName = 'IBR-TEST - G iOS app protection'; description = (Get-IbrGlobalText -Variant $v -What 'app protection policy'); roleScopeTagIds = $script:IbrGlobalTags; version = '1'; isAssigned = ($v -in @('G3', 'G4')); deployedAppCount = 0; periodOfflineBeforeAccessCheck = 'PT12H'; periodOnlineBeforeAccessCheck = 'PT30M'; allowedInboundDataTransferSources = 'allApps'; allowedOutboundDataTransferDestinations = 'allApps'; organizationalCredentialsRequired = $false; allowedOutboundClipboardSharingLevel = 'allApps'; dataBackupBlocked = $false; deviceComplianceRequired = $true; managedBrowserToOpenLinksRequired = $false; saveAsBlocked = $false; periodOfflineBeforeWipeIsEnforced = 'P90D'; pinRequired = $true; maximumPinRetries = 5; simplePinBlocked = $false; minimumPinLength = $(if ($v -eq 'G1') { 4 } else { 6 }); pinCharacterSet = 'numeric'; periodBeforePinReset = 'PT0S'; allowedDataStorageLocations = @(); contactSyncBlocked = $false; printBlocked = $false; fingerprintBlocked = $false; disableAppPinIfDevicePinIsSet = $false; appDataEncryptionType = 'whenDeviceLocked'; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; apps = @([ordered]@{ id = 'com.microsoft.office.outlook.ios'; version = '1'; mobileAppIdentifier = [ordered]@{ '@odata.type' = '#microsoft.graph.iosMobileAppIdentifier'; bundleId = 'com.microsoft.office.outlook' } }) }; List = 'apps' } } }
        @{ Key = 'ManagedDeviceAppConfiguration'; Short = 'devappcfg'; Mode = 'BackupOnly'; Reason = 'Targets an app of the tenant by its id: a public iOS store app is enough, no store connection is needed. This campaign has no such app; the restore has its own campaign (VALIDATION-MATRIX 6.61).'; Risk = 'High'; Update = $true; Assign = 'Device'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceAppManagement/mobileAppConfigurations'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.iosMobileAppConfiguration'; id = $id; displayName = 'IBR-TEST - G Device app configuration'; description = (Get-IbrGlobalText -Variant $v -What 'app configuration'); targetedMobileApps = @(); roleScopeTagIds = $script:IbrGlobalTags; version = 1; settings = @([ordered]@{ appConfigKey = 'IbrTestG'; appConfigKeyType = 'stringType'; appConfigKeyValue = 'fictitious' }); createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'ManagedAppConfiguration'; Short = 'appcfg'; Mode = 'Write'; Risk = 'Medium'; RiskNote = 'App configuration for Microsoft Outlook (one non-sensitive setting), assigned to IBR-TEST - Users only.'; Update = $true; Assign = 'User'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceAppManagement/targetedManagedAppConfigurations'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G App configuration'; description = (Get-IbrGlobalText -Variant $v -What 'app configuration'); roleScopeTagIds = $script:IbrGlobalTags; version = '1'; isAssigned = ($v -in @('G3', 'G4')); deployedAppCount = 0; appGroupType = 'selectedPublicApps'; customSettings = @([ordered]@{ name = 'com.microsoft.outlook.Mail.FocusedInbox'; value = $(if ($v -eq 'G1') { 'false' } else { 'true' }) }); createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; apps = @([ordered]@{ id = 'com.microsoft.office.outlook.ios'; version = '1'; mobileAppIdentifier = [ordered]@{ '@odata.type' = '#microsoft.graph.iosMobileAppIdentifier'; bundleId = 'com.microsoft.office.outlook' } }) }; List = 'apps' } } }
        @{ Key = 'WindowsInformationProtection'; Short = 'wip'; Mode = 'ExportOnly'; Reason = 'Export only: Windows Information Protection is retired by Microsoft; no new policy is written.'; Risk = 'None'; Update = $false; Assign = 'User'; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceAppManagement/windowsInformationProtectionPolicies'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.windowsInformationProtectionPolicy'; id = $id; displayName = 'IBR-TEST - G WIP'; description = (Get-IbrGlobalText -Variant 'G1' -What 'WIP policy'); enforcementLevel = 'noProtection'; enterpriseDomain = 'ibrtest.invalid'; version = '1'; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'RoleDefinition'; Short = 'role'; Mode = 'BackupOnly'; Reason = 'Backed up only: this type has its own campaign, with objects that start with IBR-TEST.'; Risk = 'None'; Update = $false; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/roleDefinitions'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Role'; description = (Get-IbrGlobalText -Variant 'G1' -What 'role'); isBuiltIn = $false; isBuiltInRoleDefinition = $false; roleScopeTagIds = $script:IbrGlobalTags; rolePermissions = @() }; Children = @{ roleAssignments = @() } } } }
        @{ Key = 'CompanyPortalBranding'; Short = 'portal'; Mode = 'BackupOnly'; Reason = 'Backed up only: this type has its own campaign, with one object that starts with IBR-TEST.'; Risk = 'None'; Update = $false; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/intuneBrandingProfiles'; Object = [ordered]@{ id = $id; profileName = 'IBR-TEST - G Company portal'; displayName = 'IBR-TEST'; profileDescription = (Get-IbrGlobalText -Variant 'G1' -What 'portal profile'); isDefaultProfile = $false; roleScopeTagIds = $script:IbrGlobalTags; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'TermsAndConditions'; Short = 'terms'; Mode = 'BackupOnly'; Reason = 'Backed up only: this type has its own campaign, with one object that starts with IBR-TEST.'; Risk = 'None'; Update = $false; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/termsAndConditions'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Terms'; description = (Get-IbrGlobalText -Variant 'G1' -What 'terms'); title = 'Fictitious terms'; bodyText = 'Fictitious text.'; acceptanceStatement = 'Fictitious.'; version = 1; roleScopeTagIds = $script:IbrGlobalTags; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'PolicySet'; Short = 'polset'; Mode = 'BackupOnly'; Reason = 'Backed up only: this type has its own campaign, with objects that start with IBR-TEST.'; Risk = 'None'; Update = $false; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceAppManagement/policySets'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Policy set'; description = (Get-IbrGlobalText -Variant 'G1' -What 'policy set'); status = 'success'; errorCode = 'noError'; roleScopeTags = $script:IbrGlobalTags; items = @(); createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'DeviceCategory'; Short = 'devcat'; Mode = 'BackupOnly'; Reason = 'Backed up only: this type has its own campaign, with one object that starts with IBR-TEST.'; Risk = 'None'; Update = $false; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceCategories'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Device category'; description = (Get-IbrGlobalText -Variant 'G1' -What 'device category'); roleScopeTagIds = $script:IbrGlobalTags } } } }
        @{ Key = 'EnrollmentRestriction'; Short = 'enrres'; Mode = 'BackupOnly'; Reason = 'Backed up only: this type has its own campaign, with one object that starts with IBR-TEST.'; Risk = 'None'; Update = $false; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceEnrollmentConfigurations'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceEnrollmentLimitConfiguration'; id = $id; displayName = 'IBR-TEST - G Device limit'; description = (Get-IbrGlobalText -Variant 'G1' -What 'device limit'); priority = 1; limit = 5; version = 1; roleScopeTagIds = $script:IbrGlobalTags; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'EnrollmentSetting'; Short = 'enrset'; Mode = 'BackupOnly'; Reason = 'Backed up only: this type has its own campaign, with objects that start with IBR-TEST.'; Risk = 'None'; Update = $false; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/deviceEnrollmentConfigurations'; Object = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceEnrollmentWindowsHelloForBusinessConfiguration'; id = $id; displayName = 'IBR-TEST - G Windows Hello'; description = (Get-IbrGlobalText -Variant 'G1' -What 'enrollment setting'); priority = 1; state = 'notConfigured'; version = 1; roleScopeTagIds = $script:IbrGlobalTags; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'TenantSetting'; Short = 'tenset'; Mode = 'BackupOnly'; Reason = 'Backed up only: this type has its own campaign, with objects that start with IBR-TEST.'; Risk = 'None'; Update = $false; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/managedDeviceCleanupRules'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Cleanup rule'; description = (Get-IbrGlobalText -Variant 'G1' -What 'cleanup rule'); deviceCleanupRulePlatformType = 'windows'; deviceInactivityBeforeRetirementInDays = 270; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
        @{ Key = 'ReusableSetting'; Short = 'reuse'; Mode = 'BackupOnly'; Reason = 'Backed up only: this type has its own campaign, with objects that start with IBR-TEST.'; Risk = 'None'; Update = $false; Assign = $null; DependsOn = @()
            Build = { param($v, $id) @{ Collection = '/deviceManagement/reusablePolicySettings'; Object = [ordered]@{ id = $id; displayName = 'IBR-TEST - G Reusable script'; description = (Get-IbrGlobalText -Variant 'G1' -What 'reusable setting'); settingDefinitionId = 'linux_customcompliance_discoveryscript_reusablesetting'; settingInstance = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationSimpleSettingInstance'; settingDefinitionId = 'linux_customcompliance_discoveryscript_reusablesetting'; simpleSettingValue = [ordered]@{ '@odata.type' = '#microsoft.graph.deviceManagementConfigurationStringSettingValue'; value = 'ZWNobyAne30n' } }; version = 1; referencingConfigurationPolicyCount = 0; createdDateTime = '2026-12-20T09:00:00Z'; lastModifiedDateTime = '2026-12-20T09:00:00Z' } } } }
    )
    if ($script:IbrGlobalDataSet -eq 'F2') {
        # Second objects: the F2 builder, scenario prefix f2<short>; the other types keep their G object (left out of the F2 campaigns).
        $f2 = @{}
        foreach ($item in @(Get-IbrGlobalF2Definition)) { if ($item.ContainsKey('Build')) { $f2[$item.Key] = $item } }
        $definitions = @(foreach ($definition in $definitions) {
                if (-not $f2.ContainsKey($definition.Key)) { $definition; continue }
                $item = $f2[$definition.Key]
                $copy = $definition.Clone()
                $copy.Short = 'f2' + $definition.Short
                $copy.Build = $item.Build
                $copy.RiskNote = 'F2 second object: ' + $item.Covers
                foreach ($name in @('AssignExtra', 'Assign')) { if ($item.ContainsKey($name)) { $copy[$name] = $item[$name] } }
                $copy
            })
    }
    return $definitions
}

function Get-IbrGlobalSyntheticRoute {
    <#
    .SYNOPSIS
        Routes of the simulated source tenant of a variant (G1 to G4): every type object, its item
        read, its assignments and its children, plus the IBR-TEST prerequisites with fictitious ids
        (scope tag, filter, groups) and the built-in scope tag Default. Read by the synthetic backup
        tool through the backup engine.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][ValidateSet('G1', 'G2', 'G3', 'G4')][string]$Variant, [Parameter(Mandatory = $true)][psobject]$Catalog)
    $p = $script:IbrGlobalPrereq
    $routes = @{}
    $add = { param([string]$Collection, $Object) $key = '/beta' + $Collection; if (-not $routes.ContainsKey($key)) { $routes[$key] = @{ value = [Collections.Generic.List[object]]::new() } }; $routes[$key].value.Add($Object) }
    foreach ($definition in @(Get-IbrGlobalTypeDefinition)) {
        $type = @($Catalog.types | Where-Object { $_.key -eq $definition.Key })[0]
        $id = Get-IbrGlobalObjectId -MatrixId ([int]$type.matrixId)
        $built = & $definition.Build $Variant $id
        $object = $built.Object
        $list = [ordered]@{}
        $omit = @(if ($built.ContainsKey('List')) { ([string]$built.List).Split(',') })
        foreach ($name in $object.Keys) { if ($name -notin $omit -or -not [bool]$type.itemRead) { $list[$name] = $object[$name] } }
        & $add $built.Collection $list
        if ([bool]$type.itemRead) { $routes['/beta' + $built.Collection + '/' + $id] = $object }
        if ($null -ne $type.assignments) {
            $extra = if ($definition.ContainsKey('AssignExtra')) { $definition.AssignExtra } else { @{} }
            $assignments = if ($definition.Assign -and $definition.Mode -eq 'Write') { @(New-IbrGlobalAssignment -Variant $Variant -ObjectId $id -Kind $definition.Assign -Extra $extra) } else { @() }
            $routes['/beta' + $built.Collection + '/' + $id + '/assignments'] = @{ value = @($assignments) }
        }
        if ($built.ContainsKey('Children')) { foreach ($suffix in @($built.Children.Keys)) { $routes['/beta' + $built.Collection + '/' + $id + '/' + $suffix] = @{ value = @($built.Children[$suffix]) } } }
    }
    # Prerequisites of the target, with fictitious source ids (mapped by name), and the built-in tag.
    & $add '/deviceManagement/roleScopeTags' ([ordered]@{ id = '0'; displayName = 'Default'; description = 'Built-in scope tag'; isBuiltIn = $true })
    & $add '/deviceManagement/roleScopeTags' ([ordered]@{ id = $p.Tag; displayName = 'IBR-TEST - Tag'; description = ''; isBuiltIn = $false })
    $routes['/beta/deviceManagement/roleScopeTags/0/assignments'] = @{ value = @() }
    $routes['/beta/deviceManagement/roleScopeTags/' + $p.Tag + '/assignments'] = @{ value = @() }
    & $add '/deviceManagement/assignmentFilters' ([ordered]@{ id = $p.Filter; displayName = 'IBR-TEST - Windows'; description = ''; platform = 'windows10AndLater'; rule = '(device.deviceName -startsWith "IBR-TEST")'; roleScopeTags = @('0'); assignmentFilterManagementType = 'devices'; createdDateTime = '2026-12-19T09:00:00Z'; lastModifiedDateTime = '2026-12-19T09:00:00Z' })
    $routes['/v1.0/groups'] = @{ value = @(
            [ordered]@{ id = $p.Devices; displayName = 'IBR-TEST - Devices'; mailNickname = 'ibr-test-devices'; securityEnabled = $true; mailEnabled = $false; groupTypes = @(); membershipRule = $null }
            [ordered]@{ id = $p.Users; displayName = 'IBR-TEST - Users'; mailNickname = 'ibr-test-users'; securityEnabled = $true; mailEnabled = $false; groupTypes = @(); membershipRule = $null }
            [ordered]@{ id = $p.Exclusion; displayName = 'IBR-TEST - Exclusion'; mailNickname = 'ibr-test-exclusion'; securityEnabled = $true; mailEnabled = $false; groupTypes = @(); membershipRule = $null }
        )
    }
    # The other endpoints of the types (for example Android and Windows app protection) are empty.
    foreach ($type in @($Catalog.types)) { foreach ($endpoint in @($type.endpoints)) { $key = '/beta' + [string]$endpoint.path; if ($routes.ContainsKey($key)) { continue }; $routes[$key] = if ($null -ne $endpoint.PSObject.Properties['singleton']) { [ordered]@{ isScheduledActionEnabled = $true } } else { @{ value = @() } } } }
    foreach ($key in @($routes.Keys)) { if ($routes[$key] -is [hashtable] -and $routes[$key].ContainsKey('value') -and $routes[$key].value -is [Collections.Generic.List[object]]) { $routes[$key] = @{ value = @($routes[$key].value) } } }
    return $routes
}

#endregion

#region Campaign

function Get-IbrGlobalTypeInfo {
    <#
    .SYNOPSIS
        Per type: definition, catalog type, source key, write collection path (/beta/...), update
        method, assignment method and the scenario name prefix (<matrix id>-<short name>).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Catalog)
    foreach ($definition in @(Get-IbrGlobalTypeDefinition)) {
        $type = @($Catalog.types | Where-Object { $_.key -eq $definition.Key })[0]
        if ($null -eq $type) { throw "The catalog has no type $($definition.Key)." }
        $id = Get-IbrGlobalObjectId -MatrixId ([int]$type.matrixId)
        $restore = $type.restore
        $collection = [string]$type.endpoints[0].path
        if ($null -ne $restore -and $restore.PSObject.Properties['createPath'] -and $restore.createPath) { $collection = [string]$restore.createPath }
        $built = & $definition.Build 'G1' $id
        $collection = [string]$built.Collection
        $assign = if ($null -ne $restore -and $restore.PSObject.Properties['assign'] -and $null -ne $restore.assign) { [string]$restore.assign.method } else { '' }
        [pscustomobject]@{
            Definition = $definition; Type = $type; Key = $definition.Key; MatrixId = [int]$type.matrixId; Id = $id; SourceKey = ('{0}|{1}' -f $definition.Key, $id)
            Name = [string]$(if ($built.Object.Contains('profileName')) { $built.Object.profileName } elseif ($built.Object.Contains('displayName')) { $built.Object.displayName } else { $built.Object.name })
            Collection = ('/beta' + $collection); UpdateMethod = $(if ($null -ne $restore -and $restore.PSObject.Properties['update']) { [string]$restore.update } else { '' })
            AssignMethod = $assign; Layer = [int]$type.restoreLayer; Prefix = ('{0:00}-{1}' -f [int]$type.matrixId, $definition.Short)
        }
    }
}

function Get-IbrGlobalWrite {
    <#
    .SYNOPSIS
        Expected writes of one scenario of one type, as the dry run lists them. {id} stands for the
        id created by the campaign (replaced by a {{targetId}} placeholder), <new id> for the id
        that the creation returns, <child id> for the id of a child item in the target.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Info, [Parameter(Mandatory = $true)][ValidateSet('Create', 'Update', 'AssignMerge', 'AssignReplace', 'UndoAssignReplace', 'UndoAssignMerge', 'UndoUpdate', 'UndoCreate')][string]$Scenario)
    $c = $Info.Collection
    $o = "$c/{id}"
    $key = $Info.Key
    $perAssignment = $Info.AssignMethod -eq 'PerAssignment'
    switch ($Scenario) {
        'Create' {
            $writes = @("POST $c")
            switch ($key) {
                'AppWithoutContent' { $writes += @("POST $c/<new id>/categories/`$ref") }
                { $_ -in @('AppProtectionPolicy', 'ManagedAppConfiguration') } { $writes += @("POST $c/<new id>/targetApps") }
                # EnrollmentStatusPage: no setPriority, Intune gives the next priority (1 on the reference tenant, as in the G backups; probe24).
                'NotificationMessageTemplate' { $writes += @("POST $c/<new id>/localizedNotificationMessages", "POST $c/<new id>/localizedNotificationMessages") }

            }
            return $writes
        }
        { $_ -in @('Update', 'UndoUpdate') } {
            $method = if ($Info.UpdateMethod -eq 'PUT') { 'PUT' } else { 'PATCH' }
            $writes = @("$method $o")
            if ($key -eq 'NotificationMessageTemplate') { $writes += @("PATCH $o/localizedNotificationMessages/<child id>") }
            if ($key -eq 'CompliancePolicy') { $writes += @("POST $o/scheduleActionsForRules") }
            if ($key -in @('AppProtectionPolicy', 'ManagedAppConfiguration')) { $writes += @("POST $o/targetApps") }
            return $writes
        }
        'AssignMerge' { if ($perAssignment) { return @("POST $o/assignments", "POST $o/assignments") }; return @("POST $o/assign") }
        'AssignReplace' { if ($perAssignment) { return @("DELETE $o/assignments/<child id>") }; return @("POST $o/assign") }
        'UndoAssignReplace' { if ($perAssignment) { return @("POST $o/assignments") }; return @("POST $o/assign") }
        'UndoAssignMerge' { if ($perAssignment) { return @("DELETE $o/assignments/<child id>", "DELETE $o/assignments/<child id>") }; return @("POST $o/assign") }
        'UndoCreate' { return @("DELETE $o") }
    }
}

function Get-IbrGlobalSideWrite {
    <#
    .SYNOPSIS
        Writes the engine sends after a creation that the change preview does not list (for
        example the category reference of an app): allowed by the campaign allow list and counted
        in the write limit of the step, never in its expected writes.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([Parameter(Mandatory = $true)][psobject]$Info, [Parameter(Mandatory = $true)][string]$Scenario)
    return @()
}

function New-IbrGlobalCampaign {
    <#
    .SYNOPSIS
        Builds the global campaign document (hashtable; ConvertTo-Json -Depth 10 writes the file).
    .PARAMETER Backups
        Paths of the synthetic backups: G1, G2, G3 and G4.
    .PARAMETER ExcludeType
        Types left out by the product owner (their reason is recorded in the plan).
    .PARAMETER PreflightOnly
        Read-only campaign: baseline backup and the preflight dry runs of every type, no write.
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][string]$Tenant,
        [Parameter(Mandatory = $true)][string]$ConfirmTenant,
        [Parameter(Mandatory = $true)][hashtable]$Backups,
        [Parameter(Mandatory = $true)][string]$PrerequisiteInventory,
        [ValidatePattern('^[A-Za-z0-9-]{1,30}$')][string]$Name = 'global',
        [string[]]$ExcludeType = @(),
        [switch]$PreflightOnly,
        [ValidateRange(0, 60)][int]$VerifyDelaySeconds = 3
    )
    foreach ($variant in @('G1', 'G2', 'G3', 'G4')) { if (-not $Backups.ContainsKey($variant) -or -not $Backups[$variant]) { throw "The synthetic backup $variant is missing." } }
    $infos = @(Get-IbrGlobalTypeInfo -Catalog $Catalog)
    $byKey = @{}; foreach ($info in $infos) { $byKey[$info.Key] = $info }
    $ExcludeType = @($ExcludeType | Where-Object { $_ })
    foreach ($key in @($ExcludeType)) { if (-not $byKey.ContainsKey($key)) { throw "Unknown type to exclude: $key" } }
    # A type whose dependency is left out is left out too.
    $excluded = [Collections.Generic.HashSet[string]]::new([string[]]@($ExcludeType))
    do {
        $added = $false
        foreach ($info in $infos) { if (-not $excluded.Contains($info.Key) -and @($info.Definition.DependsOn | Where-Object { $excluded.Contains($_) }).Count -gt 0) { [void]$excluded.Add($info.Key); $added = $true } }
    } while ($added)
    $riskOrder = @{ None = 0; Low = 1; Medium = 2; High = 3 }
    $writeTypes = @($infos | Where-Object { $_.Definition.Mode -eq 'Write' -and -not $excluded.Contains($_.Key) } | Sort-Object Layer, { $riskOrder[[string]$_.Definition.Risk] }, MatrixId)
    # Dependencies come first, whatever their risk.
    $ordered = [Collections.Generic.List[object]]::new()
    $place = $null
    $place = { param($info) if ($ordered.Contains($info)) { return }; foreach ($dependency in @($info.Definition.DependsOn)) { & $place $byKey[$dependency] }; $ordered.Add($info) }
    foreach ($info in $writeTypes) { & $place $info }

    $steps = [Collections.Generic.List[object]]::new()
    $step = { param([hashtable]$Data) $steps.Add($Data) }
    $allTypes = @($infos | ForEach-Object Key)

    # Phase 0: baseline backup of the 41 types (read only), then the preflight dry runs.
    & $step ([ordered]@{ tool = 'Backup'; scenario = '00-baseline'; phase = 'Baseline'; typeKey = ''; includeType = $allTypes; purpose = 'Baseline backup of the 41 types of the test tenant (read only), integrity checked.' })
    foreach ($info in @($infos | Where-Object { $_.Definition.Mode -in @('Write', 'DryRunOnly', 'ExportOnly') -and -not $excluded.Contains($_.Key) })) {
        $keys = @(@($info.Definition.DependsOn | ForEach-Object { $byKey[$_].SourceKey }) + $info.SourceKey)
        $actions = @(); $writes = @()
        if ($info.Definition.Mode -ne 'ExportOnly') {
            foreach ($key in @(@($info.Definition.DependsOn) + $info.Key)) { $actions += "Create:$key"; $writes += @(Get-IbrGlobalWrite -Info $byKey[$key] -Scenario Create) }
        }
        & $step ([ordered]@{ tool = 'Restore'; scenario = "$($info.Prefix)-pf"; phase = 'Preflight'; typeKey = $info.Key; backupPath = $Backups.G1; mode = 'MissingOnly'; includeKey = $keys; expectedAction = $actions; expectedBlocked = @(if ($info.Definition.Mode -eq 'ExportOnly') { "Blocked:$($info.Key)" }); expectedWrite = $writes; purpose = $(if ($info.Definition.Mode -eq 'ExportOnly') { 'Preflight: the restore of the export-only object is refused (Blocked), no write is planned.' } else { 'Preflight dry run of the creation (references, setting definitions, expected writes), before any write of the campaign.' }) })
    }
    if ($PreflightOnly) {
        # Read-only preflight of the assignments: a creation dry run from G3 maps the IBR-TEST groups,
        # filter and scope tag of the target by name (missing or ambiguous references show here).
        foreach ($info in @($infos | Where-Object { $_.Definition.Mode -eq 'Write' -and $_.Definition.Assign -and -not $excluded.Contains($_.Key) })) {
            $keys = @(@($info.Definition.DependsOn | ForEach-Object { $byKey[$_].SourceKey }) + $info.SourceKey)
            $actions = @(); $writes = @()
            foreach ($key in @(@($info.Definition.DependsOn) + $info.Key)) { $actions += "Create:$key"; $writes += @(Get-IbrGlobalWrite -Info $byKey[$key] -Scenario Create) }
            $writes += @(Get-IbrGlobalWrite -Info $info -Scenario AssignMerge | ForEach-Object { $_.Replace('{id}', '<new id>') })
            & $step ([ordered]@{ tool = 'Restore'; scenario = "$($info.Prefix)-pfa"; phase = 'Preflight'; typeKey = $info.Key; backupPath = $Backups.G3; mode = 'MissingOnly'; includeKey = $keys; expectedAction = $actions; expectedBlocked = @(); expectedWrite = $writes; purpose = 'Preflight dry run of a creation with assignments (G3): groups, filter and scope tag mapped by name in the target, no write.' })
        }
    }
    else {
        # Phase 1: per type, in dependency order.
        foreach ($info in $ordered) {
            $p = $info.Prefix; $k = $info.Key
            $created = '{{targetId:' + "$p-c" + ':' + $k + '}}'
            $resolve = { param([string[]]$Writes) @($Writes | ForEach-Object { $_.Replace('{id}', $created) }) }
            $pair = {
                param([string]$Suffix, [string]$Phase, [hashtable]$Parameters, [string]$Purpose, [string[]]$Side = @())
                & $step ([ordered]@{ tool = 'Restore'; scenario = "$p-$Suffix-dry"; phase = $Phase; typeKey = $k; purpose = "Dry run: $Purpose" } + $Parameters)
                & $step ([ordered]@{ tool = 'Restore'; scenario = "$p-$Suffix"; phase = $Phase; typeKey = $k; afterDryRun = "$p-$Suffix-dry"; execute = $true; maxWrites = @($Parameters.expectedWrite).Count + @($Side).Count; sideWrite = @($Side); purpose = $Purpose } + $Parameters)
            }
            $partial = if ($info.Definition.ContainsKey('AcceptPartial')) { [ordered]@{ acceptPartial = $true } } else { [ordered]@{} }
            & $pair 'c' 'Create' ($partial + [ordered]@{ backupPath = $Backups.G1; mode = 'MissingOnly'; includeKey = @($info.SourceKey); expectedAction = @("Create:$k"); expectedWrite = @(Get-IbrGlobalWrite -Info $info -Scenario Create) }) 'creation (G1), post-restore validation and idempotence.' @(Get-IbrGlobalSideWrite -Info $info -Scenario Create)
            if ($info.Definition.Update) {
                & $pair 'u' 'Update' ([ordered]@{ backupPath = $Backups.G2; mode = 'MissingAndUpdate'; includeKey = @($info.SourceKey); expectedAction = @("Update:$k"); expectedWrite = @(& $resolve (Get-IbrGlobalWrite -Info $info -Scenario Update)) }) 'update (G2), post-restore validation and idempotence.'
            }
            if ($info.Definition.Assign) {
                & $pair 'am' 'AssignMerge' ([ordered]@{ backupPath = $Backups.G3; mode = 'AssignmentsOnly'; assignmentMode = 'Merge'; includeKey = @($info.SourceKey); expectedAction = @("Assign:$k"); expectedWrite = @(& $resolve (Get-IbrGlobalWrite -Info $info -Scenario AssignMerge)) }) 'assignments in Merge mode (G3: include and exclusion, groups mapped by name).'
                & $pair 'ar' 'AssignReplace' ([ordered]@{ backupPath = $Backups.G4; mode = 'AssignmentsOnly'; assignmentMode = 'Replace'; includeKey = @($info.SourceKey); expectedAction = @("Assign:$k"); expectedWrite = @(& $resolve (Get-IbrGlobalWrite -Info $info -Scenario AssignReplace)) }) 'assignments in Replace mode (G4: the exclusion is removed).'
            }
            & $step ([ordered]@{ tool = 'Backup'; scenario = "$p-bk"; phase = 'RoundTrip'; typeKey = $k; includeType = @($k); expectPresent = @($info.Name); purpose = 'Backup of the type from the test tenant (read only), integrity, the campaign object is present.' })
            & $step ([ordered]@{ tool = 'Restore'; scenario = "$p-rt"; phase = 'RoundTrip'; typeKey = $k; backupPath = "{{backupPath:$p-bk}}"; mode = $(if ($info.Definition.Update) { 'MissingAndUpdate' } else { 'MissingOnly' }); includeKey = @("$k|$created"); expectedAction = @(if ($info.Definition.Update) { "Update:$k" }); expectedWrite = @(); purpose = 'Round trip: dry run of a restore from that backup to the same tenant finds the object and plans no write (NoChange).' })
        }
        # Phase 2: rollbacks, in reverse dependency order, then the read-only check.
        for ($i = $ordered.Count - 1; $i -ge 0; $i--) {
            $info = $ordered[$i]; $p = $info.Prefix; $k = $info.Key
            $created = '{{targetId:' + "$p-c" + ':' + $k + '}}'
            $resolve = { param([string[]]$Writes) @($Writes | ForEach-Object { $_.Replace('{id}', $created) }) }
            $undo = {
                param([string]$Run, [string]$Operation, [string]$Kind, [string]$Purpose)
                $parameters = [ordered]@{ runFolder = "{{runFolder:$p-$Run}}"; expectedOperation = @("${Operation}:$k"); expectedWrite = @(& $resolve (Get-IbrGlobalWrite -Info $info -Scenario $Kind)); expectedJournalSha256 = "{{journalSha256:$p-$Run}}"; verifyDelaySeconds = $VerifyDelaySeconds }
                & $step ([ordered]@{ tool = 'Rollback'; scenario = "$p-r$Run-dry"; phase = 'Rollback'; typeKey = $k; purpose = "Dry run: $Purpose" } + $parameters)
                & $step ([ordered]@{ tool = 'Rollback'; scenario = "$p-r$Run"; phase = 'Rollback'; typeKey = $k; afterDryRun = "$p-r$Run-dry"; execute = $true; maxWrites = @($parameters.expectedWrite).Count; purpose = $Purpose } + $parameters)
            }
            if ($info.Definition.Assign) {
                & $undo 'ar' 'ASSIGN' 'UndoAssignReplace' 'rollback of the Replace assignments (ROLLBACK_ASSIGN), verified.'
                & $undo 'am' 'ASSIGN' 'UndoAssignMerge' 'rollback of the Merge assignments (ROLLBACK_ASSIGN), verified.'
            }
            if ($info.Definition.Update) { & $undo 'u' 'UPDATE' 'UndoUpdate' 'rollback of the update (ROLLBACK_UPDATE), verified.' }
            & $undo 'c' 'CREATE' 'UndoCreate' 'rollback of the creation (ROLLBACK_CREATE), verified absent.'
            & $step ([ordered]@{ tool = 'Verify'; scenario = "$p-v"; phase = 'Verify'; typeKey = $k; runFolder = "{{runFolder:$p-c}}"; prerequisiteBaseline = "{{summary:$p-c-dry}}"; purpose = 'Read-only check: rollback states of the journal, object absent, prerequisites unchanged.' })
        }
        # Phase 3: final backup, compared with the baseline.
        & $step ([ordered]@{ tool = 'Backup'; scenario = '99-final'; phase = 'Final'; typeKey = ''; includeType = $allTypes; compareWith = '{{backupPath:00-baseline}}'; expectAbsentPrefix = $script:IbrGlobalPrefix; purpose = 'Final backup of the 41 types: nothing outside IBR-TEST - G changed since the baseline, no IBR-TEST - G object left.' })
    }

    $allowList = [Collections.Generic.List[object]]::new()
    foreach ($item in $steps) {
        if (-not [bool]$item['execute']) { continue }
        foreach ($write in @(@($item['expectedWrite']) + @($item['sideWrite'] | Where-Object { $_ }))) {
            $general = [regex]::Replace([string]$write, '\{\{targetId:[^}]+\}\}', '{id}')
            $method, $path = $general.Split(' ', 2)
            if (-not @($allowList | Where-Object { $_.method -eq $method -and $_.path -eq $path }).Count) { $allowList.Add([ordered]@{ method = $method; path = $path }) }
        }
    }
    $types = foreach ($info in $infos) {
        $mode = if ($excluded.Contains($info.Key)) { 'Excluded' } elseif ($PreflightOnly -and $info.Definition.Mode -eq 'Write') { 'PreflightOnly' } else { [string]$info.Definition.Mode }
        $reason = if ($excluded.Contains($info.Key)) { $(if ($info.Key -in $ExcludeType) { 'Left out by the product owner.' } else { 'A dependency is left out.' }) } elseif ($info.Definition.ContainsKey('Reason')) { [string]$info.Definition.Reason } else { '' }
        [ordered]@{
            typeKey = $info.Key; matrixId = $info.MatrixId; prefix = $info.Prefix; object = $info.Name; mode = $mode; reason = $reason
            risk = [string]$info.Definition.Risk; riskNote = $(if ($info.Definition.ContainsKey('RiskNote')) { [string]$info.Definition.RiskNote } else { '' }); acceptPartial = $(if ($info.Definition.ContainsKey('AcceptPartial')) { [string]$info.Definition.AcceptPartial } else { '' })
            update = $(if ($info.Definition.Update) { 'Yes' } else { 'No: ' + $(if ($info.Definition.ContainsKey('UpdateNote')) { $info.Definition.UpdateNote } else { 'not applicable' }) })
            assignments = $(if ($info.Definition.Assign) { [string]$info.Definition.Assign } else { 'None' }); dependsOn = @($info.Definition.DependsOn)
            supportTarget = [string]$info.Type.supportTarget; supportValidated = [string]$info.Type.supportValidated; knownLimitations = @($info.Type.knownLimitations)
        }
    }
    return [ordered]@{
        name = $(if ($PreflightOnly) { "$Name-preflight" } else { $Name }); tenant = $Tenant; confirmTenant = $ConfirmTenant; prerequisiteInventory = $PrerequisiteInventory
        namePrefix = $script:IbrGlobalPrefix; allowList = @($allowList); types = @($types); steps = @($steps)
        continueAfterDryRunProblem = [bool]$PreflightOnly
        # Write campaign: a type whose step fails stops alone (with the types depending on it) and the other types go on;
        # the rollbacks of the shared types (scope tags, filters) are kept while objects of the failed type are left.
        isolateTypeFailures = -not [bool]$PreflightOnly
        sharedTypes = @($types | Where-Object { [string]@($Catalog.types | Where-Object key -eq $_.typeKey)[0].domain -eq 'Shared' } | ForEach-Object { $_.typeKey })
    }
}

function New-IbrGlobalResumeCampaign {
    <#
    .SYNOPSIS
        Builds the interrupted and resumed restore campaign (criterion F5): per pair, a restore of
        the first objects and of a second object of another collection, stopped by the engine write
        policy at the creation POST of the second object (nothing sent after it), then resumed from its
        saved plan (only the missing object created, nothing created twice), rolled back and verified.
    .PARAMETER Pairs
        Ordered pairs: First (type keys created before the interruption) and Second (type key whose
        creation is refused). The second object must come after the first ones in the restore plan
        (a higher restore layer). Default: one pair per adapter family of the Partial types.
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][string]$Tenant,
        [Parameter(Mandatory = $true)][string]$ConfirmTenant,
        [Parameter(Mandatory = $true)][string]$Backup,
        [Parameter(Mandatory = $true)][string]$PrerequisiteInventory,
        [ValidatePattern('^[A-Za-z0-9-]{1,30}$')][string]$Name = 'resume',
        [object[]]$Pairs = @(
            @{ First = @('SettingsCatalogPolicy'); Second = 'CompliancePolicy' }
            @{ First = @('DeviceConfiguration'); Second = 'SettingsCatalogCompliancePolicy' }
            @{ First = @('DeviceComplianceScript'); Second = 'PowerShellScript' }
            @{ First = @('AppCategory', 'AppWithoutContent'); Second = 'Remediation' }
            @{ First = @('AdministrativeTemplate'); Second = 'ManagedAppConfiguration' }
            @{ First = @('CompliancePolicy'); Second = 'ManagedAppConfiguration' }
            @{ First = @('ManagedAppConfiguration'); Second = 'EnrollmentStatusPage' }
        ),
        [ValidateRange(0, 60)][int]$VerifyDelaySeconds = 3
    )
    $byKey = @{}; foreach ($info in @(Get-IbrGlobalTypeInfo -Catalog $Catalog)) { $byKey[$info.Key] = $info }
    $steps = [Collections.Generic.List[object]]::new()
    $allTypes = @($byKey.Values | Sort-Object MatrixId | ForEach-Object Key)
    $steps.Add([ordered]@{ tool = 'Backup'; scenario = '00-baseline'; phase = 'Baseline'; typeKey = ''; includeType = $allTypes; purpose = 'Baseline backup of the 41 types of the test tenant (read only), integrity checked.' })
    $number = 0
    foreach ($pair in $Pairs) {
        $number++
        $firstInfos = @(@($pair.First) | ForEach-Object { if (-not $byKey.ContainsKey($_)) { throw "Unknown type: $_" }; $byKey[$_] })
        if (-not $byKey.ContainsKey([string]$pair.Second)) { throw "Unknown type: $($pair.Second)" }
        $secondInfo = $byKey[[string]$pair.Second]
        foreach ($info in @($firstInfos + $secondInfo)) { if ($info.Definition.Mode -ne 'Write') { throw "$($info.Key) is not written by the campaigns." } }
        foreach ($info in $firstInfos) {
            if ($info.Layer -ge $secondInfo.Layer) { throw "Pair ${number}: $($secondInfo.Key) must come after $($info.Key) in the restore plan (higher restore layer)." }
            if ($info.Collection -eq $secondInfo.Collection) { throw "Pair ${number}: $($secondInfo.Key) and $($info.Key) share a collection; the write policy cannot stop between them." }
            foreach ($dependency in @($info.Definition.DependsOn)) { if ($dependency -notin @($pair.First)) { throw "Pair ${number}: $($info.Key) needs $dependency in the same pair." } }
        }
        if (@($secondInfo.Definition.DependsOn).Count -gt 0) { throw "Pair ${number}: the second object $($secondInfo.Key) has dependencies." }
        $p = 'f5-{0:00}' -f $number
        $label = '{0} then {1}' -f (@($firstInfos | ForEach-Object Key) -join ', '), $secondInfo.Key
        $firstWrites = @($firstInfos | ForEach-Object { Get-IbrGlobalWrite -Info $_ -Scenario Create })
        $secondWrites = @(Get-IbrGlobalWrite -Info $secondInfo -Scenario Create)
        $base = [ordered]@{ backupPath = $Backup; mode = 'MissingOnly'; includeKey = @(@($firstInfos | ForEach-Object SourceKey) + $secondInfo.SourceKey) }
        if (@(@($firstInfos + $secondInfo) | Where-Object { $_.Definition.ContainsKey('AcceptPartial') }).Count -gt 0) { $base['acceptPartial'] = $true }
        $interrupt = $base + [ordered]@{ expectedAction = @(@($firstInfos + $secondInfo) | ForEach-Object { "Create:$($_.Key)" }); expectedWrite = $firstWrites; expectedNotSent = $secondWrites }
        $steps.Add([ordered]@{ tool = 'Restore'; scenario = "$p-i-dry"; phase = 'Interrupt'; typeKey = $secondInfo.Key; purpose = "Dry run: interrupted restore ($label)." } + $interrupt)
        $steps.Add([ordered]@{ tool = 'Restore'; scenario = "$p-i"; phase = 'Interrupt'; typeKey = $secondInfo.Key; afterDryRun = "$p-i-dry"; execute = $true; maxWrites = $firstWrites.Count; purpose = "Interrupted restore ($label): the first objects created and validated, the creation of $($secondInfo.Key) refused by the engine write policy before it is sent." } + $interrupt)
        $resume = $base + [ordered]@{ expectedAction = @("Create:$($secondInfo.Key)"); expectedWrite = $secondWrites; resumeRunFolder = "{{runFolder:$p-i}}" }
        $steps.Add([ordered]@{ tool = 'Restore'; scenario = "$p-r-dry"; phase = 'Resume'; typeKey = $secondInfo.Key; purpose = "Dry run: resume of $p-i." } + $resume)
        $steps.Add([ordered]@{ tool = 'Restore'; scenario = "$p-r"; phase = 'Resume'; typeKey = $secondInfo.Key; afterDryRun = "$p-r-dry"; execute = $true; maxWrites = $secondWrites.Count; purpose = "Resume of $p-i from its saved plan: only $($secondInfo.Key) created, the first objects validated again and never created twice, idempotence." } + $resume)
        $undoWrites = @()
        foreach ($info in @(@($secondInfo) + @($firstInfos[($firstInfos.Count - 1)..0]))) {
            $from = if ($info.Key -eq $secondInfo.Key) { "$p-r" } else { "$p-i" }
            $undoWrites += @(Get-IbrGlobalWrite -Info $info -Scenario UndoCreate | ForEach-Object { $_.Replace('{id}', ('{{targetId:' + $from + ':' + $info.Key + '}}')) })
        }
        $undo = [ordered]@{ runFolder = "{{runFolder:$p-r}}"; expectedOperation = @(@($firstInfos + $secondInfo) | ForEach-Object { "CREATE:$($_.Key)" }); expectedWrite = $undoWrites; expectedJournalSha256 = "{{journalSha256:$p-r}}"; verifyDelaySeconds = $VerifyDelaySeconds }
        $steps.Add([ordered]@{ tool = 'Rollback'; scenario = "$p-rc-dry"; phase = 'Rollback'; typeKey = $secondInfo.Key; purpose = "Dry run: rollback of the creations of $p-i and $p-r (ROLLBACK_CREATE), verified absent." } + $undo)
        $steps.Add([ordered]@{ tool = 'Rollback'; scenario = "$p-rc"; phase = 'Rollback'; typeKey = $secondInfo.Key; afterDryRun = "$p-rc-dry"; execute = $true; maxWrites = $undoWrites.Count; purpose = "Rollback of the creations of $p-i and $p-r (ROLLBACK_CREATE), verified absent." } + $undo)
        $steps.Add([ordered]@{ tool = 'Verify'; scenario = "$p-v"; phase = 'Verify'; typeKey = $secondInfo.Key; runFolder = "{{runFolder:$p-r}}"; prerequisiteBaseline = "{{summary:$p-i-dry}}"; purpose = 'Read-only check: rollback states of the journal, objects absent, prerequisites unchanged.' })
    }
    $steps.Add([ordered]@{ tool = 'Backup'; scenario = '99-final'; phase = 'Final'; typeKey = ''; includeType = $allTypes; compareWith = '{{backupPath:00-baseline}}'; expectAbsentPrefix = $script:IbrGlobalPrefix; purpose = 'Final backup of the 41 types: nothing outside IBR-TEST - G changed since the baseline, no IBR-TEST - G object left.' })
    $allowList = [Collections.Generic.List[object]]::new()
    foreach ($item in $steps) {
        if (-not [bool]$item['execute']) { continue }
        foreach ($write in @(@($item['expectedWrite']) + @($item['expectedNotSent'] | Where-Object { $_ }))) {
            $general = [regex]::Replace([string]$write, '\{\{targetId:[^}]+\}\}', '{id}')
            $method, $path = $general.Split(' ', 2)
            if (-not @($allowList | Where-Object { $_.method -eq $method -and $_.path -eq $path }).Count) { $allowList.Add([ordered]@{ method = $method; path = $path }) }
        }
    }
    return [ordered]@{
        name = $Name; tenant = $Tenant; confirmTenant = $ConfirmTenant; prerequisiteInventory = $PrerequisiteInventory
        namePrefix = $script:IbrGlobalPrefix; allowList = @($allowList); steps = @($steps)
        continueAfterDryRunProblem = $false
        # A pair is one unit: the first failure stops the campaign (no type isolation across the pairs).
        isolateTypeFailures = $false
    }
}
function New-IbrGlobalF2Campaign {
    <#
    .SYNOPSIS
        Builds a campaign of criterion F2: the second objects of one wave (A or B, data set F2,
        backups G5 to G8) with the same scenarios as the global campaign (create, update, assignments
        merge and replace, round trip, rollbacks, verification), and optionally the revalidation of
        some G types (backups G1 to G4) in the same session, before the final backup.
    .PARAMETER Backups
        Paths of the synthetic backups G1 to G4 (needed for RevalidateType) and G5 to G8.
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][string]$Tenant,
        [Parameter(Mandatory = $true)][string]$ConfirmTenant,
        [Parameter(Mandatory = $true)][hashtable]$Backups,
        [Parameter(Mandatory = $true)][string]$PrerequisiteInventory,
        [Parameter(Mandatory = $true)][ValidateSet('A', 'B')][string]$Wave,
        [string[]]$RevalidateType = @(),
        [ValidatePattern('^[A-Za-z0-9-]{1,30}$')][string]$Name = 'f2',
        [ValidateRange(0, 60)][int]$VerifyDelaySeconds = 3
    )
    $RevalidateType = @($RevalidateType | Where-Object { $_ })
    foreach ($variant in @('G5', 'G6', 'G7', 'G8')) { if (-not $Backups.ContainsKey($variant) -or -not $Backups[$variant]) { throw "The synthetic backup $variant is missing." } }
    $previous = $script:IbrGlobalDataSet
    try {
        $script:IbrGlobalDataSet = 'G'
        $all = @(Get-IbrGlobalTypeDefinition | ForEach-Object Key)
        $script:IbrGlobalDataSet = 'F2'
        $keys = @(Get-IbrGlobalF2Definition | Where-Object { $_.Wave -eq $Wave } | ForEach-Object Key)
        # The F2 app of wave B needs the F2 category (its dependency).
        if ($Wave -eq 'B') { $keys += 'AppCategory' }
        foreach ($key in @($RevalidateType)) { if ($key -in $keys) { throw "$key is both in wave $Wave and revalidated." }; if ($key -notin $all) { throw "Unknown type to revalidate: $key" } }
        $document = New-IbrGlobalCampaign -Catalog $Catalog -Tenant $Tenant -ConfirmTenant $ConfirmTenant -Backups @{ G1 = $Backups.G5; G2 = $Backups.G6; G3 = $Backups.G7; G4 = $Backups.G8 } -PrerequisiteInventory $PrerequisiteInventory -Name $Name -ExcludeType @($all | Where-Object { $_ -notin $keys }) -VerifyDelaySeconds $VerifyDelaySeconds
        # The purposes name the G variants: here they are the backups G5 to G8.
        foreach ($item in @($document.steps)) { if ($item['purpose']) { $item['purpose'] = [regex]::Replace([string]$item['purpose'], '\bG([1-4])\b', { param($m) 'G' + ([int]$m.Groups[1].Value + 4) }) } }
        if (@($RevalidateType).Count -gt 0) {
            foreach ($variant in @('G1', 'G2', 'G3', 'G4')) { if (-not $Backups.ContainsKey($variant) -or -not $Backups[$variant]) { throw "The synthetic backup $variant is missing (revalidation)." } }
            $script:IbrGlobalDataSet = 'G'
            $g = New-IbrGlobalCampaign -Catalog $Catalog -Tenant $Tenant -ConfirmTenant $ConfirmTenant -Backups @{ G1 = $Backups.G1; G2 = $Backups.G2; G3 = $Backups.G3; G4 = $Backups.G4 } -PrerequisiteInventory $PrerequisiteInventory -Name $Name -ExcludeType @($all | Where-Object { $_ -notin $RevalidateType }) -VerifyDelaySeconds $VerifyDelaySeconds
            $final = @($document.steps | Where-Object { $_.scenario -eq '99-final' })
            $steps = @(@($document.steps | Where-Object { $_.scenario -ne '99-final' }) + @($g.steps | Where-Object { $_.scenario -notin @('00-baseline', '99-final') }) + $final)
            $seen = @{}
            foreach ($item in $steps) { if ($seen.ContainsKey([string]$item.scenario)) { throw "Scenario $($item.scenario) appears twice." }; $seen[[string]$item.scenario] = $true }
            $allow = [Collections.Generic.List[object]]::new()
            foreach ($entry in @(@($document.allowList) + @($g.allowList))) { if (-not @($allow | Where-Object { $_.method -eq $entry.method -and $_.path -eq $entry.path }).Count) { $allow.Add($entry) } }
            $types = @(foreach ($item in @($document.types)) { if ($item.typeKey -in $RevalidateType) { @($g.types | Where-Object { $_.typeKey -eq $item.typeKey })[0] } else { $item } })
            $document.steps = $steps
            $document.allowList = @($allow)
            $document.types = $types
            $document.sharedTypes = @(@($document.sharedTypes) + @($g.sharedTypes) | Select-Object -Unique)
        }
        return $document
    }
    finally { $script:IbrGlobalDataSet = $previous }
}
function Get-IbrGlobalWritePlan {
    <#
    .SYNOPSIS
        Write plan of a campaign document per type: scenarios, writes (method and path) and count.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][Collections.IDictionary]$Document)
    foreach ($type in @($Document.types)) {
        $typeSteps = @($Document.steps | Where-Object { $_.typeKey -eq $type.typeKey })
        $writes = @($typeSteps | Where-Object { [bool]$_['execute'] } | ForEach-Object { $s = $_; @($s.expectedWrite) | ForEach-Object { [pscustomobject]@{ scenario = $s.scenario; phase = $s.phase; write = ([regex]::Replace([string]$_, '\{\{targetId:[^}]+\}\}', '{id}')) } } })
        [pscustomobject]@{
            typeKey = $type.typeKey; matrixId = $type.matrixId; mode = $type.mode; risk = $type.risk; object = $type.object; steps = $typeSteps.Count
            dryRuns = @($typeSteps | Where-Object { -not [bool]$_['execute'] -and $_.tool -in @('Restore', 'Rollback') }).Count; writeCount = $writes.Count; writes = $writes
            scenarios = @($typeSteps | ForEach-Object phase | Select-Object -Unique); reason = $type.reason; riskNote = $type.riskNote
        }
    }
}

function ConvertTo-IbrGlobalPlanMarkdown {
    <#
    .SYNOPSIS
        Write plan as Markdown: summary, phases, then one section per type.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][Collections.IDictionary]$Document, [psobject]$Catalog)
    $plan = @(Get-IbrGlobalWritePlan -Document $Document)
    $lines = [Collections.Generic.List[string]]::new()
    $infoByKey = @{}
    if ($null -ne $Catalog) { foreach ($info in @(Get-IbrGlobalTypeInfo -Catalog $Catalog)) { $infoByKey[$info.Key] = $info } }
    $lines.Add("# Global campaign $($Document.name): write plan")
    $lines.Add('')
    $lines.Add(('Steps: {0}; steps that write: {1}; writes planned: {2}; dry runs: {3}. Objects named "{4}..." only; allow list: {5} method and path patterns.' -f @($Document.steps).Count, @($Document.steps | Where-Object { [bool]$_['execute'] }).Count, (@($plan | Measure-Object writeCount -Sum).Sum), (@($plan | Measure-Object dryRuns -Sum).Sum), $Document.namePrefix, @($Document.allowList).Count))
    $lines.Add('')
    $lines.Add('| # | Type | Mode | Risk | Steps | Dry runs | Writes | Scenarios |')
    $lines.Add('| --- | --- | --- | --- | --- | --- | --- | --- |')
    foreach ($row in $plan) { $lines.Add(('| {0} | {1} | {2} | {3} | {4} | {5} | {6} | {7} |' -f $row.matrixId, $row.typeKey, $row.mode, $row.risk, $row.steps, $row.dryRuns, $row.writeCount, ((@($row.scenarios) -join ', ') -replace '\|', '/'))) }
    $lines.Add('')
    $lines.Add('## Allow list')
    $lines.Add('')
    foreach ($entry in @($Document.allowList)) { $lines.Add(('- `{0} {1}`' -f $entry.method, $entry.path)) }
    $lines.Add('')
    $lines.Add('`{id}`: an id created by this campaign (any other id is refused); `<new id>`: the id the creation returns; `<child id>`: an item of a child collection of a campaign object.')
    foreach ($row in $plan) {
        $lines.Add('')
        $lines.Add(('## {0}. {1} ({2})' -f $row.matrixId, $row.typeKey, $row.mode))
        $lines.Add('')
        $lines.Add(('Object: {0}. Risk: {1}. {2}' -f $row.object, $row.risk, $row.riskNote).Trim())
        $type = @($Document.types | Where-Object { $_.typeKey -eq $row.typeKey })[0]
        $lines.Add('')
        $lines.Add(('Operations: {0}. Update: {1}. Assignments: {2}. Depends on: {3}. Maximum writes: {4}.' -f $(if (@($row.scenarios).Count) { @($row.scenarios) -join ', ' } else { 'baseline and final backups only' }), $type.update, $type.assignments, $(if (@($type.dependsOn).Count) { @($type.dependsOn) -join ', ' } else { 'none' }), $row.writeCount))
        if ($infoByKey.ContainsKey($row.typeKey)) {
            $info = $infoByKey[$row.typeKey]
            $writeScopes = @(Get-IbrRequiredWritePermission -Types @($info.Type))
            $readScopes = @(Get-IbrRequiredReadPermission -Types @($info.Type))
            $lines.Add(('Endpoint: `{0}`. Permissions: read {1}{2}.' -f $info.Collection, ($readScopes -join ', '), $(if ($row.mode -eq 'Write') { '; write ' + ($writeScopes -join ', ') } else { '' })))
            foreach ($limitation in @($info.Type.knownLimitations | Where-Object { $_ })) { $lines.Add('- Limitation: ' + $limitation) }
        }
        if ($type.acceptPartial) { $lines.Add('- Partial post-restore validation accepted: ' + $type.acceptPartial) }
        if ($row.reason) { $lines.Add(''); $lines.Add('Reason: ' + $row.reason) }
        if ($row.writeCount) {
            $lines.Add('')
            foreach ($write in @($row.writes)) { $lines.Add(('- {0} ({1}): `{2}`' -f $write.scenario, $write.phase, $write.write)) }
        }
    }
    return ($lines -join "`r`n") + "`r`n"
}

#endregion

#region Report

function Get-IbrGlobalStepCategory {
    <#
    .SYNOPSIS
        Result category of a campaign step: Backup, Restore, Compare, Validate or Rollback.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Phase, [string]$Tool = '')
    switch ($Phase) {
        { $_ -in @('Baseline', 'Final') } { return 'Backup' }
        { $_ -in @('Preflight', 'Create', 'Update', 'AssignMerge', 'AssignReplace') } { return 'Restore' }
        'RoundTrip' { if ($Tool -eq 'Backup') { return 'Backup' }; return 'Compare' }
        'Rollback' { return 'Rollback' }
        'Verify' { return 'Validate' }
        default { return 'Other' }
    }
}

function New-IbrGlobalCampaignReport {
    <#
    .SYNOPSIS
        Global report of a campaign run (campaign.json of Invoke-IbrLiveCampaign and the campaign
        document): one record per type (mode, results Backup, Restore, Compare, Validate and
        Rollback, operations succeeded, not run, blocked and not applicable, writes sent,
        post-restore validation, Microsoft Graph limitations, permissions, objects left), totals
        and the global checks. Writes types\<TypeKey>.json, campaign-report.json and
        campaign-report.md into -Folder. Never changes a support level.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][psobject]$Summary,
        [Parameter(Mandatory = $true)][Collections.IDictionary]$Document,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][string]$Folder
    )
    $rows = @($Summary.steps | ForEach-Object { if ($_ -is [Collections.IDictionary]) { [pscustomobject]$_ } else { $_ } })
    $objects = @($Summary.createdObjects)
    $passedStatus = @('Passed', 'DryRunPassed')
    $final = @($rows | Where-Object { $_.scenario -eq '99-final' })[0]
    $baseline = @($rows | Where-Object { $_.scenario -eq '00-baseline' })[0]
    $typeRecords = foreach ($type in @($Document.types)) {
        $key = [string]$type.typeKey
        $catalogType = @($Catalog.types | Where-Object { $_.key -eq $key })[0]
        $typeRows = @($rows | Where-Object { $_.typeKey -eq $key })
        $results = [ordered]@{}
        foreach ($category in @('Backup', 'Restore', 'Compare', 'Validate', 'Rollback')) {
            $inCategory = @($typeRows | Where-Object { (Get-IbrGlobalStepCategory -Phase ([string]$_.phase) -Tool ([string]$_.tool)) -eq $category })
            $status = if ($inCategory.Count -eq 0) { 'NotApplicable' } elseif (@($inCategory | Where-Object { $_.status -notin $passedStatus }).Count -eq 0) { 'Passed' } elseif (@($inCategory | Where-Object { $_.status -in @('Failed') }).Count -gt 0) { 'Failed' } elseif (@($inCategory | Where-Object { $_.status -in @('Stopped') }).Count -gt 0) { 'Stopped' } else { 'NotRun' }
            $results[$category] = [ordered]@{ status = $status; steps = $inCategory.Count; passed = @($inCategory | Where-Object { $_.status -in $passedStatus }).Count }
        }
        # The baseline and final backups cover every type.
        foreach ($shared in @($baseline, $final | Where-Object { $null -ne $_ })) {
            if ($results.Backup.status -eq 'NotApplicable') { $results.Backup = [ordered]@{ status = $(if ($shared.status -in $passedStatus) { 'Passed' } else { [string]$shared.status }); steps = 0; passed = 0 } }
            elseif ($shared.status -notin $passedStatus -and $results.Backup.status -eq 'Passed') { $results.Backup.status = [string]$shared.status }
        }
        if ($null -ne $final -and $results.Compare.status -ne 'NotApplicable' -and $final.status -notin $passedStatus) { $results.Compare.status = [string]$final.status }
        $validation = [Collections.Generic.List[object]]::new()
        foreach ($row in @($typeRows | Where-Object { $_.execute -and $_.summaryFile -and (Test-Path -LiteralPath ([string]$_.summaryFile) -PathType Leaf) })) {
            $stepSummary = Get-Content -LiteralPath ([string]$row.summaryFile) -Raw | ConvertFrom-Json
            $write = $stepSummary.PSObject.Properties['write']
            if ($null -eq $write -or $null -eq $write.Value) { continue }
            foreach ($item in @($write.Value.items)) { if ($null -ne $item -and $item.PSObject.Properties['validation'] -and $item.validation) { $validation.Add([ordered]@{ scenario = $row.scenario; validation = [string]$item.validation }) } }
        }
        $operations = [ordered]@{
            succeeded = @($typeRows | Where-Object { $_.status -in $passedStatus }).Count
            notRun = @($typeRows | Where-Object { $_.status -eq 'NotRun' }).Count
            isolated = @($typeRows | Where-Object { $_.status -eq 'Isolated' }).Count
            blocked = @($typeRows | Where-Object { $_.status -in @('Stopped', 'Failed') }).Count
            refusedAsExpected = $(if ($type.mode -eq 'ExportOnly') { @($typeRows | Where-Object { $_.phase -eq 'Preflight' -and $_.status -in $passedStatus }).Count } else { 0 })
            notApplicable = @(
                if ($type.mode -ne 'Write') { 'create, update, assignments and rollback (mode ' + $type.mode + ')' }
                elseif (-not ([string]$type.update).StartsWith('Yes')) { 'update (' + $type.update + ')' }
                if ($type.mode -eq 'Write' -and $type.assignments -eq 'None') { 'assignments (the type has none)' }
            )
        }
        $scopes = @(Get-IbrLiveScope -ReadType @($catalogType) -WriteType @(if ($type.mode -eq 'Write') { $catalogType }))
        $left = @($objects | Where-Object { $_.typeKey -eq $key -and $_.state -ne 'Deleted' })
        [ordered]@{
            typeKey = $key; matrixId = $type.matrixId; object = $type.object; mode = $type.mode; reason = $type.reason; risk = $type.risk; riskNote = $type.riskNote
            supportTarget = $type.supportTarget; supportValidated = [string]$catalogType.supportValidated
            results = $results; operations = $operations; acceptPartial = $type.acceptPartial
            postRestoreValidation = @($validation)
            writesSent = @($typeRows | ForEach-Object { @($_.sentWrites) } | Where-Object { $_ } | ForEach-Object { [regex]::Replace([string]$_, '[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}', '{id}') })
            graphLimitations = @(@($catalogType.knownLimitations) + @(if ($type.reason) { $type.reason }) | Where-Object { $_ } | Select-Object -Unique)
            permissions = $scopes
            objectsLeft = @($left | ForEach-Object { [ordered]@{ displayName = $_.displayName; delete = ('DELETE {0}/{1}' -f $_.collection, $_.id) } })
            steps = @($typeRows | ForEach-Object { [ordered]@{ scenario = $_.scenario; phase = $_.phase; tool = $_.tool; status = $_.status; problems = @($_.problems) } })
        }
    }
    $report = [ordered]@{
        campaign = $Summary.campaign; status = $Summary.status; targetTenantId = $Summary.targetTenantId; signIns = $Summary.signIns; disconnected = $Summary.disconnected
        planSha256 = $Summary.planSha256; steps = $rows.Count; stepsPassed = @($rows | Where-Object { $_.status -in $passedStatus }).Count
        writes = @($rows | ForEach-Object { @($_.sentWrites) } | Where-Object { $_ }).Count; objectsCreated = $objects.Count; objectsLeft = @($objects | Where-Object { $_.state -ne 'Deleted' }).Count
        scopes = @($Summary.scopes); problems = @($Summary.problems)
        isolatedTypes = @(@($(if ($Summary -is [Collections.IDictionary]) { if ($Summary.Contains('isolatedTypes')) { $Summary['isolatedTypes'] } } elseif ($Summary.PSObject.Properties['isolatedTypes']) { $Summary.isolatedTypes })) | Where-Object { $null -ne $_ })
        finalCompare = $(if ($null -ne $final) { [string]$final.status } else { 'NotRun' })
        supportLevels = 'Unchanged: a campaign never raises supportValidated; the product owner decides from this report.'
        types = @($typeRecords)
    }
    if (-not $PSCmdlet.ShouldProcess($Folder, 'Write the global campaign report')) { return [pscustomobject]$report }
    $typeFolder = Join-Path $Folder 'types'
    $null = New-Item -ItemType Directory -Path $typeFolder -Force
    foreach ($record in @($typeRecords)) { Set-Content -LiteralPath (Join-Path $typeFolder ($record.typeKey + '.json')) -Value (ConvertTo-Json $record -Depth 10) -Encoding utf8NoBOM }
    Set-Content -LiteralPath (Join-Path $Folder 'campaign-report.json') -Value (ConvertTo-Json $report -Depth 10) -Encoding utf8NoBOM
    Set-Content -LiteralPath (Join-Path $Folder 'campaign-report.md') -Value (ConvertTo-IbrGlobalReportMarkdown -Report $report) -Encoding utf8NoBOM -NoNewline
    return [pscustomobject]$report
}

function ConvertTo-IbrGlobalReportMarkdown {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][Collections.IDictionary]$Report)
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add("# Global campaign $($Report.campaign): report")
    $lines.Add('')
    $lines.Add(('Status {0}; steps {1}/{2} passed; writes sent {3}; objects created {4}, left {5}; sign-ins {6}; disconnected {7}; final comparison with the baseline: {8}.' -f $Report.status, $Report.stepsPassed, $Report.steps, $Report.writes, $Report.objectsCreated, $Report.objectsLeft, $Report.signIns, $Report.disconnected, $Report.finalCompare))
    $lines.Add('')
    $lines.Add('Support levels: ' + $Report.supportLevels)
    $lines.Add('')
    $lines.Add('Permissions of the session: ' + (@($Report.scopes) -join ', ') + '.')
    foreach ($problem in @($Report.problems)) { $lines.Add(''); $lines.Add('Problem: ' + $problem) }
    foreach ($isolated in @($Report.isolatedTypes | Where-Object { $null -ne $_ })) { $lines.Add(''); $lines.Add(('Isolated: {0} {1} ended {2}; not run for {3}; rollbacks kept for {4}.' -f $isolated.scenario, $isolated.typeKey, $isolated.status, (@($isolated.blocked) -join ', '), $(if (@($isolated.held).Count) { @($isolated.held) -join ', ' } else { 'none' }))) }
    $lines.Add('')
    $lines.Add('| # | Type | Mode | Backup | Restore | Compare | Validate | Rollback | Succeeded | Not run | Blocked | Writes | Left |')
    $lines.Add('| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |')
    foreach ($t in @($Report.types)) { $lines.Add(('| {0} | {1} | {2} | {3} | {4} | {5} | {6} | {7} | {8} | {9} | {10} | {11} | {12} |' -f $t.matrixId, $t.typeKey, $t.mode, $t.results.Backup.status, $t.results.Restore.status, $t.results.Compare.status, $t.results.Validate.status, $t.results.Rollback.status, $t.operations.succeeded, $t.operations.notRun, $t.operations.blocked, @($t.writesSent).Count, @($t.objectsLeft).Count)) }
    foreach ($t in @($Report.types)) {
        $lines.Add('')
        $lines.Add(('## {0}. {1} ({2}, risk {3})' -f $t.matrixId, $t.typeKey, $t.mode, $t.risk))
        $lines.Add('')
        $lines.Add(('Object: {0}. Validated level: {1} (target {2}).' -f $t.object, $t.supportValidated, $t.supportTarget))
        if (@($t.operations.notApplicable).Count) { $lines.Add('Not applicable: ' + (@($t.operations.notApplicable) -join '; ') + '.') }
        if ($t.operations.refusedAsExpected) { $lines.Add('Restore refused as expected (export only), no write.') }
        if ($t.acceptPartial) { $lines.Add('Partial post-restore validation accepted: ' + $t.acceptPartial) }
        if (@($t.postRestoreValidation).Count) { $lines.Add('Post-restore validation: ' + (@($t.postRestoreValidation | ForEach-Object { '{0} {1}' -f $_.scenario, $_.validation }) -join ', ') + '.') }
        $lines.Add('Permissions: ' + (@($t.permissions) -join ', ') + '.')
        foreach ($limitation in @($t.graphLimitations)) { $lines.Add('- Limitation: ' + $limitation) }
        foreach ($object in @($t.objectsLeft)) { $lines.Add(('- Left in the tenant: {0} (`{1}`)' -f $object.displayName, $object.delete)) }
        foreach ($step in @($t.steps | Where-Object { $_.status -notin @('Passed', 'DryRunPassed') })) { $lines.Add(('- {0}: {1}{2}' -f $step.scenario, $step.status, $(if (@($step.problems).Count) { ' (' + (@($step.problems) -join ' | ') + ')' } else { '' }))) }
    }
    return ($lines -join "`r`n") + "`r`n"
}

#endregion

Export-ModuleMember -Function @(
    'Get-IbrGlobalObjectId', 'New-IbrGlobalAssignment', 'Get-IbrGlobalTypeDefinition', 'Get-IbrGlobalSyntheticRoute', 'Get-IbrGlobalTypeInfo', 'Get-IbrGlobalWrite',
    'New-IbrGlobalCampaign', 'New-IbrGlobalResumeCampaign', 'New-IbrGlobalF2Campaign', 'Set-IbrGlobalDataSet', 'Get-IbrGlobalDataSet', 'Get-IbrGlobalF2Definition', 'Get-IbrGlobalWritePlan', 'ConvertTo-IbrGlobalPlanMarkdown', 'Get-IbrGlobalSideWrite', 'Get-IbrGlobalStepCategory', 'New-IbrGlobalCampaignReport', 'ConvertTo-IbrGlobalReportMarkdown'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCC4IW8cSNxyaEpp
# Y/reT5XNHgrl1wxNiGmEbXJ3JEPyvaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIOhDrr2gyHJFNn1/b1+NGfAPoVA+LwhXeeboLHUGp5gIMA0GCSqG
# SIb3DQEBAQUABIIBgA6zUEYWZkGtQVJylW9SAzyvXeF3viIaV7Qi8F0Z6zoBmSsh
# B+TTpPj39o7kiNc7rdvaLtHDORYoCfp9ioX96fWFyE8M0knqdL3VMz54UFX6t4c2
# /GAzfy+If815sGk+8Bq82pW/cC6CrZNvRQrmief5ojQwWseM12dlGu+wOELhi8im
# dY5SLi6rZw6nlNi/c4ti8KWe3Xb1es2MDvTnqjvDXcWehyh8TEkeIXI7tvstxFql
# BRvYgsQoRF3x04Ur99VGQQ1eqehod+2osIFdLqiMIdO0iIdzB59CxNIwZX4kpu8F
# aj1JojBuyR0EGnBSlSgcpfoca7NS1FyUFtkR+gcaJdFJIY8vD/4p9j0jA2cdVc56
# k9hzEGe1LpsOTcp3U+AvN9doJXgCOzVYd5iwpHhoixvju6KRndSW7rOTd6Hb1EEj
# JHl7Ve2QTetinScCa9r/U1KE6ojUipg+2L/VceoVv0MEpVJ5jvGTu38uGb0xppde
# cKwUf12auD9ONgvlM6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MjFaMC8GCSqGSIb3DQEJBDEiBCCu40hdwmt4CraUVU8qOd+GkRKeyBsl0yTQBGdL
# vkcgoDANBgkqhkiG9w0BAQEFAASCAgApr7wDFpyoTwGa/6P4ZdRw0WWcd6ILSFvL
# caWQ9ZoOyW3D75288+4kO1L8sgHY4EX+oRogLeXt9QvFYJF0uPPkxk9TYy0H60PC
# 5qL8MfQKWARgNoDWZbDSOmKDqdD8dcIO9Fk4519P6acBUIU8EMDy4CYyIuQ8CKJX
# csIbg1reGDQ/XPVlPmbzDSPaPWxCp1BWJVHFLvnYMLm5VBiC/g8uIhkk+8Q14qqz
# J1U43ALcBiTx3n3CJ0mjvRbh4n/MdYwpjwyh/jPsX0GKy9xG1IG2QmQYeJ7iwRAc
# QsH0rvrIr7ZzFdvzr2U6t1JV13w05LlXriflsFItmYPzu2TEuUSilUMwSJDm+PeK
# lforSuw6EajImwO0j5ZrdrpqJJGrtHIisdFS1t7TrDHKfHoeGObwRRSjQysOqsvl
# 8fx4m/sIvoVfDZ91wLOKM7HVJhOPAeh3/ECnnhjRGsHMl2eFhzl9CewYQ77noXnm
# shpYyvfUUImfcw6tvhXP7+ikWKOeeUGHkECeYfJaRB4NR8xSBpjNbXv6MgB7ed+a
# eKTr56ny6AoImZoRd3uLghTccl3HrAQwdS1hpYvOvQwYwmKq9JOZ/PV1zuRSNW4Z
# fyqn8hkj2BUmJrqezT21yvZ4m+YilyMSmnP0o/tmKSX94rj5BzXsiETnVSg35hRl
# j2e+fSvWlg==
# SIG # End signature block
