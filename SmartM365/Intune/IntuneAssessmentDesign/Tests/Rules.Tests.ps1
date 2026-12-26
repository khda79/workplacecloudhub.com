#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeDiscovery {
    $folder = Join-Path $PSScriptRoot '..\Rules'
    $rules = (Get-Content (Join-Path $folder 'SmartM365.IntuneAssessmentDesign.Rules.json') -Raw | ConvertFrom-Json).rules
    $ids = @($rules.id | ForEach-Object { @{ Id = $_ } })
}

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    $graph = '#microsoft.graph.'
    function Get-EmptySource {
        # Every type is read and empty; every platform is managed.
        $source = Get-TestFullSource
        foreach ($type in $source.types) { $type.state = 'Empty'; $type.objects = @() }
        $source.managedPlatforms = [pscustomobject]@{ 'Windows' = 10; 'iOS/iPadOS' = 10; 'macOS' = 10; 'Android' = 10 }
        return $source
    }
    function Add-Thing {
        param($Source, [string]$Type, [hashtable]$Value, [string]$To = 'All')
        $entry = Get-TestType $Source $Type
        $entry.state = 'Read'
        $target = switch ($To) { 'All' { @{ '@odata.type' = $graph + 'allDevicesAssignmentTarget' } } 'Group' { @{ '@odata.type' = $graph + 'groupAssignmentTarget'; groupId = '00000000-0000-4000-8000-000000000101' } } 'Deleted' { @{ '@odata.type' = $graph + 'groupAssignmentTarget'; groupId = '00000000-0000-4000-8000-00000000dead' } } }
        $rank = @($entry.objects).Count + 1
        $object = @{ id = "$Type-$rank"; displayName = "$Type $rank"; name = "$Type $rank"; lastModifiedDateTime = '2026-12-01T00:00:00Z'; assignments = @(if ($target) { @{ target = $target } }) }
        foreach ($name in @(((Get-IadCatalog).types | Where-Object key -EQ $Type).requiredLists)) { if (-not $object.ContainsKey($name)) { $object[$name] = @() } }
        foreach ($key in $Value.Keys) { $object[$key] = $Value[$key] }
        $entry.objects = @($entry.objects) + (Copy-IadJsonValue ([pscustomobject]$object))
    }
    function New-Choice { param([string[]]$Value) return , @($Value | ForEach-Object { @{ settingInstance = @{ settingDefinitionId = ($_ -replace '_[^_]+$', ''); choiceSettingValue = @{ value = $_; children = @() } } } }) }
    function Get-Outcome { param($Source, [string]$Rule) return (Get-TestResult (New-TestAssessment $Source $TestDrive) $Rule).result }
}

Describe 'Missing data never gives Compliant' {
    BeforeAll {
        $nothing = Get-EmptySource
        foreach ($type in $nothing.types) { $type.state = 'Denied' }
        $denied = New-TestAssessment $nothing $TestDrive
        $empty = New-TestAssessment (Get-EmptySource) $TestDrive
    }
    It '<Id>: nothing could be read' -ForEach $ids { (Get-TestResult $denied $Id).result | Should -BeIn 'NotEvaluated', 'ManualCheck' }
    It '<Id>: an empty tenant gives a clear result' -ForEach $ids { $f = Get-TestResult $empty $Id; $f.result | Should -Not -BeNullOrEmpty; @($f.reasons).Count | Should -BeGreaterThan 0 }
    It 'an empty tenant is compliant only for what must be absent' {
        @($empty.findings | Where-Object result -EQ 'Compliant' | ForEach-Object ruleId | Sort-Object) | Should -Be @('IAD-GOV-001', 'IAD-GOV-004', 'IAD-GOV-006', 'IAD-GOV-007', 'IAD-MAM-005', 'IAD-SEC-018', 'IAD-UPD-002')
    }
}

Describe 'Object rules' {
    It '<Rule> is <Expected>: <Case>' -ForEach @(
        @{ Rule = 'IAD-CMP-001'; Expected = 'Compliant'; Case = 'not compliant by default'; Type = 'TenantSetting'; Value = @{ secureByDefault = $true } }
        @{ Rule = 'IAD-CMP-001'; Expected = 'ManualCheck'; Case = 'Conditional Access is not read'; Type = 'TenantSetting'; Value = @{ secureByDefault = $false } }
        @{ Rule = 'IAD-CMP-003'; Expected = 'Compliant'; Case = 'three requirements'; Type = 'CompliancePolicy'; Value = @{ '@odata.type' = '#microsoft.graph.windows10CompliancePolicy'; activeFirewallRequired = $true; antivirusRequired = $true; antiSpywareRequired = $true } }
        @{ Rule = 'IAD-CMP-003'; Expected = 'Partial'; Case = 'one is off'; Type = 'CompliancePolicy'; Value = @{ '@odata.type' = '#microsoft.graph.windows10CompliancePolicy'; activeFirewallRequired = $true; antivirusRequired = $true; antiSpywareRequired = $false } }
        @{ Rule = 'IAD-CMP-003'; Expected = 'NotEvaluated'; Case = 'a property is missing'; Type = 'CompliancePolicy'; Value = @{ '@odata.type' = '#microsoft.graph.windows10CompliancePolicy'; activeFirewallRequired = $true; antivirusRequired = $true } }
        @{ Rule = 'IAD-CMP-006'; Expected = 'NonCompliant'; Case = 'jailbreak accepted'; Type = 'CompliancePolicy'; Value = @{ '@odata.type' = '#microsoft.graph.iosCompliancePolicy'; securityBlockJailbrokenDevices = $false } }
        @{ Rule = 'IAD-CMP-006'; Expected = 'NotApplicable'; Case = 'policy not assigned'; Type = 'CompliancePolicy'; To = 'None'; Value = @{ '@odata.type' = '#microsoft.graph.iosCompliancePolicy'; securityBlockJailbrokenDevices = $false } }
        @{ Rule = 'IAD-CMP-008'; Expected = 'NonCompliant'; Case = 'no minimum version'; Type = 'CompliancePolicy'; Value = @{ '@odata.type' = '#microsoft.graph.macOSCompliancePolicy'; osMinimumVersion = $null } }
        @{ Rule = 'IAD-CON-001'; Expected = 'NonCompliant'; Case = 'expires in 20 days'; Type = 'ApplePushCertificate'; Value = @{ expirationDateTime = '2027-01-15T09:00:00Z' } }
        @{ Rule = 'IAD-CON-001'; Expected = 'Compliant'; Case = 'expires in one year'; Type = 'ApplePushCertificate'; Value = @{ expirationDateTime = '2027-12-15T09:00:00Z' } }
        @{ Rule = 'IAD-CON-001'; Expected = 'NonCompliant'; Case = 'no date'; Type = 'ApplePushCertificate'; Value = @{ expirationDateTime = $null } }
        @{ Rule = 'IAD-CON-003'; Expected = 'Partial'; Case = 'date good, state bad'; Type = 'VppToken'; Value = @{ expirationDateTime = '2027-12-15T09:00:00Z'; state = 'invalid' } }
        @{ Rule = 'IAD-CON-005'; Expected = 'NonCompliant'; Case = 'partner does not respond'; Type = 'ThreatDefenseConnector'; Value = @{ partnerState = 'unresponsive' } }
        @{ Rule = 'IAD-CON-005'; Expected = 'NotApplicable'; Case = 'connector never set up'; Type = 'ThreatDefenseConnector'; Value = @{ partnerState = 'notSetUp' } }
        @{ Rule = 'IAD-CON-007'; Expected = 'NonCompliant'; Case = 'connector inactive'; Type = 'NdesConnector'; Value = @{ state = 'inactive' } }
        @{ Rule = 'IAD-CMP-005'; Expected = 'NotApplicable'; Case = 'connector without Windows'; Type = 'ThreatDefenseConnector'; Value = @{ partnerState = 'enabled'; windowsEnabled = $false } }
        @{ Rule = 'IAD-SEC-013'; Expected = 'NonCompliant'; Case = 'connector used, no onboarding'; Type = 'ThreatDefenseConnector'; Value = @{ partnerState = 'enabled'; windowsEnabled = $true } }
        @{ Rule = 'IAD-ENR-004'; Expected = 'NonCompliant'; Case = 'present but not assigned'; Type = 'TermsAndConditions'; To = 'None'; Value = @{ title = 'x' } }
        @{ Rule = 'IAD-ENR-004'; Expected = 'Compliant'; Case = 'one group is enough'; Type = 'TermsAndConditions'; To = 'Group'; Value = @{ title = 'x' } }
        @{ Rule = 'IAD-ENR-006'; Expected = 'NonCompliant'; Case = 'users are administrators'; Type = 'AutopilotProfile'; Value = @{ outOfBoxExperienceSetting = @{ userType = 'administrator' } } }
        @{ Rule = 'IAD-ENR-005'; Expected = 'NonCompliant'; Case = 'Autopilot without status page'; Type = 'AutopilotProfile'; Value = @{ outOfBoxExperienceSetting = @{ userType = 'standard' } } }
        @{ Rule = 'IAD-ENR-005'; Expected = 'NotApplicable'; Case = 'no Autopilot'; Type = 'TermsAndConditions'; Value = @{ title = 'x' } }
        @{ Rule = 'IAD-GOV-001'; Expected = 'NonCompliant'; Case = 'old and not assigned'; Type = 'DeviceConfiguration'; To = 'None'; Value = @{ '@odata.type' = '#microsoft.graph.windows10GeneralConfiguration'; lastModifiedDateTime = '2025-01-01T00:00:00Z' } }
        @{ Rule = 'IAD-GOV-001'; Expected = 'Compliant'; Case = 'recent and not assigned'; Type = 'DeviceConfiguration'; To = 'None'; Value = @{ '@odata.type' = '#microsoft.graph.windows10GeneralConfiguration' } }
        @{ Rule = 'IAD-GOV-004'; Expected = 'NonCompliant'; Case = 'role on all devices'; Type = 'RoleDefinition'; Value = @{ roleAssignments = @(@{ id = 'a'; displayName = 'a'; scopeType = 'allDevices'; members = @(); resourceScopes = @() }) } }
        @{ Rule = 'IAD-GOV-007'; Expected = 'NonCompliant'; Case = 'group that does not exist'; Type = 'DeviceConfiguration'; To = 'Deleted'; Value = @{ '@odata.type' = '#microsoft.graph.windows10GeneralConfiguration' } }
        @{ Rule = 'IAD-GOV-007'; Expected = 'Compliant'; Case = 'known group'; Type = 'DeviceConfiguration'; To = 'Group'; Value = @{ '@odata.type' = '#microsoft.graph.windows10GeneralConfiguration' } }
        @{ Rule = 'IAD-MAM-003'; Expected = 'NonCompliant'; Case = 'no PIN'; Type = 'AppProtectionPolicy'; Value = @{ '@odata.type' = '#microsoft.graph.androidManagedAppProtection'; pinRequired = $false } }
        @{ Rule = 'IAD-SEC-008'; Expected = 'Compliant'; Case = 'baseline'; Type = 'EndpointSecurityPolicy'; Value = @{ templateReference = @{ templateFamily = 'baseline' }; settings = @() } }
        @{ Rule = 'IAD-SEC-008'; Expected = 'NotEvaluated'; Case = 'only a policy in the old format'; Type = 'EndpointSecurityIntent'; Value = @{ settings = @() } }
        @{ Rule = 'IAD-SEC-017'; Expected = 'NonCompliant'; Case = 'enrollment profile without account'; Type = 'AppleEnrollmentToken'; Value = @{ enrollmentProfiles = @(@{ '@odata.type' = '#microsoft.graph.depMacOSEnrollmentProfile'; adminAccountUserName = '' }) } }
        @{ Rule = 'IAD-SEC-017'; Expected = 'NotApplicable'; Case = 'only an iOS profile'; Type = 'AppleEnrollmentToken'; Value = @{ enrollmentProfiles = @(@{ '@odata.type' = '#microsoft.graph.depIOSEnrollmentProfile' }) } }
        @{ Rule = 'IAD-UPD-006'; Expected = 'NonCompliant'; Case = 'support ended'; Type = 'FeatureUpdateProfile'; Value = @{ endOfSupportDate = '2026-11-01T00:00:00Z' } }
        @{ Rule = 'IAD-UPD-007'; Expected = 'Partial'; Case = 'one pause'; Type = 'WindowsUpdateRing'; Value = @{ qualityUpdatesPaused = $true; featureUpdatesPaused = $false } }
        @{ Rule = 'IAD-CFG-001'; Expected = 'NonCompliant'; Case = 'open Wi-Fi'; Type = 'DeviceConfiguration'; Value = @{ '@odata.type' = '#microsoft.graph.iosWiFiConfiguration'; wiFiSecurityType = 'open' } }
        @{ Rule = 'IAD-UPD-002'; Expected = 'NonCompliant'; Case = 'old Apple policy'; Type = 'DeviceConfiguration'; Value = @{ '@odata.type' = '#microsoft.graph.iosUpdateConfiguration' } }
    ) {
        $source = Get-EmptySource
        Add-Thing $source $Type $Value -To $(if ($To) { $To } else { 'All' })
        Get-Outcome $source $Rule | Should -Be $Expected
    }
    It 'finds a setting by the start of its name, in the settings catalog too' {
        $source = Get-EmptySource
        Add-Thing $source 'SettingsCatalogPolicy' @{ platforms = 'macOS'; settings = (New-Choice 'com.apple.extensiblesso_platformsso_authenticationmethod_1') }
        Get-Outcome $source 'IAD-CFG-002' | Should -Be 'Compliant'
    }
    It 'does not mix line-of-business and Win32 applications: a person must check' {
        $source = Get-EmptySource
        Add-Thing $source 'AutopilotProfile' @{ outOfBoxExperienceSetting = @{ userType = 'standard' } }
        Add-Thing $source 'AppWithContent' @{ '@odata.type' = '#microsoft.graph.win32LobApp' }
        Get-Outcome $source 'IAD-APP-001' | Should -Be 'Compliant'
        Add-Thing $source 'AppWithContent' @{ '@odata.type' = '#microsoft.graph.windowsMobileMSI' }
        Get-Outcome $source 'IAD-APP-001' | Should -Be 'ManualCheck'
    }
    It 'asks about personal devices when no device is enrolled' {
        $source = Get-EmptySource
        $source.managedPlatforms = [pscustomobject]@{ 'Windows' = 10 }
        Get-Outcome $source 'IAD-MAM-001' | Should -Be 'ManualCheck'
        Get-Outcome $source 'IAD-CMP-006' | Should -Be 'NotApplicable'
    }
    It 'does not call a group deleted when the groups were not read' {
        $source = Get-EmptySource; $source.groups = @()
        Add-Thing $source 'DeviceConfiguration' @{ '@odata.type' = '#microsoft.graph.windows10GeneralConfiguration' } -To Group
        Get-Outcome $source 'IAD-GOV-007' | Should -Be 'NotEvaluated'
    }
    It 'Windows Hello for Business: the tenant setting or a policy is enough' {
        $source = Get-EmptySource
        Get-Outcome $source 'IAD-SEC-007' | Should -Be 'NonCompliant'
        Add-Thing $source 'EndpointSecurityPolicy' @{ settings = (New-Choice 'device_vendor_msft_passportforwork_{tenantid}_policies_usepassportforwork_true') } -To Group
        Get-Outcome $source 'IAD-SEC-007' | Should -Be 'Compliant'
        $source = Get-EmptySource
        Add-Thing $source 'EnrollmentSetting' @{ '@odata.type' = '#microsoft.graph.deviceEnrollmentWindowsHelloForBusinessConfiguration'; state = 'enabled' }
        Get-Outcome $source 'IAD-SEC-007' | Should -Be 'Compliant'
    }
}

Describe 'Setting rules' {
    It '<Rule> is <Expected> with <Value>' -ForEach @(
        @{ Rule = 'IAD-SEC-002'; Expected = 'Compliant'; Value = 'device_vendor_msft_laps_policies_backupdirectory_1' }, @{ Rule = 'IAD-SEC-002'; Expected = 'NonCompliant'; Value = 'device_vendor_msft_laps_policies_backupdirectory_0' }
        @{ Rule = 'IAD-SEC-006'; Expected = 'Compliant'; Value = 'com.apple.mcx.filevault2_enable_0' }, @{ Rule = 'IAD-SEC-006'; Expected = 'NonCompliant'; Value = 'com.apple.mcx.filevault2_enable_1' }
        @{ Rule = 'IAD-SEC-009'; Expected = 'Compliant'; Value = 'vendor_msft_defender_configuration_tamperprotection_options_0' }, @{ Rule = 'IAD-SEC-009'; Expected = 'NonCompliant'; Value = 'vendor_msft_defender_configuration_tamperprotection_options_1' }
        @{ Rule = 'IAD-SEC-010'; Expected = 'Compliant'; Value = 'device_vendor_msft_policy_config_defender_allowcloudprotection_1' }, @{ Rule = 'IAD-SEC-010'; Expected = 'NonCompliant'; Value = 'device_vendor_msft_policy_config_defender_allowcloudprotection_0' }
        @{ Rule = 'IAD-SEC-011'; Expected = 'Compliant'; Value = 'device_vendor_msft_policy_config_defender_enablenetworkprotection_1' }, @{ Rule = 'IAD-SEC-011'; Expected = 'NonCompliant'; Value = 'device_vendor_msft_policy_config_defender_enablenetworkprotection_2' }
        @{ Rule = 'IAD-SEC-012'; Expected = 'Compliant'; Value = 'device_vendor_msft_policy_config_defender_puaprotection_1' }, @{ Rule = 'IAD-SEC-012'; Expected = 'NonCompliant'; Value = 'device_vendor_msft_policy_config_defender_puaprotection_2' }
        @{ Rule = 'IAD-SEC-014'; Expected = 'Compliant'; Value = 'com.apple.security.firewall_enablefirewall_true' }, @{ Rule = 'IAD-SEC-014'; Expected = 'NonCompliant'; Value = 'com.apple.security.firewall_enablefirewall_false' }
    ) {
        $source = Get-EmptySource
        Add-Thing $source 'EndpointSecurityPolicy' @{ settings = (New-Choice $Value) }
        Get-Outcome $source $Rule | Should -Be $Expected
    }
}

Describe 'Conflicts, urgency, grouping' {
    It 'same setting, two values, same target' {
        $source = Get-EmptySource
        Add-Thing $source 'EndpointSecurityPolicy' @{ settings = (New-Choice 'device_vendor_msft_policy_config_defender_puaprotection_1') }
        Add-Thing $source 'EndpointSecurityPolicy' @{ settings = (New-Choice 'device_vendor_msft_policy_config_defender_puaprotection_2') }
        $a = New-TestAssessment $source $TestDrive
        (Get-TestResult $a 'IAD-GOV-006').result | Should -Be 'NonCompliant'
        @($a.recommendations | Where-Object ruleId -EQ 'IAD-GOV-006').Count | Should -Be 1
    }
    It 'different groups: a person must check' {
        $source = Get-EmptySource
        Add-Thing $source 'EndpointSecurityPolicy' @{ settings = (New-Choice 'device_vendor_msft_policy_config_defender_puaprotection_1') } -To Group
        Add-Thing $source 'EndpointSecurityPolicy' @{ settings = (New-Choice 'device_vendor_msft_policy_config_defender_puaprotection_2') }
        Get-Outcome $source 'IAD-GOV-006' | Should -Be 'ManualCheck'
    }
    It 'a configuration type that was refused prevents the conclusion; another type does not' {
        $source = Get-EmptySource; (Get-TestType $source 'VppToken').state = 'Denied'
        Get-Outcome $source 'IAD-GOV-006' | Should -Be 'Compliant'
        (Get-TestType $source 'SettingsCatalogPolicy').state = 'Denied'
        Get-Outcome $source 'IAD-GOV-006' | Should -Be 'NotEvaluated'
    }
    It '<Days> days left give urgency <Urgency>' -ForEach @(@{ Days = -5; Urgency = 3 }, @{ Days = 30; Urgency = 3 }, @{ Days = 31; Urgency = 1 }, @{ Days = 60; Urgency = 1 }) {
        $source = Get-EmptySource
        Add-Thing $source 'AppleEnrollmentToken' @{ tokenExpirationDateTime = ([datetime]'2026-12-26T09:00:00Z').ToUniversalTime().AddDays($Days).ToString('yyyy-MM-ddTHH:mm:ssZ'); enrollmentProfiles = @() }
        $r = (New-TestAssessment $source $TestDrive).recommendations | Where-Object ruleId -EQ 'IAD-CON-002'
        $r.calculation.urgency | Should -Be $Urgency
        $r.priority | Should -Be $(if ($Urgency -eq 3) { 'P1' } else { 'P2' })
    }
    It 'old objects give one single recommendation' {
        $source = Get-EmptySource
        foreach ($i in 1..3) { Add-Thing $source 'DeviceConfiguration' @{ '@odata.type' = '#microsoft.graph.windows10GeneralConfiguration'; lastModifiedDateTime = '2025-01-01T00:00:00Z' } -To None }
        $r = @((New-TestAssessment $source $TestDrive).recommendations | Where-Object ruleId -EQ 'IAD-GOV-001')
        $r.Count | Should -Be 1; @($r[0].changes).Count | Should -Be 3; $r[0].priority | Should -Be 'P4'
    }
}

Describe 'Exceptions and score' {
    BeforeAll {
        $assessment = New-TestAssessment (Get-TestFullSource) $TestDrive
        function Get-Whole { param($Set) return @(Get-IadScore -Assessment $assessment -DecisionSet $Set)[0] }
    }
    BeforeEach { $set = New-IadDecisionSet $assessment.assessmentId }
    It 'an exception on a rule leaves the finding, changes the state and leaves the score' {
        $before = Get-Whole $set
        [void](Set-IadException -Assessment $assessment -DecisionSet $set -RuleId 'IAD-SEC-010' -Reason 'Other product' -Author 'A' -ExpiresOn '2099-12-31')
        $r = $assessment.recommendations | Where-Object ruleId -EQ 'IAD-SEC-010'
        Get-IadDecisionState -Recommendation $r -DecisionSet $set | Should -Be 'Excepted'
        (Get-TestResult $assessment 'IAD-SEC-010').result | Should -Be 'NonCompliant'
        $after = Get-Whole $set; $after.excepted | Should -Be 1; $after.evaluated | Should -Be ($before.evaluated - 1)
        Remove-IadException -DecisionSet $set -RuleId 'IAD-SEC-010'
        Get-IadDecisionState -Recommendation $r -DecisionSet $set | Should -Be 'None'
    }
    It 'an exception on one object does not cover the others' {
        $r = @($assessment.recommendations | Where-Object ruleId -EQ 'IAD-CMP-002')[0]
        [void](Set-IadException -Assessment $assessment -DecisionSet $set -RuleId 'IAD-CMP-002' -RecommendationId $r.recommendationId -Reason 'x' -Author 'A' -ExpiresOn '2099-12-31')
        Get-IadException -DecisionSet $set -RuleId 'IAD-CMP-002' | Should -BeNullOrEmpty
        Get-IadDecisionState -Recommendation $r -DecisionSet $set | Should -Be 'Excepted'
    }
    It 'an exception that has ended no longer counts' {
        [void](Set-IadException -Assessment $assessment -DecisionSet $set -RuleId 'IAD-SEC-010' -Reason 'x' -Author 'A' -ExpiresOn '2099-12-31')
        $set.exceptions[0].expiresOn = '2020-01-01'
        Get-IadException -DecisionSet $set -RuleId 'IAD-SEC-010' | Should -BeNullOrEmpty
    }
    It 'refuses an exception: <Case>' -ForEach @(
        @{ Case = 'no reason'; More = @{ Reason = ''; ExpiresOn = '2099-12-31' } }, @{ Case = 'no end date'; More = @{ Reason = 'x' } }, @{ Case = 'end date passed'; More = @{ Reason = 'x'; ExpiresOn = '2020-01-01' } }
        @{ Case = 'no author'; More = @{ Reason = 'x'; ExpiresOn = '2099-12-31'; Author = ' ' } }, @{ Case = 'recommendation of another rule'; More = @{ Reason = 'x'; ExpiresOn = '2099-12-31'; RecommendationId = 'R-none' } }
    ) { { Set-IadException -Assessment $assessment -DecisionSet $set -RuleId 'IAD-SEC-010' @More } | Should -Throw }
    It 'no score when more than 30 % of the weight is not evaluated' {
        $source = Get-EmptySource; foreach ($type in $source.types) { $type.state = 'Denied' }
        $a = New-TestAssessment $source $TestDrive
        $whole = @(Get-IadScore -Assessment $a -DecisionSet (New-IadDecisionSet $a.assessmentId))[0]
        $whole.score | Should -BeNullOrEmpty; $whole.notEvaluatedPercent | Should -Be 100
    }
    It 'computes the score: Critical 8, High 4, Medium 2, Low 1, Partial half' {
        $fake = [pscustomobject]@{ rules = @(foreach ($i in 1..4) { [pscustomobject]@{ id = "r$i"; origin = 'Microsoft' } }); findings = @(
                [pscustomobject]@{ ruleId = 'r1'; domain = 'A'; severity = 'Critical'; result = 'Compliant' }, [pscustomobject]@{ ruleId = 'r2'; domain = 'A'; severity = 'High'; result = 'Partial' }
                [pscustomobject]@{ ruleId = 'r3'; domain = 'A'; severity = 'Medium'; result = 'NonCompliant' }, [pscustomobject]@{ ruleId = 'r4'; domain = 'A'; severity = 'Low'; result = 'NotEvaluated' }) }
        $whole = @(Get-IadScore -Assessment $fake -DecisionSet $set)[0]
        $whole.score | Should -Be 71; $whole.notEvaluatedPercent | Should -Be 7
    }
    It 'a rule that only a person can check does not hide the score of its area' {
        $a = New-TestAssessment (Get-EmptySource) $TestDrive
        $row = @(Get-IadScore -Assessment $a -DecisionSet (New-IadDecisionSet $a.assessmentId) | Where-Object domain -EQ 'Enrollment')[0]
        $row.manual | Should -Be 1; $row.notEvaluatedPercent | Should -Be 0; $row.score | Should -Not -BeNullOrEmpty
    }
    It 'the rules of the authors never change the Microsoft score' { (Get-Whole $set).rules | Should -Be 67; @(Get-IadScore -Assessment $assessment -DecisionSet $set -Origin Field)[0].rules | Should -Be 3 }
}

Describe 'Conditional Access rules' {
    BeforeAll {
        function New-AccessPolicy {
            param([hashtable]$Change = @{}, [string[]]$Control = @('compliantDevice'), [string]$Operator = 'OR', [string]$State = 'enabled')
            $conditions = @{ clientAppTypes = @('all'); userRiskLevels = @(); applications = @{ includeApplications = @('All') }; users = @{ includeUsers = @('All') }; platforms = $null; locations = $null; devices = $null }
            foreach ($key in $Change.Keys) { $conditions[$key] = $Change[$key] }
            return @{ state = $State; conditions = $conditions; grantControls = @{ operator = $Operator; builtInControls = $Control; customAuthenticationFactors = @(); termsOfUse = @(); authenticationStrength = $null } }
        }
        function Get-AccessOutcome { param([string]$Rule, [hashtable[]]$Policy, [bool]$Secure = $false) $s = Get-EmptySource; foreach ($p in $Policy) { Add-Thing $s 'ConditionalAccessPolicy' $p 'None' }; Add-Thing $s 'TenantSetting' @{ secureByDefault = $Secure } 'None'; Get-Outcome $s $Rule }
        $mobile = @{ platforms = @{ includePlatforms = @('iOS', 'android'); excludePlatforms = @() }; applications = @{ includeApplications = @('Office365') } }
    }
    It 'IAD-CA-001: everyone, one control' { Get-AccessOutcome 'IAD-CA-001' (New-AccessPolicy) | Should -Be 'Compliant'; Get-AccessOutcome 'IAD-CA-001' (New-AccessPolicy -Control 'compliantDevice', 'domainJoinedDevice') | Should -Be 'Compliant'; Get-AccessOutcome 'IAD-CA-001' (New-AccessPolicy -Control 'compliantDevice', 'mfa' -Operator 'AND') | Should -Be 'Compliant' }
    It 'IAD-CA-001: <Case> is never compliant' -ForEach @(
        @{ Case = 'another control is enough'; Policy = { New-AccessPolicy -Control 'compliantDevice', 'mfa' } }
        @{ Case = 'some users'; Policy = { New-AccessPolicy @{ users = @{ includeUsers = @(); includeGroups = @('x') } } } }
        @{ Case = 'one resource'; Policy = { New-AccessPolicy @{ applications = @{ includeApplications = @('Office365') } } } }
        @{ Case = 'one platform'; Policy = { New-AccessPolicy @{ platforms = @{ includePlatforms = @('windows') } } } }
        @{ Case = 'a platform left out'; Policy = { New-AccessPolicy @{ platforms = @{ includePlatforms = @('all'); excludePlatforms = @('macOS') } } } }
        @{ Case = 'trusted places left out'; Policy = { New-AccessPolicy @{ locations = @{ includeLocations = @('All'); excludeLocations = @('AllTrusted') } } } }
        @{ Case = 'only at risk'; Policy = { New-AccessPolicy @{ signInRiskLevels = @('high') } } }
        @{ Case = 'browser only'; Policy = { New-AccessPolicy @{ clientAppTypes = @('browser') } } }
        @{ Case = 'a device filter'; Policy = { New-AccessPolicy @{ devices = @{ deviceFilter = @{ mode = 'exclude'; rule = 'x' } } } } }
    ) { Get-AccessOutcome 'IAD-CA-001' (& $Policy) | Should -Be 'ManualCheck' }
    It 'IAD-CA-001: no policy, report-only or off' { Get-AccessOutcome 'IAD-CA-001' @() | Should -Be 'NonCompliant'; Get-AccessOutcome 'IAD-CA-001' (New-AccessPolicy -State 'enabledForReportingButNotEnforced') | Should -Be 'NonCompliant'; Get-AccessOutcome 'IAD-CA-001' (New-AccessPolicy -State 'disabled') | Should -Be 'NonCompliant' }
    It 'IAD-CA-002: both mobile platforms, Office 365 is enough' {
        Get-AccessOutcome 'IAD-CA-002' (New-AccessPolicy $mobile -Control 'compliantApplication', 'approvedApplication') | Should -Be 'Compliant'
        Get-AccessOutcome 'IAD-CA-002' (New-AccessPolicy $mobile -Control 'approvedApplication') | Should -Be 'NonCompliant'
        Get-AccessOutcome 'IAD-CA-002' (New-AccessPolicy @{ platforms = @{ includePlatforms = @('iOS') } } -Control 'compliantApplication') | Should -Be 'ManualCheck'
        Get-AccessOutcome 'IAD-CA-002' (New-AccessPolicy $mobile -Control 'compliantApplication', 'compliantDevice') | Should -Be 'ManualCheck'
    }
    It 'IAD-CMP-001: known when Conditional Access is read' { Get-AccessOutcome 'IAD-CMP-001' (New-AccessPolicy) | Should -Be 'NonCompliant'; Get-AccessOutcome 'IAD-CMP-001' (New-AccessPolicy) $true | Should -Be 'Compliant'; Get-AccessOutcome 'IAD-CMP-001' @() | Should -Be 'ManualCheck' }
    It 'IAD-ENR-003: scope <Scope> is <Expected>' -ForEach @(@{ Scope = 'all'; Expected = 'Compliant' }, @{ Scope = 'selected'; Expected = 'Compliant' }, @{ Scope = 'none'; Expected = 'NonCompliant' }) { $s = Get-EmptySource; $s | Add-Member managedPlatforms ([pscustomobject]@{ Windows = 5 }) -Force; Add-Thing $s 'MobilityScope' @{ displayName = 'Microsoft Intune'; mobilityKind = 'MDM'; appliesTo = $Scope } 'None'; Get-Outcome $s 'IAD-ENR-003' | Should -Be $Expected }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB9XVZb9/lloF8I
# Auzw0tIX9VuqQnIRA6wHBoLadXIqCaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIH7RmDxMJlOzEBmRQPWXDtGqnASdK0k1EgeZC/gXNtYAMA0GCSqG
# SIb3DQEBAQUABIIBgJvRgBt2OrtuCgqO40tubCMQvEPF7TpO63QYgqmfNPxTNThV
# XTSDmasEGvgRSPdd4ffhLh+z7P3HjQ0zylMnP3Vuc1ShcHCw2fGoCeWyb+6s50qL
# 1sJQbXzEeLmSPBx/3RFFy/YV8DY6da+ZjLI/4CGG6ycpSJNIpylK5pkifhkg//LV
# hYFMhLuDZhckxF5NhrU8PTMFCZDY/7nz1HaR9N/5thpKjam+z5u+G0BBJ/C9jU+u
# ybAiMIay5MHeGr4+sBCuga4g4SW9cJbctSwGchthzh/Tm7NT/UPU3UhNLl1EEKuA
# NkFaUJB/D6iNeTHQrKtKaeD/R5FeGzJYPSGgK5UQvf9jfQifsLOPdBNMmgWQwol7
# aQJYM6wADCEN9HrEHVXYgqmkDFYNehH1mA+jG8ryCs1+Tb0CFeH3pRXKdCJWLe+6
# TIe3WOIC6jQb0lDNVFBA7uAvs9vuuAGRT3I8+/X6k4zMzPIq6BXnlA1R8UCxFdno
# 0d2rpVbtfWg0hNykqqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYyMDM5
# NTJaMC8GCSqGSIb3DQEJBDEiBCDz1yvWWgPGu0HKBNKV3+hIlnJFbNE/ZGrn868s
# NoRLBDANBgkqhkiG9w0BAQEFAASCAgAqEltVhUhTXftSTin4qV1Xaek6DqMKFjKZ
# WBMC7uhx2tbWe1Q3IdtCX0cjfzm+fAO9hl20fDaB0L+4z77ME8kp41HuqgeB+c3N
# B5lG2WinDSKzbfhP2RfAsRK5rAsfzhhrjM2HjaHcvbHuW/GIc8cAUYqmSPO9a5SP
# uuCcm0wxY9EsqSYCTgfc65FKuZAq4qiqEfaxf5fpFferZnzD5Wu+3KPdIoySDllo
# 8GvPDZAGJv6EbLuxluLV9cHS8Kos0Fv2a3I28faMy5SnmhhnxqiJF+xj8SyoXC8R
# OS/gtYWU79FGKmSl4HPEsP9VrbipuLXpPUV348E+iX64f35YfUeu7RXg29ywDyox
# ZZPCf3P1EJCit41gNxZDWqoWqviZSeVIrKkva862e3GXMNODQu1p3jkGqawqkRJq
# 5ZhNdLBrAXKECBcPo+DamtkqN5AsS1uLrRA96rHLwJnQc8YOPC39pkahQq7X6jL2
# pX3nAQRkGRjUGzQEWOZMr0ZKvLnZUWBRXo1CbE6fb6TBU7Uv29cdrB9v1mEnnj9W
# coMP9NBihnI1H2wx+/qhnooPFSq3juhFMwBPlVyvWxWTt8z/Oyxm3hHX3BcitkSA
# 4Jsm1s38s+ZJIrf/CfPT8VsN+rP4/ECPmkpdFghodRb4tlk5q5ci4qTPlUPXuQZu
# b5FqaFirkg==
# SIG # End signature block
