#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    function Get-Policy { param($Source, [string]$Name) return ((Get-TestType $Source 'EndpointSecurityPolicy').objects | Where-Object name -EQ $Name) }
    function Set-Everyone { param($Object) $Object.assignments = @([pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' } }) }
    function Add-FirewallPolicy {
        param($Source, [string]$Value)
        $new = Copy-IadJsonValue (Get-Policy $Source 'WIN-AV-Defender')
        $new.id = 'fw'; $new.name = 'WIN-FW'
        $new.settings = @('domain', 'private', 'public' | ForEach-Object { $id = "vendor_msft_firewall_mdmstore_${_}profile_enablefirewall"; [pscustomobject]@{ settingInstance = [pscustomobject]@{ settingDefinitionId = $id; choiceSettingValue = [pscustomobject]@{ value = "${id}_$Value"; children = @() } } } })
        (Get-TestType $Source 'EndpointSecurityPolicy').objects += $new
    }
}

Describe 'Rules and catalog files' {
    It 'are valid' { { Get-IadRuleSet } | Should -Not -Throw; (Get-IadRuleSet).Rules.Count | Should -Be 70 }
    It 'refuse <Case>' -ForEach @(
        @{ Case = 'an unknown operator'; Change = { param($r) $r.rules[1].condition.op = 'script' } }
        @{ Case = 'an unknown fact'; Change = { param($r) $r.rules[1].condition.fact = 'x' } }
        @{ Case = 'an impossible value'; Change = { param($r) $r.rules[1].condition.value = 'On' } }
        @{ Case = 'a rule without Microsoft source'; Change = { param($r) $r.rules[1].source.url = 'https://example.com' } }
        @{ Case = 'an empty French text'; Change = { param($r) $r.rules[1].title.fr = '' } }
        @{ Case = 'an id used twice'; Change = { param($r) $r.rules[1].id = $r.rules[0].id } }
        @{ Case = 'a rule that depends on an unknown one'; Change = { param($r) $r.rules[1].remediation.dependsOn = @('IAD-XXX-999') } }
        @{ Case = 'an unknown scope'; Change = { param($r) $r.rules[1].appliesWhen = [pscustomobject]@{ country = 'FR' } } }
        @{ Case = 'a type that is not read'; Change = { param($r) $r.rules[1].requires.data = @('Unknown') } }
        @{ Case = 'an unknown severity'; Change = { param($r) $r.rules[1].severity = 'Huge' } }
    ) {
        $folder = Join-Path $PSScriptRoot '..\Rules'
        $rules = Read-IadJsonFile (Join-Path $folder 'SmartM365.IntuneAssessmentDesign.Rules.json')
        $map = Read-IadJsonFile (Join-Path $folder 'SmartM365.IntuneAssessmentDesign.FactMap.json')
        $rules.rules = @($rules.rules | Sort-Object { $_.id -ne 'IAD-SCR-001' }, { $_.id -ne 'IAD-SEC-001' })
        & $Change $rules
        @(Test-IadRuleSet -Rules $rules -FactMap $map).Count | Should -BeGreaterThan 0
    }
    It 'RULES-CATALOG.md is up to date' {
        $new = Join-Path $TestDrive 'catalog.md'; & (Join-Path $PSScriptRoot '..\Tools\SmartM365-IntuneAssessmentDesign-NewRulesCatalog.ps1') -Path $new | Out-Null
        ([IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\Docs\RULES-CATALOG.md')) -replace "`r") | Should -Be ([IO.File]::ReadAllText($new) -replace "`r")
    }
    It 'every text exists in both languages' {
        $en = Get-IadLabelSet -Language en; $fr = Get-IadLabelSet -Language fr
        foreach ($key in $en.Keys) { $en[$key] | Should -Not -BeNullOrEmpty -Because $key; $fr[$key] | Should -Not -BeNullOrEmpty -Because $key }
    }
}

Describe 'Results on the Contoso collection' {
    BeforeAll { $assessment = New-TestAssessment -Source (Get-TestSource) -Folder $TestDrive }
    It '<Rule> is <Expected>' -ForEach @(
        @{ Rule = 'IAD-CMP-002'; Expected = 'Partial' }, @{ Rule = 'IAD-SEC-001'; Expected = 'Partial' }, @{ Rule = 'IAD-SEC-003'; Expected = 'Partial' }
        @{ Rule = 'IAD-SEC-004'; Expected = 'NotEvaluated' }, @{ Rule = 'IAD-SEC-005'; Expected = 'NotEvaluated' }, @{ Rule = 'IAD-SCR-001'; Expected = 'ManualCheck' }
    ) { (Get-TestResult $assessment $Rule).result | Should -Be $Expected }
    It 'a right value is not enough when another value can be in a type not read' { $f = Get-TestResult $assessment 'IAD-SEC-004'; $f.reasons.code | Should -Contain 'OtherNotRead'; $f.coverage.complete | Should -BeFalse; $f.coverage.typesNotRead | Should -Contain 'SettingsCatalogPolicy' }
    It 'keeps the ids from one run to the next' { (New-TestAssessment -Source (Get-TestSource) -Folder $TestDrive).recommendations.recommendationId | Should -Be $assessment.recommendations.recommendationId }
    It 'explains the priority' { $r = $assessment.recommendations | Where-Object ruleId -EQ 'IAD-SEC-003'; $r.priority | Should -Be 'P2'; $r.calculation.risk | Should -Be 3; $r.calculation.exposure | Should -Be 3 }
}

Describe 'Every possible result of a setting rule' {
    BeforeEach { $source = Get-TestSource }
    It 'Compliant: right value for everyone, every type read' { Set-TestEverythingElseEmpty $source; Set-Everyone (Get-Policy $source 'WIN-SEC-BitLocker'); (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SEC-001').result | Should -Be 'Compliant' }
    It 'NonCompliant: wrong value' { $p = Get-Policy $source 'WIN-SEC-BitLocker'; $p.settings[0].settingInstance.choiceSettingValue.value = 'device_vendor_msft_bitlocker_requiredeviceencryption_0'; (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SEC-001').result | Should -Be 'NonCompliant' }
    It 'NonCompliant: absent, when every other type is proved empty' {
        Set-TestEverythingElseEmpty $source
        $a = New-TestAssessment $source $TestDrive
        (Get-TestResult $a 'IAD-SEC-005').result | Should -Be 'NonCompliant'
        $r = @($a.recommendations | Where-Object ruleId -EQ 'IAD-SEC-005')
        $r.Count | Should -Be 1; $r[0].changes.Count | Should -Be 3; $r[0].priority | Should -Be 'P2'
    }
    It 'NotEvaluated: absent, but possible in a type not read' { (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SEC-005').reasons.code | Should -Contain 'MaybeElsewhere' }
    It 'an unassigned policy is not a protection' { Set-TestEverythingElseEmpty $source; (Get-Policy $source 'WIN-AV-Defender').assignments = @(); (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SEC-004').result | Should -Be 'NonCompliant' }
    It 'Partial: a second policy has another value' { Add-FirewallPolicy $source 'true'; Add-FirewallPolicy $source 'false'; (Get-TestType $source 'EndpointSecurityPolicy').objects[-1].id = 'fw2'; (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SEC-005').result | Should -Be 'Partial' }
    It 'NotEvaluated: unknown value' { Add-FirewallPolicy $source 'maybe'; (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SEC-005').result | Should -Be 'NotEvaluated' }
    It 'NotApplicable: no Windows device' { $source.managedPlatforms.Windows = 0; (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SEC-001').result | Should -Be 'NotApplicable' }
    It 'NotEvaluated: type <State>' -ForEach @(@{ State = 'Denied' }, @{ State = 'Failed' }, @{ State = 'NotRequested' }, @{ State = 'NotInSource' }) {
        $t = Get-TestType $source 'EndpointSecurityPolicy'; $t.state = $State; $t.objects = @()
        $a = New-TestAssessment $source $TestDrive
        foreach ($rule in 'IAD-SEC-001', 'IAD-SEC-003', 'IAD-SEC-004', 'IAD-SEC-005') { (Get-TestResult $a $rule).result | Should -Be 'NotEvaluated' }
    }
    It 'NotEvaluated on real data while the technical names are provisional' {
        $source.fictitious = $false
        $set = Get-IadRuleSet; foreach ($fact in $set.Facts) { $fact.status = 'Provisional' }
        $a = New-IadAssessment (New-TestCollection $source $TestDrive) $set
        foreach ($rule in 'IAD-SEC-001', 'IAD-SEC-003', 'IAD-SEC-004', 'IAD-SEC-005') { (Get-TestResult $a $rule).reasons.code | Should -Contain 'ProvisionalMapping' }
    }
}

Describe 'Compliance and script rules' {
    BeforeEach { $source = Get-TestSource }
    It 'compliance: Compliant when each platform is covered' { Set-Everyone ((Get-TestType $source 'CompliancePolicy').objects[1]); (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-CMP-002').result | Should -Be 'Compliant' }
    It 'compliance: NotEvaluated when the platforms are not known' { Set-Everyone ((Get-TestType $source 'CompliancePolicy').objects[1]); $source.managedPlatforms = $null; (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-CMP-002').result | Should -Be 'NotEvaluated' }
    It 'compliance: NonCompliant when nothing is assigned anywhere' { Set-TestEverythingElseEmpty $source; foreach ($o in (Get-TestType $source 'CompliancePolicy').objects) { $o.assignments = @() }; (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-CMP-002').result | Should -Be 'NonCompliant' }
    It 'compliance: NotApplicable without any device' { foreach ($p in $source.managedPlatforms.PSObject.Properties) { $p.Value = 0 }; (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-CMP-002').result | Should -Be 'NotApplicable' }
    It 'compliance: an unknown policy type is never Compliant' { Set-Everyone ((Get-TestType $source 'CompliancePolicy').objects[1]); (Get-TestType $source 'CompliancePolicy').objects[2].'@odata.type' = '#microsoft.graph.newCompliancePolicy'; (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-CMP-002').result | Should -Be 'NotEvaluated' }
    It 'scripts: Compliant without sign' { $t = Get-TestType $source 'PowerShellScript'; $t.objects = @($t.objects[0]); (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SCR-001').result | Should -Be 'Compliant' }
    It 'scripts: NotApplicable without script' { $t = Get-TestType $source 'PowerShellScript'; $t.objects = @(); $t.state = 'Empty'; (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SCR-001').result | Should -Be 'NotApplicable' }
    It 'scripts: NotEvaluated when a content was not read' { $t = Get-TestType $source 'PowerShellScript'; $t.objects = @($t.objects[0]); $t.objects[0].scriptContent = $null; (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SCR-001').result | Should -Be 'NotEvaluated' }
}

Describe 'Priority' {
    It 'R<R> E<E> U<U> gives <P>' -ForEach @(
        @{ R = 4; E = 3; U = 0; P = 'P1' }, @{ R = 4; E = 2; U = 0; P = 'P1' }, @{ R = 4; E = 1; U = 0; P = 'P2' }, @{ R = 4; E = 0; U = 0; P = 'P2' }
        @{ R = 3; E = 2; U = 0; P = 'P2' }, @{ R = 3; E = 1; U = 0; P = 'P3' }, @{ R = 2; E = 3; U = 0; P = 'P3' }, @{ R = 1; E = 3; U = 0; P = 'P4' }, @{ R = 3; E = 0; U = 3; P = 'P1' }
    ) { Get-IadPriority -Risk $R -Exposure $E -Urgency $U -ServiceUsed | Should -Be $P }
    It 'an expired Apple certificate is P1 with Apple devices, P2 when no Apple device is managed' {
        foreach ($case in @(@{ Count = 5; Priority = 'P1'; Exposure = 3 }, @{ Count = 0; Priority = 'P2'; Exposure = 0 })) {
            $source = Get-TestFullSource
            foreach ($name in 'iOS/iPadOS', 'macOS') { if ($source.managedPlatforms.PSObject.Properties[$name]) { $source.managedPlatforms.$name = $case.Count } }
            (Get-TestType $source 'ApplePushCertificate').objects[0].expirationDateTime = '2020-01-01T00:00:00Z'
            $folder = Join-Path $TestDrive ('apple' + $case.Count); [void](New-IadCollection -Source $source -Path $folder)
            $item = (New-IadAssessment (Read-IadCollection $folder) (Get-IadRuleSet)).recommendations | Where-Object ruleId -EQ 'IAD-CON-001'
            $item.priority | Should -Be $case.Priority; $item.calculation.exposure | Should -Be $case.Exposure
        }
    }
}

Describe 'Decisions' {
    BeforeEach { $source = Get-TestSource; $assessment = New-TestAssessment $source $TestDrive; $set = New-IadDecisionSet -AssessmentId $assessment.assessmentId; $first = $assessment.recommendations | Where-Object ruleId -EQ 'IAD-SEC-003' }
    It 'needs a reason to <_>' -ForEach 'Rejected', 'Deferred' { { Set-IadDecision $assessment $set $first.recommendationId $_ -Author Demo } | Should -Throw '*reason*' }
    It 'refuses an unknown recommendation or a wrong date' { { Set-IadDecision $assessment $set 'R-0' Accepted -Author Demo } | Should -Throw; { Set-IadDecision $assessment $set $first.recommendationId Accepted -Author Demo -DueDate '15/02/2027' } | Should -Throw }
    It 'keeps the history' { [void](Set-IadDecision $assessment $set $first.recommendationId Accepted -Author Demo); [void](Set-IadDecision $assessment $set $first.recommendationId Rejected -Reason x -Author Demo); $set.decisions.Count | Should -Be 1; $set.decisions[0].history[0].decision | Should -Be 'Accepted' }
    It 'is kept for a new assessment, and to review when the evidence changes' {
        [void](Set-IadDecision $assessment $set $first.recommendationId Accepted -Author Demo)
        $same = New-TestAssessment $source $TestDrive
        Get-IadDecisionState ($same.recommendations | Where-Object ruleId -EQ 'IAD-SEC-003') (Copy-IadDecision $same $assessment $set) | Should -Be 'Accepted'
        $item = (Get-Policy $source 'WIN-ASR-Baseline').settings[0].settingInstance.groupSettingCollectionValue[0].children[0]
        $item.choiceSettingValue.value = $item.choiceSettingValue.value -replace 'audit$', 'off'
        $changed = New-TestAssessment $source $TestDrive
        Get-IadDecisionState ($changed.recommendations | Where-Object ruleId -EQ 'IAD-SEC-003') (Copy-IadDecision $changed $assessment $set) | Should -Be 'ToReview'
    }
    It 'a recommendation that comes back after a refused type finds its decision and its priority again' {
        [void](Set-IadDecision $assessment $set $first.recommendationId Accepted -Author Demo); Set-IadPriorityChoice $assessment $set $first.recommendationId P4 -Reason x -Author Demo
        $broken = Copy-IadJsonValue $source; foreach ($type in $broken.types) { if ($type.key -in 'EndpointSecurityPolicy', 'DeviceConfiguration') { $type.state = 'Denied'; $type.objects = @() } }
        $partial = New-TestAssessment $broken $TestDrive; @($partial.recommendations.ruleId) | Should -Not -Contain 'IAD-SEC-003'
        $kept = Copy-IadDecision $partial $assessment $set
        ConvertTo-IadJson (New-IadDesignDocument $partial $kept Target en -Draft) | Should -Not -BeNullOrEmpty; @(New-IadChangeWorkbook $partial $kept en).Count | Should -BeGreaterThan 0
        $back = Copy-IadDecision (New-TestAssessment $source $TestDrive) $partial $kept
        Get-IadDecisionState $first $back | Should -Be 'Accepted'; $back.priorities.Count | Should -Be 1
    }
    It 'is refused for another tenant' { $source.tenant.id = 'other'; { Copy-IadDecision (New-TestAssessment $source $TestDrive) $assessment $set } | Should -Throw '*another tenant*' }
}

Describe 'Priority chosen by a person, and order' {
    BeforeAll { $a = New-TestAssessment (Get-TestFullSource) $TestDrive; $r = @($a.recommendations)[0] }
    BeforeEach { $set = New-IadDecisionSet $a.assessmentId }
    It 'needs a reason and an author' {
        { Set-IadPriorityChoice $a $set $r.recommendationId P4 } | Should -Throw '*reason*'
        { Set-IadPriorityChoice $a $set $r.recommendationId P4 -Reason x -Author ' ' } | Should -Throw '*author*'
        { Set-IadPriorityChoice $a $set 'R-0' P4 -Reason x } | Should -Throw 'Unknown*'
    }
    It 'changes the order and keeps the calculated priority; the assessment does not change' {
        Set-IadPriorityChoice $a $set $r.recommendationId P4 -Reason 'After the move' -Author Demo
        $ranked = @(Get-IadRankedRecommendation -Assessment $a -DecisionSet $set); $new = $ranked | Where-Object recommendationId -EQ $r.recommendationId
        $new.priority | Should -Be 'P4'; $new.calculatedPriority | Should -Be 'P1'; $new.order | Should -BeGreaterThan 1; $r.priority | Should -Be 'P1'
        @($ranked.order) | Should -Be @(1..$ranked.Count)
        @(New-IadChangeWorkbook $a $set en)[0].Rows | ForEach-Object { $_[24] } | Where-Object { $_ } | Should -Match 'Priority P4 chosen by Demo; the tool calculated P1. Reason: After the move'
        [void](Set-IadDecision $a $set $r.recommendationId Accepted -Author Demo)
        ConvertTo-IadJson (New-IadDesignDocument $a $set Target en -Draft) | Should -Match 'the tool calculated P1'
    }
    It 'goes back to the calculated priority when asked, or when the evidence changed' {
        Set-IadPriorityChoice $a $set $r.recommendationId P4 -Reason x -Author Demo; Set-IadPriorityChoice $a $set $r.recommendationId Calculated
        $set.priorities.Count | Should -Be 0
        Set-IadPriorityChoice $a $set $r.recommendationId P4 -Reason x -Author Demo; $set.priorities[0].evidenceHash = 'other'
        @(Get-IadRankedRecommendation $a $set)[0].priority | Should -Be 'P1'
    }
    It 'is kept by the next assessment, and a file without priorities still works' {
        Set-IadPriorityChoice $a $set $r.recommendationId P4 -Reason x -Author Demo
        (Copy-IadDecision $a $a $set).priorities.Count | Should -Be 1
        $set.PSObject.Properties.Remove('priorities'); @(Get-IadRankedRecommendation $a $set).Count | Should -Be $a.recommendations.Count
    }
    It 'puts a recommendation after those it depends on, even with a lower priority; a loop does not block' {
        $s = Get-TestFullSource; $s.types | ForEach-Object { if ($_.key -eq 'CompliancePolicy') { $_.objects = @(); $_.state = 'Empty' } }
        $b = New-TestAssessment $s $TestDrive; $rules = @($b.rules)
        foreach ($item in $b.recommendations) { foreach ($id in @(($rules | Where-Object id -EQ $item.ruleId).remediation.dependsOn)) { foreach ($need in @($b.recommendations | Where-Object ruleId -EQ $id)) { $item.order | Should -BeGreaterThan $need.order } } }
        $first = @($b.recommendations)[0].ruleId; $last = @($b.recommendations)[-1].ruleId; $first | Should -Not -Be $last
        ($rules | Where-Object id -EQ $first).remediation.dependsOn = @($last)
        $ranked = @(Get-IadRankedRecommendation $b (New-IadDecisionSet $b.assessmentId)); $ranked.Count | Should -Be $b.recommendations.Count
        @($ranked | Where-Object ruleId -EQ $first)[0].order | Should -BeGreaterThan @($ranked | Where-Object ruleId -EQ $last)[-1].order
        ($rules | Where-Object id -EQ $last).remediation.dependsOn = @($first)
        @(Get-IadRankedRecommendation $b (New-IadDecisionSet $b.assessmentId)).Count | Should -Be $b.recommendations.Count
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBqpOTywEucWr9v
# paYcwkNUzg8YlgJc5NwAbVIlq2LeXKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIN1GVsyYY58+y4YgMqm2U8CCifrEc9o+eh+2BQnw8chFMA0GCSqG
# SIb3DQEBAQUABIIBgBGPMQLvsEVtn2L33iqvkPZLqaP53k/RSMWHNVziUGUQApW3
# T+I1ErE0g/gL7iY/6FT5yKs9iZxgBrZXJ8wS2acNYXUaP7vK8xmkEBk+205rlgRL
# 2kHqW3epyaDX1Ktd0VL5NdIRwvxON9cvoOy6FZToEnC6XTgoVUSyiME6yj281reA
# lq9sn9fb7CJOEnTYbLg4GCtGAF5OTBrz8BwPEvds8w1wfzNxP1f3I8f0T/xMRaNP
# cHQWRiKgmabMnC5ipng1g4wZb2wspA9ipilgBNI7Ld+pACcFI1n6I5IHbKxZkzx8
# BgtxngEmvUWWzYZ6r/ILPhh+jxWrws7/P/Ceq65jPaSgo4SioNq+MN8kYkef6QYe
# 5qsOgk3DD98TH56bcdTWFbQdlXE4ynACIMXrufV7qVbl0/GoppLZLiT0KXRSoO+A
# ikUfsjwyf72DjJZRt64v3Xnl/EZtt+aD44l+5Rg+89k3dQt4k7fvh2RQhsiS0MA1
# VqTitaITwW58I3rADqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwODUx
# MjlaMC8GCSqGSIb3DQEJBDEiBCCWnBQ/BEAQLTOd5OZ499GCTUjEqyKYaVLCm7YP
# 0Mu/2TANBgkqhkiG9w0BAQEFAASCAgAKFrTZmleaobe94mdziZsGq0FKLU/1PCpb
# 11YyZ00+lavfvCjfSOAccqopuC5j2Yz37kdAtkqBP8rqPHmJ9eY8F99P8tzHPDmI
# 5VQWgV7edvX13kTnHQNyi1uqDKYvmxM3LwCjnziDVUed7tDNJKh6Mi08plh7136Q
# sshjXoy0DX17gh9v8vdEJ5VcK3o7hLE3zzpMjRtfXQR11tZW8jycP9a+KLxCJQsm
# NBGcJ1c7ZuS/zg3W+eRw2Vxup9FDPONBI6pnq3vgZCQjItqfa2aJGMuUj/vaJkA8
# LPASKvwDHAf0WBlpKCdmpqjfLt7WiHUJ4mO3G6T9UOmx23aqbhSobJMl8ID0cmUL
# sQ2fXhQr23+tHRc5ED8AgtMuETHj+2tYJDcB4WOoor728DNAzCHSGqwtYwLwMg+V
# jix93CP4yFCPNmMtbjaRaqAFya8Pdp2vRNfr8+OljZ6DbPFO4Iei58nAHJgrr9YJ
# 73sMbzMOEYrsuMQ8SUHOT2GEUVw4m+xAMoOpwer1n+zrriwQToJj2lWIVEITXTWK
# yG+T2UbjckxQB6+81MKASqKLjlGiaF5BZikwIinfKugnZN2B1zMLdyMzjLztxXzr
# lDA0WCUWqzKBR61w87V0Gkdf9x/ro5gsqGIltVOYvklkgXEPBY2jIouGJJWE7LGy
# qaLTZ7Zjxg==
# SIG # End signature block
