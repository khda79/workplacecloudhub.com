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
    It 'are valid' { { Get-IadRuleSet } | Should -Not -Throw; (Get-IadRuleSet).Rules.Count | Should -Be 68 }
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
        ([IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\RULES-CATALOG.md')) -replace "`r") | Should -Be ([IO.File]::ReadAllText($new) -replace "`r")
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
        @{ Rule = 'IAD-SEC-004'; Expected = 'Compliant' }, @{ Rule = 'IAD-SEC-005'; Expected = 'NotEvaluated' }, @{ Rule = 'IAD-SCR-001'; Expected = 'ManualCheck' }
    ) { (Get-TestResult $assessment $Rule).result | Should -Be $Expected }
    It 'says when a compliant result does not cover every type' { $f = Get-TestResult $assessment 'IAD-SEC-004'; $f.coverage.complete | Should -BeFalse; $f.coverage.typesNotRead | Should -Contain 'SettingsCatalogPolicy' }
    It 'keeps the ids from one run to the next' { (New-TestAssessment -Source (Get-TestSource) -Folder $TestDrive).recommendations.recommendationId | Should -Be $assessment.recommendations.recommendationId }
    It 'explains the priority' { $r = $assessment.recommendations | Where-Object ruleId -EQ 'IAD-SEC-003'; $r.priority | Should -Be 'P2'; $r.calculation.risk | Should -Be 3; $r.calculation.exposure | Should -Be 3 }
}

Describe 'Every possible result of a setting rule' {
    BeforeEach { $source = Get-TestSource }
    It 'Compliant: right value for everyone' { Set-Everyone (Get-Policy $source 'WIN-SEC-BitLocker'); (Get-TestResult (New-TestAssessment $source $TestDrive) 'IAD-SEC-001').result | Should -Be 'Compliant' }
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
