#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    $source = Get-TestFullSource
    $collection = New-TestCollection $source $TestDrive
    $assessment = New-IadAssessment $collection (Get-IadRuleSet)
    function Get-Document { param([string]$Name, $From = $assessment) return ($From.configuration | Where-Object name -EQ $Name) }
    function Get-Row { param([string]$Name) $labels = Get-IadLabelSet -Language en; foreach ($row in (Get-Document $Name).settings) { $label = Get-IadRowLabel -Labels $labels -Row $row; [pscustomobject]@{ Label = $label.Text; Resolved = $label.Resolved; Value = (Get-IadValueText $labels $row.value) } } }
    function New-Template { param([string]$Name, [string]$Kind, [hashtable]$Set) $o = [pscustomobject]@{ '@odata.type' = "#microsoft.graph.$Kind"; id = [guid]::NewGuid().ToString(); displayName = $Name; roleScopeTagIds = @('0'); assignments = @([pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' } }) }; foreach ($k in $Set.Keys) { $o | Add-Member $k $Set[$k] }; return $o }
    function Get-Small { $s = Get-TestSource; Set-TestEverythingElseEmpty $s; return $s }
    function Add-Object { param($Source, [string]$Type, $Object) $t = Get-TestType $Source $Type; $t.state = 'Read'; $t.objects = @($t.objects) + $Object }
}

Describe 'Every type' {
    It 'the catalog holds the 41 base types and the additions' { $types = (Get-IadCatalog).types; @($types | Where-Object { -not $_.addition }).id | Should -Be (1..41); @($types.key | Select-Object -Unique).Count | Should -Be $types.Count; foreach ($t in $types) { $t.displayName.en | Should -Not -BeNullOrEmpty; $t.displayName.fr | Should -Not -BeNullOrEmpty; $t.chapter | Should -BeIn (Get-IadChapter) } }
    It 'the fictitious tenant speaks of every type, and the collection has no damage' { @($source.types.key | Sort-Object) | Should -Be @((Get-IadCatalog).types.key | Sort-Object); @($collection.Problems | Where-Object code -NE 'TypeDenied').Count | Should -Be 0 }
    It 'every object and every type is in the document (<_>)' -ForEach 'en', 'fr' {
        $text = ConvertTo-IadJson (New-IadDesignDocument $assessment (New-IadDecisionSet $assessment.assessmentId) AsIs $_)
        foreach ($d in $assessment.configuration) { $text | Should -Match ([regex]::Escape(($d.name | ConvertTo-Json).Trim('"'))) }
        foreach ($t in (Get-IadCatalog).types) { $text | Should -Match ([regex]::Escape($t.displayName.$_)) }
    }
}

Describe 'Names and values' {
    It 'uses the published names of the Settings Catalog' { $r = Get-Row 'WIN-SC-Optimisation'; $r.Label | Should -Be 'DO Download Mode'; $r.Value | Should -Be 'HTTP blended with peering behind the same NAT.'; $r.Resolved | Should -BeTrue }
    It 'marks a name built from the technical name' { $s = Get-TestFullSource; $s.labels = [pscustomobject]@{}; $a = New-TestAssessment $s $TestDrive; (Get-Document 'WIN-SC-Optimisation' $a).settings[0].resolved | Should -BeFalse; $a.configuration.Count | Should -Be $assessment.configuration.Count }
    It 'separates the rules of a firewall policy' { $r = Get-Row 'WIN-FW-Regles'; $r.Label | Should -Be '[1] Name', '[1] Action', '[2] Name', '[2] Action'; $r.Value | Should -Be 'Autoriser RDP admin', 'Allow', 'Bloquer SMB', 'Block' }
    It 'reads administrative templates with their values' { $r = Get-Row 'WIN-ADMX-OneDrive'; $r.Label | Should -Contain 'Limit the sync app upload speed > Bandwidth'; $r.Value | Should -Contain '125' }
    It 'reads nested properties and shows a known id by its name' { $r = Get-Row 'WIN-ESP-Standard'; ($r | Where-Object Label -EQ 'Blocking apps').Value | Should -Be '7-Zip 25'; (Get-Row '7-Zip 25').Label | Should -Contain 'Rules 1 > File or folder' }
    It 'shows the members and the scope of a role' { $r = Get-Row 'Help Desk Operator'; ($r | Where-Object Label -EQ 'Support Paris > Members').Value | Should -Be 'GRP-ADM-Support'; ($r | Where-Object Label -EQ 'Support Paris > Scope').Value | Should -Be 'GRP-WIN-Corporate' }
    It 'platform of <Name> is <Platform>' -ForEach @(@{ Name = 'IOS-CFG-Restrictions'; Platform = 'iOS/iPadOS' }, @{ Name = 'MAC-SC-Verrouillage'; Platform = 'macOS' }, @{ Name = 'WIN-SC-Optimisation'; Platform = 'Windows' }, @{ Name = '7-Zip 25'; Platform = 'Windows' }, @{ Name = 'IOS-APP-Protection'; Platform = 'iOS/iPadOS' }) { (Get-Document $Name).platform | Should -Be $Platform }
    It 'masks custom values, keeps only the hash of scripts and files' {
        (Get-Row 'WIN-CFG-OMA-Personnalise').Value | Should -Contain '[masked]'; (Get-Row 'IOS-APPCFG-Outlook').Value | Should -Contain '[masked]'
        (Get-Document 'WIN-REM-Espace-disque').contents.path | Should -Be 'detectionScriptContent', 'remediationScriptContent'
        (Get-Document '7-Zip 25').contents.path | Should -Contain 'rules[].scriptContent'; (Get-Document 'MAC-CFG-Certificat').contents[0].sha256 | Should -Match '^[0-9A-F]{64}$'
    }
}

Describe 'Rows of older objects' {
    BeforeAll { $s = Get-Small; Add-Object $s 'DeviceConfiguration' (New-Template 'T' 'iosGeneralDeviceConfiguration' @{ lastSyncDateTime = '0001-01-01T00:00:00Z'; themeColor = [pscustomobject]@{ r = 1; g = 2; b = 3 }; minimumSupportedOperatingSystem = [pscustomobject]@{ v8_0 = $true; v9_0 = $false }; rolePermissions = @([pscustomobject]@{ actions = @('a'); resourceActions = @([pscustomobject]@{ allowedResourceActions = @('a') }) }); apps = @([pscustomobject]@{ id = 'x'; mobileAppIdentifier = [pscustomobject]@{ bundleId = 'com.b' } }, [pscustomobject]@{ id = 'y'; mobileAppIdentifier = [pscustomobject]@{ bundleId = 'com.a' } }) }); $rows = (Get-Document 'T' (New-TestAssessment $s $TestDrive)).settings }
    It 'shortens colors, versions and apps, and leaves out empty dates and repeated lists' { ($rows | ForEach-Object { ($_.path -join '.') + '=' + $_.value } | Sort-Object) | Should -Be (@('apps=com.a, com.b', 'minimumSupportedOperatingSystem=8.0', 'rolePermissions.[1].resourceActions.[1].allowedResourceActions=a', 'themeColor=1, 2, 3') | Sort-Object) }
}

Describe 'Same setting in another kind of object' {
    It 'an <Kind> gives <Expected>' -ForEach @(
        @{ Kind = 'endpoint protection template'; Rule = 'IAD-SEC-001'; Template = 'windows10EndpointProtectionConfiguration'; Set = @{ bitLockerEncryptDevice = $true }; Expected = 'Compliant' }
        @{ Kind = 'unset template'; Rule = 'IAD-SEC-001'; Template = 'windows10EndpointProtectionConfiguration'; Set = @{ bitLockerEncryptDevice = $false }; Expected = 'NonCompliant' }
        @{ Kind = 'OMA-URI for the same setting'; Rule = 'IAD-SEC-001'; Template = 'windows10CustomConfiguration'; Set = @{ omaSettings = @([pscustomobject]@{ omaUri = './Device/Vendor/MSFT/BitLocker/RequireDeviceEncryption'; value = '1' }) }; Expected = 'NotEvaluated' }
        @{ Kind = 'device restriction template'; Rule = 'IAD-SEC-004'; Template = 'windows10GeneralConfiguration'; Set = @{ defenderRequireRealTimeMonitoring = $true }; Expected = 'Compliant' }
        @{ Kind = 'unknown value'; Rule = 'IAD-SEC-005'; Template = 'windows10EndpointProtectionConfiguration'; Set = @{ firewallProfileDomain = [pscustomobject]@{ firewallEnabled = 'later' }; firewallProfilePrivate = [pscustomobject]@{ firewallEnabled = 'later' }; firewallProfilePublic = [pscustomobject]@{ firewallEnabled = 'later' } }; Expected = 'NotEvaluated' }
    ) {
        $s = Get-Small; $t = Get-TestType $s 'EndpointSecurityPolicy'; $t.state = 'Empty'; $t.objects = @()
        Add-Object $s 'DeviceConfiguration' (New-Template 'T' $Template $Set)
        (Get-TestResult (New-TestAssessment $s $TestDrive) $Rule).result | Should -Be $Expected
    }
    It 'a legacy security policy counts' {
        $s = Get-Small; $t = Get-TestType $s 'EndpointSecurityPolicy'; $t.state = 'Empty'; $t.objects = @()
        Add-Object $s 'EndpointSecurityIntent' (New-Template 'I' 'deviceManagementIntent' @{ settings = @([pscustomobject]@{ definitionId = 'deviceConfiguration--windows10EndpointProtectionConfiguration_bitLockerEncryptDevice'; valueJson = 'true' }) })
        (Get-TestResult (New-TestAssessment $s $TestDrive) 'IAD-SEC-001').result | Should -Be 'Compliant'
    }
}

Describe 'Conflicts and duplicates' {
    It 'is <Kind>, certain <Certain>' -ForEach @(
        @{ Kind = 'Conflict'; Second = $false; Group = $false; Certain = $true }, @{ Kind = 'Duplicate'; Second = $true; Group = $false; Certain = $true }, @{ Kind = 'Conflict'; Second = $false; Group = $true; Certain = $false }
    ) {
        $s = Get-Small; $a = New-Template 'A' 'iosGeneralDeviceConfiguration' @{ cameraBlocked = $true }; $b = New-Template 'B' 'iosGeneralDeviceConfiguration' @{ cameraBlocked = $Second }
        # False is a value here only when another object sets it: use a number instead.
        $a | Add-Member passcodeMinimumLength 6; $b | Add-Member passcodeMinimumLength $(if ($Second) { 6 } else { 8 })
        if ($Group) { $b.assignments[0].target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = $s.groups[0].id } }
        Add-Object $s 'DeviceConfiguration' @($a, $b)
        $c = @((New-TestAssessment $s $TestDrive).conflicts | Where-Object { $_.path -contains 'passcodeMinimumLength' })
        $c.Count | Should -Be 1; $c[0].kind | Should -Be $Kind; $c[0].certain | Should -Be $Certain; $c[0].objects.name | Should -Be 'A', 'B'
    }
    It 'ignores objects without assignment, and lists of rules' { $s = Get-Small; $a = New-Template 'A' 'iosGeneralDeviceConfiguration' @{ passcodeMinimumLength = 6 }; $b = New-Template 'B' 'iosGeneralDeviceConfiguration' @{ passcodeMinimumLength = 8 }; $b.assignments = @(); Add-Object $s 'DeviceConfiguration' @($a, $b); @((New-TestAssessment $s $TestDrive).conflicts | Where-Object { $_.path -contains 'passcodeMinimumLength' }).Count | Should -Be 0; @($assessment.conflicts | Where-Object { $_.objects.name -contains 'WIN-FW-Regles' }).Count | Should -Be 0 }
}
