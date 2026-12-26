#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    foreach ($name in 'Anonymize', 'Workflow') { Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) "SmartM365.IntuneAssessmentDesign.$name.psm1") }
    $source = Get-TestFullSource
    # Names in every place where a person can write one.
    $wifi = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.windowsWifiConfiguration'; id = '00000000-0000-4000-8000-000000009001'; displayName = 'Zyxw-Wifi'; description = 'For Zyxw-Desc'; ssid = 'zyxwssid'; networkName = 'Zyxw-Net'; proxyManualAddress = 'proxy.zyxw.local'; connectionType = 'infrastructure'; roleScopeTagIds = @('0'); assignments = @() }
    $type = Get-TestType $source 'DeviceConfiguration'; $type.objects = @($type.objects) + $wifi
    $path = Join-Path $TestDrive 'c'; [void](New-IadCollection -Source $source -Path $path)
    $assessment = New-IadAssessment (Read-IadCollection $path) (Get-IadRuleSet)
    $set = New-IadDecisionSet $assessment.assessmentId
    foreach ($r in $assessment.recommendations) { [void](Set-IadDecision $assessment $set $r.recommendationId Accepted -Reason 'Seen with Zyxw Person (zyxw@zyxw.example), \\zyxw-srv\share, https://wiki.zyxw.example/a, for GRP-WIN-Corporate at Zyxwville' -Author 'Zyxw Person' -Owner 'Zyxw Team') }
    [void](Set-IadException $assessment $set IAD-SEC-010 -Reason 'Agreed with Zyxw Person' -Author 'Zyxw Person' -ExpiresOn ((Get-Date).AddDays(30).ToString('yyyy-MM-dd')))
    $before = ConvertTo-IadJson @($assessment, $set)
    $anonymous = New-IadAnonymousCopy $assessment $set 'Zyxwville'
    $names = @($assessment.configuration | Where-Object { $_.typeKey -notin 'License' -and $_.name.Length -ge 6 } | ForEach-Object name) + @($assessment.configuration | ForEach-Object { $_.assignments } | ForEach-Object groupName | Where-Object { $_ })
}

Describe 'Anonymous documents' {
    It 'hold no name of the tenant, of a group, of an object, of a person (<Language>, <Detail>)' -ForEach @(@{ Language = 'en'; Detail = 'Full' }, @{ Language = 'fr'; Detail = 'Standard' }, @{ Language = 'fr'; Detail = 'Summary' }) {
        $text = Get-IadModelText @((New-IadDesignDocument $anonymous.Assessment $anonymous.Decisions AsIs $Language -Detail $Detail), (New-IadDesignDocument $anonymous.Assessment $anonymous.Decisions Target $Language -Detail $Detail)) 
        $text += Get-IadModelText @(New-IadChangeWorkbook $anonymous.Assessment $anonymous.Decisions $Language)
        $text | Should -Not -Match '(?i)zyxw|contoso|GRP-|mdm@|192\.0\.2'
        foreach ($name in $names | Select-Object -Unique) { if ($name -match '^(WIN|IOS|MAC|AND|FLT|CFG)-') { $text | Should -Not -Match ([regex]::Escape($name)) } }
        $text | Should -Match '00[1-9]'; $text | Should -Match 'learn\.microsoft\.com'
    }
    It 'say that they are anonymous' { (New-IadDesignDocument $anonymous.Assessment $anonymous.Decisions AsIs fr).Header | Should -Match 'ANONYMIS'; (New-IadDesignDocument $assessment $set AsIs fr).Header | Should -Not -Match 'ANONYMIS' }
    It 'keep the options of Microsoft and the results' {
        $text = Get-IadModelText @(New-IadDesignDocument $anonymous.Assessment $anonymous.Decisions AsIs en)
        foreach ($value in 'whenDeviceLocked', 'HTTP blended with peering', 'Windows 11, version 25H2', 'Audit', 'SPE_E5') { $text | Should -Match $value }
        @($anonymous.Assessment.findings.result) | Should -Be @($assessment.findings.result); @($anonymous.Assessment.recommendations.recommendationId) | Should -Be @($assessment.recommendations.recommendationId)
        foreach ($r in $anonymous.Assessment.recommendations) { $id = $r.recommendationId; Get-IadDecisionState $r $anonymous.Decisions | Should -Be (Get-IadDecisionState ($assessment.recommendations | Where-Object recommendationId -EQ $id) $set) }
    }
    It 'do not change the assessment or its decisions' { ConvertTo-IadJson @($assessment, $set) | Should -BeExactly $before }
    It 'the same value has the same alias, also in the next export; the list is not in the copy' {
        $copy = Copy-IadJsonValue $set; $copy | Add-Member aliases $anonymous.Aliases -Force
        $again = New-IadAnonymousCopy $assessment $copy 'Zyxwville'
        $again.Changed | Should -BeFalse; ConvertTo-IadJson $again.Assessment.configuration | Should -BeExactly (ConvertTo-IadJson $anonymous.Assessment.configuration)
        @($again.Decisions.aliases).Count | Should -Be 0; @($anonymous.Aliases.alias | Group-Object | Where-Object Count -GT 1).Count | Should -Be 0
    }
    It 'finds a name that stays' { Find-IadRemainingName $anonymous.Aliases 'text with WIN-SEC-BitLocker inside' | Should -Be 'WIN-SEC-BitLocker'; (Find-IadRemainingName $anonymous.Aliases 'nothing').Count | Should -Be 0 }
}

Describe 'Files' {
    It 'an encrypted assessment keeps the aliases inside its archive; nothing real in the names of the files' {
        $protection = New-IadPasswordProtection (ConvertTo-SecureString 'Fictitious-Password-1' -AsPlainText -Force) # secret-scan:allow
        $file = Join-Path $TestDrive 'data\Assessments\a.iadenc'; [void](New-Item (Split-Path $file) -ItemType Directory -Force); [void](Save-IadAssessment $assessment $set $file $protection)
        $files = Export-IadDocument -Opened (Read-IadAssessment $file $protection) -Kind AsIs, Changes -Language en -DataRoot (Join-Path $TestDrive 'data') -Anonymize -Protection $protection
        $files.Count | Should -Be 2; ($files | Split-Path -Leaf) -join ' ' | Should -Not -Match 'Contoso'
        @((Read-IadAssessment $file $protection).Decisions.aliases).Count | Should -BeGreaterThan 50
        @(Get-ChildItem (Join-Path $TestDrive 'data') -Recurse -File | Where-Object Extension -NotIn '.docx', '.xlsx', '.iadenc').Count | Should -Be 0
    }
    It 'large appendices go to a second document' {
        $files = Export-IadDocument -Opened ([pscustomobject]@{ Assessment = $assessment; Decisions = $set; Encrypted = $false; Path = '' }) -Kind AsIs -Language fr -DataRoot (Join-Path $TestDrive 'two') -AppendixLimit 10
        $files.Count | Should -Be 2; $files[1] | Should -Match 'appendices\.docx$'
        $document = New-IadDesignDocument $assessment $set AsIs fr -AppendixLimit 10
        Get-IadModelText @($document) | Should -Match 'fichier s'; @($document.Appendix.Blocks | Where-Object Kind -EQ 'Table').Count | Should -BeGreaterThan 3
        (New-IadDesignDocument $assessment $set AsIs fr).Appendix | Should -BeNullOrEmpty
    }
    It 'the levels of detail change the size, not the objects' {
        $sizes = foreach ($detail in 'Summary', 'Standard', 'Full') { $text = Get-IadModelText @(New-IadDesignDocument $assessment $set AsIs en -Detail $detail); $text | Should -Match 'WIN-SEC-BitLocker'; $text.Length }
        $sizes[0] | Should -BeLessThan $sizes[1]; $sizes[1] | Should -BeLessThan $sizes[2]
    }
}
