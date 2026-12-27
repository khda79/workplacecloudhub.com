#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    foreach ($name in 'Anonymize', 'Workflow') { Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) "Modules\SmartM365.IntuneAssessmentDesign.$name.psm1") }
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
    It 'a number that names something gets an alias, another number stays (<Property>)' -ForEach @(
        @{ Property = 'owner'; Value = 'dupont'; Kept = $false }, @{ Property = 'developer'; Value = 'contoso'; Kept = $false }, @{ Property = 'notes'; Value = 'fabrikam'; Kept = $false }, @{ Property = 'information'; Value = 'contoso'; Kept = $false }, @{ Property = 'manufacturer'; Value = 'contoso'; Kept = $false }, @{ Property = 'description'; Value = 'contoso'; Kept = $false }, @{ Property = 'runAsAccount'; Value = 'system'; Kept = $true }
        @{ Property = 'phoneNumber'; Value = '0123'; Kept = $false }, @{ Property = 'dnsServer'; Value = '192.0.2.10'; Kept = $false }, @{ Property = 'anything'; Value = '192.0.2.10'; Kept = $false }, @{ Property = 'anything'; Value = '0123456789'; Kept = $false }, @{ Property = 'anything'; Value = '01.23.45.67.89'; Kept = $false }
        @{ Property = 'value'; Value = '192.0.2.10,192.0.2.11'; Kept = $false }, @{ Property = 'value'; Value = '14,0123456789'; Kept = $false }, @{ Property = 'dnsServer'; Value = '10,20'; Kept = $false }, @{ Property = 'anything'; Value = '1,5'; Kept = $true }, @{ Property = 'anything'; Value = '1,2,3'; Kept = $true }
        @{ Property = 'passwordMinimumLength'; Value = '14'; Kept = $true }, @{ Property = 'osMinimumVersion'; Value = '6.1.0.1'; Kept = $true }, @{ Property = 'anything'; Value = '10.0.22631.3007'; Kept = $true }) {
        InModuleScope SmartM365.IntuneAssessmentDesign.Anonymize -Parameters @{ Property = $Property; Value = $Value; Kept = $Kept } {
            $state = [pscustomobject]@{ Aliases = [ordered]@{}; Count = @{}; Changed = $false; Names = [Collections.Generic.Dictionary[string, string]]::new(); Public = [Collections.Generic.HashSet[string]]::new() }
            (ConvertTo-IadAnonymousValue -State $state -Value $Value -Property $Property -GraphProperty $true) -ceq $Value | Should -Be $Kept
        }
    }
    It 'an id gets an alias, also when it starts with a letter (<Value>)' -ForEach @(@{ Value = 'abcdef01' + '-0000-4000-8000-000000000001' }, @{ Value = 'abcdef01' + '-0000-4000-8000-000000000001, 00000000-0000-4000-8000-000000000002' }, @{ Value = '{ABCDEF01' + '-0000-4000-8000-000000000001}' }) {
        InModuleScope SmartM365.IntuneAssessmentDesign.Anonymize -Parameters @{ Value = $Value } {
            $state = [pscustomobject]@{ Aliases = [ordered]@{}; Count = @{}; Changed = $false; Names = [Collections.Generic.Dictionary[string, string]]::new(); Public = [Collections.Generic.HashSet[string]]::new() }
            ConvertTo-IadAnonymousValue -State $state -Value $Value -Property 'anything' -GraphProperty $true | Should -Match '^Text-\d{3}(, Text-\d{3})?$'
        }
    }
    It 'one lower-case word or an id of the tenant in a finding or a recommendation gets an alias' {
        $copy = Copy-IadJsonValue $assessment
        $parts = @($copy.findings | ForEach-Object { @($_.evidence) + @($_.gaps) } | Where-Object { $_ -and $_.factId }); $parts[0].factId = 'objects.deletedGroup'; $parts[0].current = 'zyxwlab'; $parts[1].current = 'abcdef01' + '-0000-4000-8000-000000000001'; $parts[2].factId = 'macos.laps'; $parts[2].current = 'zyxwadmin'; $parts[3].factId = 'ca.compliantDevice.limits'; $parts[3].current = 'users, locations'
        $change = @($copy.recommendations | ForEach-Object { $_.changes } | Where-Object { $_ -and $_.factId })[0]; $change.factId = 'windows.edr'; $change.current = 'zyxwlab'
        $done = (New-IadAnonymousCopy $copy $set).Assessment
        ConvertTo-IadJson @($done.findings, $done.recommendations) | Should -Not -Match '(?i)zyxw|abcdef01-'; ConvertTo-IadJson $done.findings | Should -Match 'users, locations'
    }
    It 'one word of the tenant in a conflict or a finding gets an alias, a word of the tool stays' {
        $copy = Copy-IadJsonValue $assessment
        $copy.conflicts[0].label = ''; $copy.conflicts[0].path = @('networkName'); $copy.conflicts[0].objects[0].value = 'Zyxwoffice'; $copy.conflicts[0].objects[1].value = 'zyxwlab'
        $part = @($copy.findings | ForEach-Object { @($_.evidence) + @($_.gaps) } | Where-Object { $_ })[0]; $part.current = 'Zyxwsecret'
        $done = (New-IadAnonymousCopy $copy $set).Assessment
        ConvertTo-IadJson @($done.conflicts, $done.findings) | Should -Not -Match '(?i)zyxw'
        $words = @($done.findings | ForEach-Object { @($_.evidence) + @($_.gaps) } | Where-Object { $_ } | ForEach-Object current)
        foreach ($value in 'Audit', 'Block', 'Present', 'Enabled', 'iOS/iPadOS', 'managedApps', 'NamedSecret (L3)') { $words | Should -Contain $value }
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCD3uo8wBlug1xeG
# b7cvUj8Q1LMzmpCAfyVrVQH/b4A4SKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIPn6W+W5RIGqbadrg7Tsth5AbDL4ramMLH3BcYrDrCgmMA0GCSqG
# SIb3DQEBAQUABIIBgJ11Zz6YClsaNSbGeuilsrFKCcwKprngLLuct5jqwAV9Wevv
# PlrB9T0eSRDvYQi4lk+ikQtAJzpkneOlZ5pHUo1DOSDQBti2P48+5ykqVO4XyY74
# pdvHbEYRsSfoOfOVL9oIf++W/n/FoDeG0ZjohY3PCEmwwJn2VMITiGh4dnkpB3/o
# AOkwMaIA3D75aQHLzdBYy/aU1Ca7aUw6VvRRLjUwzrR8RaZAZVMib1uLX/VgJk3j
# fZPVeNmiNbqJcpVp55kQ0y0RKmeqOsVpYRIjQ8ZpdIKSm9tA8hcp6ugXWtzU7/gZ
# z3GRIzWGb2uu4qsqUQJKxbzJB1urNr4wUdWup/ziRXG/n6WUaUDjSXEOWgEGBymX
# Hf6bRcOWryq5yxrkyoO5EtDkVOONLHDh0ExsheqTJDMAe/dcWmqOXgwKd8V1qGXz
# ZJfaQZ7W9lEUFWXmGLKYs46bOQxi5VdJ5P39QRUXkRsPvb5AiYiQb9XavQsYfQjQ
# 4IqOTCqw6jyX1OQYf6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTAx
# NDJaMC8GCSqGSIb3DQEJBDEiBCANoGzshYKRsmwtPpxOUeydmxN3kqrwj8AehCbA
# hKr2hjANBgkqhkiG9w0BAQEFAASCAgAno7dO7fpdwnOoAau0+IUv7v5s7kvpVSLZ
# 8qvq6aQ92Mf03pGcYvcHfeSJEFDLZC8cNShHRwzeumEzaR+GggIjskhWuqeplAvt
# R4L6290/+uYbnB3h1bj5WgDOK5KIgFmWrmnrSjqmm7ROBLN0SUq1GD4ybwbm0kaU
# Yvf7aLsR6Vy8vWMxH+4xo0vQPfcL48SxtlsTUMSDgaQtGuq4cgwqcRtUI/xuHLUd
# QjR8EPISRmZBgkww6I1O6u5cPuDa/iPFN92G09zPtUiatg7irlS9KO7zAImUhoz7
# uiWMGpngedR2tfai6MQtcdof2LXvl9FLWGi30UaSsiQg1drEJBy8HUAcSP4hzMaN
# 9G8HiM7ajtMELxcoLD7G/DoRBGHBezmiti6fRt0PGcfJazWMubnZkYQj0UlW5T7l
# jaZS1fV0EdHd9YYQuy6RpqhfpOKUecOaBjlaVXWLi3lKhknWsL2OLaiMI7xYOv6u
# N4OaVmm8Yd/vH8Rui7qeMd1gLkbzIS/j5zFn/kwKxgNVmdEQE8gu1AWGFZoaR7oQ
# FpvkxUfv2sJeLWqUPOSnvzl2IwuNnP/avWDaElZmaX5T/AfBZjPOWGNbzQkVbkvY
# VzqiDBxWwSPCWPaqglRs2sk6GiSc2icoh10C5lf87er7mA1wQLpTbLUPKPdQ1E7r
# jNRiJ8oTgA==
# SIG # End signature block
