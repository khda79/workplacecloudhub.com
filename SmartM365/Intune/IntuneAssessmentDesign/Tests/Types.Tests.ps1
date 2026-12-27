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
    It 'certificate, Wi-Fi and VPN profiles add up: they are never in conflict' {
        $source = Get-TestFullSource; $type = Get-TestType $source 'DeviceConfiguration'
        foreach ($i in 1, 2) {
            $type.objects = @($type.objects) + [pscustomobject]@{ '@odata.type' = '#microsoft.graph.windows81TrustedRootCertificate'; id = "00000000-0000-4000-8000-00000000910$i"; displayName = "Root $i"; description = ''; certFileName = "root$i.cer"; destinationStore = 'computerCertStoreRoot'; roleScopeTagIds = @('0'); assignments = @([pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' } }) }
        }
        $folder = Join-Path $TestDrive 'roots'; [void](New-IadCollection -Source $source -Path $folder)
        $assessment = New-IadAssessment (Read-IadCollection $folder) (Get-IadRuleSet)
        @($assessment.configuration | Where-Object name -Like 'Root ?' | Where-Object exposure -GT 0).Count | Should -Be 2
        @($assessment.conflicts | ForEach-Object objects | Where-Object name -Like 'Root ?').Count | Should -Be 0
    }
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
    It 'only two different values on the same target, without filter or exclusion, are a certain conflict: <Case>' -ForEach @(
        @{ Case = 'include and exclude the same filter'; Values = 6, 8; Change = { param($o) $o[0].assignments[0].target | Add-Member -Force -NotePropertyMembers @{ deviceAndAppManagementAssignmentFilterType = 'include'; deviceAndAppManagementAssignmentFilterId = 'F' }; $o[1].assignments[0].target | Add-Member -Force -NotePropertyMembers @{ deviceAndAppManagementAssignmentFilterType = 'exclude'; deviceAndAppManagementAssignmentFilterId = 'F' } } }
        @{ Case = 'the third object has another group'; Values = 6, 6, 8; Change = { param($o) $o[2].assignments[0].target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = '00000000-0000-4000-8000-000000000001' } } }
        @{ Case = 'excluded group'; Values = 6, 8; Change = { param($o) $o[0].assignments = @($o[0].assignments) + [pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = '00000000-0000-4000-8000-000000000001' } } } }
    ) {
        $s = Get-Small; $n = 0; $o = @(foreach ($v in $Values) { $n++; New-Template "Z$n" 'iosGeneralDeviceConfiguration' @{ passcodeMinimumLength = $v } }); & $Change $o
        Add-Object $s 'DeviceConfiguration' $o
        $c = @((New-TestAssessment $s $TestDrive).conflicts | Where-Object { $_.path -contains 'passcodeMinimumLength' })
        $c.Count | Should -Be 1; $c[0].kind | Should -Be 'Conflict'; $c[0].certain | Should -BeFalse
    }
    It 'ignores objects without assignment, and lists of rules' { $s = Get-Small; $a = New-Template 'A' 'iosGeneralDeviceConfiguration' @{ passcodeMinimumLength = 6 }; $b = New-Template 'B' 'iosGeneralDeviceConfiguration' @{ passcodeMinimumLength = 8 }; $b.assignments = @(); Add-Object $s 'DeviceConfiguration' @($a, $b); @((New-TestAssessment $s $TestDrive).conflicts | Where-Object { $_.path -contains 'passcodeMinimumLength' }).Count | Should -Be 0; @($assessment.conflicts | Where-Object { $_.objects.name -contains 'WIN-FW-Regles' }).Count | Should -Be 0 }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDMruh1QcEw0dFQ
# IoTdJGV6lG9tHoqfHMbUiLXhXafKaaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIEVqxcXBjUQTHZSc7ZhyH90NCli0iSbdLJfWlK1xzzjgMA0GCSqG
# SIb3DQEBAQUABIIBgIFKCbO62JW1Eb49j08vmBVSr7Iu+92aXTvS2i2JLSKUBTV7
# FckWBmjqHzKdheAcRcH6ZRQaJegPckQFHLPyhSeFjZR0cy6zAOKtAUspok+s/UAC
# sUUMp2RUF1eT0UU6cJWOMGJqOkySoF1ZI2kRTqp6IF9mtzd366e7qVMivgFN9LMs
# EBne14DbS4wZylIcjQc3qtR5Y8TIhT62BTubryXdTgCauXAHu62PgT31kVvqoXqg
# 44TAAQmde7UH62yGUcXjg3+YcJeGNt3rJ+51u0+zn5hHBbIGFjSFB+b2Qw1cJvCP
# SPKZzWuwqXHSQwgK4gM4VcV2du1r5kUuLLyUw4gT5HzGEc3cI+lEu26VjCpGGwIP
# So7HueJKlxkPxdVOSy4Xs9Il+cb8YahfiZuK5vcFMjnz03AVY3PSNdOpBjH9bnV7
# 6C4O/sHh0jbqEL4468od356EcJ05xXphSdgkInNamONpktAwpMyD2/jtJVP7G2ZR
# jggBpGC7M0xoA9gwuqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwODUx
# MzBaMC8GCSqGSIb3DQEJBDEiBCASql4s9bm356xIxIckj0dWLfGLhp6jvFxrku3w
# viHrCDANBgkqhkiG9w0BAQEFAASCAgCRkz6jMFqcJpdumEo31Kl8idYqKKAjauVf
# hlRY/Kb3EhReIBi31hpWeVG8HOfmYGuizsKgSj0hsbrFOqKclFMAizJ7sqN1KnXp
# jMbzN0EKSmqEBUbwou8pnpWSum/USFnOrDaXtJhGDbm9dw4S6MwVBSOVPkBHWYk7
# QIpbzV+go8cUcm8LnAUkWjWKahK4bKtLCQbWesVpcTFxihprafisD0jKwx9iJzSl
# BHz2dUsAhwi44ZSP9UCdtOnlfPSpSR47s1g3TB/B/uVZwu8hDg4fbSWVbBcKsMxM
# FM7dssB+tatC17Kcs24KffxfPezjtscjpCwRMLCHbI93amgY214MFF1r5IzKS0Se
# j2UHkfonmX8YDA9c2li9ejfBFdCZud5GR7BYJTipb6B9yb9XXsBYm1FAaI78XUHO
# TH5yZxK4EE3Xl9UyB1xvFn4q2Z2JXQWxIx82/73E3lsFUDKH3HqLIu1coZ8y+ca5
# ECYzpUt1C34bT/sK/Cw2xiTET3KwYfzbXSeokRLiBgrK9gfIvv+Y7awmO292L0V3
# m/sbyY1tny7X+2mU8rhxI0wpeL3YVDfulIpJ4lclKLJN3sFIEty7Hvkd3aaptTb3
# KstGcZvH2KQROozGByUfnEVXByR4yw8Ih/u6yhjZOGIIKuIS+hLn2FAnezkYvSFh
# KXRItAJ9nQ==
# SIG # End signature block
