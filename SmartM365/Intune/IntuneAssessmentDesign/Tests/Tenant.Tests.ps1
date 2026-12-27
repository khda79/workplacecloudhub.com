#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

# A fictitious Graph server answers from the fictitious tenant: what is read must give the same assessment.
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    function New-HttpError { param([int]$Status) $e = [InvalidOperationException]::new('secret value in the message'); $e.Data['StatusCode'] = $Status; return $e }
    function New-Server {
        # Address -> answer. Lists hold the objects without their children, like Graph.
        param($Source)
        $map = @{}; $definitions = $Source.labels
        $list = { param($values) @{ value = @($values) } }
        foreach ($type in (Get-IadCatalog).types) {
            $entry = Get-TestType $Source $type.key
            $endpoint = $type.endpoints[0]; $path = $endpoint.path
            if ($type.key -eq 'AppProtectionPolicy' -or $type.key -eq 'WindowsInformationProtection' -or $type.key -eq 'TenantSetting') { foreach ($e in $type.endpoints) { if (-not $map.ContainsKey($e.path)) { $map[$e.path] = & $list @() } } }
            if ($entry.state -eq 'Denied') { $map[$path] = 403; continue }
            if ($endpoint.PSObject.Properties['singleton']) { $map[$path] = if (@($entry.objects).Count -gt 0) { $entry.objects[0] } else { 404 }; continue }
            if (-not $map.ContainsKey($path)) { $map[$path] = & $list @() }
            foreach ($object in $entry.objects) {
                $o = Copy-IadJsonValue $object; $root = "$path/$($o.id)"
                foreach ($child in $type.children) {
                    $values = @($o.($child.name))
                    if ($child.PSObject.Properties['expand']) { foreach ($v in $values) { $v | Add-Member settingDefinitions @($definitions.PSObject.Properties | ForEach-Object { [pscustomobject]@{ id = $_.Name; displayName = $_.Value.name; options = @(if ($_.Value.PSObject.Properties['options']) { $_.Value.options.PSObject.Properties | ForEach-Object { [pscustomobject]@{ itemId = $_.Name; displayName = $_.Value } } }) } }) -Force } }
                    if ($child.PSObject.Properties['perItem']) { foreach ($v in $values) { $map["$root/$($child.name)/$($v.id)/presentationValues"] = & $list $v.presentationValues; $v.PSObject.Properties.Remove('presentationValues') } }
                    if ($child.name -eq 'roleAssignments') { foreach ($v in $values) { $map["/deviceManagement/roleAssignments/$($v.id)"] = $v }; $values = @($values | ForEach-Object { [pscustomobject]@{ id = $_.id; displayName = $_.displayName } }) }
                    $map["$root/$($child.name)"] = & $list $values; $o.PSObject.Properties.Remove($child.name)
                }
                if ($type.assignments -eq 'path') { $map["$root/assignments"] = & $list $o.assignments; $o.PSObject.Properties.Remove('assignments') }
                $map[$root] = $o
                $map[$path].value += $o
            }
        }
        $map['/organization'] = & $list @([pscustomobject]@{ displayName = 'Contoso' }); $map['/groups'] = & $list $Source.groups
        $map['/deviceManagement/managedDeviceOverview'] = @{ deviceOperatingSystemSummary = @{ windowsCount = 420; iosCount = 150; macOSCount = 0; androidCount = 0 } }
        return $map
    }
    function Start-Server { param([hashtable]$Map) $script:map = $Map; Clear-IadGraphJournal; Set-IadGraphTransport -SleepMultiplier 0 { param($uri) $path = [Uri]::UnescapeDataString(([Uri]$uri).AbsolutePath) -replace '^/(beta|v1\.0)', ''; $answer = $map[$path]; if ($null -eq $answer) { throw (New-HttpError 404) }; if ($answer -is [int]) { throw (New-HttpError $answer) }; ConvertTo-IadJson $answer } }
    $everything = @((Get-IadCatalog).types.key | Where-Object { $_ -ne 'MobilityScope' })
    $tenant = [pscustomobject]@{ Name = 'test'; AuthMode = 'Delegated'; TenantId = '00000000-0000-4000-8000-000000000001'; Environment = 'Test' }
}
AfterAll { Set-IadGraphTransport -Transport $null; Set-IadGraphReadPath -Path @() }

Describe 'Reading a tenant' {
    It 'gives the same objects and the same results as the fictitious collection' {
        # The enrollment scope has its own test: two addresses give the same object.
        $source = Get-TestFullSource; $scope = Get-TestType $source 'MobilityScope'; $scope.state = 'NotRequested'; $scope.objects = @(); Start-Server (New-Server $source)
        $read = Read-IadTenantSource -TenantProfile $tenant -TypeKey $everything
        @($read.types | Where-Object { $_.state -notin 'Read', 'Empty', 'Denied', 'NotRequested' }).Count | Should -Be 0; ($read.types | Where-Object state -EQ 'Denied').key | Should -Be 'RemoteAssistance'
        $a = New-TestAssessment $read $TestDrive; $b = New-TestAssessment $source $TestDrive
        $a.configuration.Count | Should -Be $b.configuration.Count
        ConvertTo-IadJson @($a.configuration | Sort-Object typeKey, id | Select-Object typeKey, name, platform, settings, assignments, contents) | Should -Be (ConvertTo-IadJson @($b.configuration | Sort-Object typeKey, id | Select-Object typeKey, name, platform, settings, assignments, contents))
        ($a.findings | ForEach-Object { "$($_.ruleId) $($_.result)" }) | Should -Be ($b.findings | ForEach-Object { "$($_.ruleId) $($_.result)" })
        @((Get-IadGraphJournal) | Where-Object method -NE 'GET').Count | Should -Be 0; $read.tenant.displayName | Should -Be 'Contoso'
    }
    It 'adds the type that Graph leaves out for an app protection policy' {
        $map = New-Server (Get-TestFullSource); $path = '/deviceAppManagement/iosManagedAppProtections'
        foreach ($o in $map[$path].value) { $o.PSObject.Properties.Remove('@odata.type') }
        Start-Server $map
        $read = Get-TestType (Read-IadTenantSource -TenantProfile $tenant -TypeKey 'AppProtectionPolicy') 'AppProtectionPolicy'
        @($read.objects).Count | Should -BeGreaterThan 0
        foreach ($o in $read.objects) { $o.'@odata.type' | Should -Be '#microsoft.graph.iosManagedAppProtection' }
    }
    It 'reads a shared list once' { Start-Server (New-Server (Get-TestFullSource)); [void](Read-IadTenantSource -TenantProfile $tenant); @((Get-IadGraphJournal) | Where-Object path -EQ '/beta/deviceManagement/configurationPolicies').Count | Should -Be 1 }
    It 'HTTP <Status> on a list gives <State>, and the other types are read' -ForEach @(@{ Status = 403; State = 'Denied' }, @{ Status = 401; State = 'Denied' }, @{ Status = 500; State = 'Failed' }, @{ Status = 404; State = 'Failed' }) {
        $map = New-Server (Get-TestFullSource); $map['/deviceManagement/deviceCompliancePolicies'] = $Status; Start-Server $map
        $read = Read-IadTenantSource -TenantProfile $tenant -TypeKey 'CompliancePolicy', 'DeviceCategory'
        (Get-TestType $read 'CompliancePolicy').state | Should -Be $State; (Get-TestType $read 'CompliancePolicy').reason | Should -Be "HTTP $Status"; (Get-TestType $read 'DeviceCategory').state | Should -Be 'Read'; (Get-TestType $read 'ScopeTag').state | Should -Be 'NotRequested'
    }
    It 'one object that fails makes the type incomplete, never compliant' {
        $source = Get-TestFullSource; $map = New-Server $source; $id = ((Get-TestType $source 'EndpointSecurityPolicy').objects | Where-Object name -EQ 'WIN-AV-Defender').id
        $map["/deviceManagement/configurationPolicies/$id/assignments"] = 500; Start-Server $map
        $read = Read-IadTenantSource -TenantProfile $tenant; $type = Get-TestType $read 'EndpointSecurityPolicy'; $type.state | Should -Be 'Failed'; $type.objects.Count | Should -BeGreaterThan 0
        $c = New-TestCollection $read $TestDrive; $c.Incomplete | Should -BeTrue; $c.Problems.code | Should -Not -Contain 'CountMismatch'
        (Get-TestResult (New-IadAssessment $c (Get-IadRuleSet)) 'IAD-SEC-004').result | Should -Not -Be 'Compliant'
    }
    It 'an object deleted meanwhile is left out' { $source = Get-TestFullSource; $map = New-Server $source; $id = (Get-TestType $source 'AutopilotProfile').objects[0].id; $map.Remove("/deviceManagement/windowsAutopilotDeploymentProfiles/$id/assignments"); Start-Server $map; (Get-TestType (Read-IadTenantSource -TenantProfile $tenant -TypeKey 'AutopilotProfile') 'AutopilotProfile').state | Should -Be 'Empty' }
    It 'a cut list of assignments is refused' { $source = Get-TestFullSource; $map = New-Server $source; $o = $map['/deviceManagement/deviceShellScripts'].value[0]; $map["/deviceManagement/deviceShellScripts/$($o.id)"] | Add-Member 'assignments@odata.nextLink' 'x'; Start-Server $map; (Get-TestType (Read-IadTenantSource -TenantProfile $tenant -TypeKey 'ShellScript') 'ShellScript').state | Should -Be 'Failed' }
    It 'without device, the platforms come from the policies' { $map = New-Server (Get-TestFullSource); $map['/deviceManagement/managedDeviceOverview'] = @{ deviceOperatingSystemSummary = @{ windowsCount = 0 } }; Start-Server $map; $read = Read-IadTenantSource -TenantProfile $tenant; $read.PSObject.Properties.Name | Should -Not -Contain 'managedPlatforms'; $a = New-TestAssessment $read $TestDrive; $a.collection.platforms | Should -Contain 'macOS' }
    It 'refused group names are reported, and the collection is incomplete' {
        $map = New-Server (Get-TestFullSource); $map.Remove('/groups'); Start-Server $map; $read = Read-IadTenantSource -TenantProfile $tenant
        $read.groupsNotRead | Should -BeTrue; $c = New-TestCollection $read $TestDrive; $c.Problems.code | Should -Contain 'GroupsNotRead'; $c.Incomplete | Should -BeTrue
    }
    It 'refuses an unknown type' { { Read-IadTenantSource -TenantProfile $tenant -TypeKey 'Nothing' } | Should -Throw '*Unknown type*' }
    It 'asks only for read permissions, and its addresses hold no list of devices or users' { foreach ($p in (Get-IadReadPermission)) { $p | Should -MatchExactly '^\w+\.Read\.All$' }; (Get-IadReadPath) | Should -Not -Contain '/deviceManagement/managedDevices'; (Get-IadReadPath) | Should -Not -Contain '/users' }
}

Describe 'Entra option' {
    BeforeAll { $option = 'ConditionalAccessPolicy', 'NamedLocation', 'MobilityScope' }
    It 'is off: no address, no permission, no request' {
        (Get-IadReadPath) -match '^/(identity|policies)' | Should -BeNullOrEmpty; (Get-IadReadPermission) | Should -Not -Contain 'Policy.Read.All'
        Start-Server (New-Server (Get-TestFullSource)); $read = Read-IadTenantSource -TenantProfile $tenant
        foreach ($key in $option) { (Get-TestType $read $key).state | Should -Be 'NotRequested' }
        @((Get-IadGraphJournal) | Where-Object path -Match '/(identity|policies)').Count | Should -Be 0
        { Invoke-IadGraphGet -Path '/identity/conditionalAccess/policies' -Api 'v1.0' } | Should -Throw
        $a = New-TestAssessment $read $TestDrive; (Get-TestResult $a 'IAD-CA-001').result | Should -Be 'NotEvaluated'; (Get-TestResult $a 'IAD-CMP-001').result | Should -Be 'ManualCheck'; (Get-TestResult $a 'IAD-ENR-003').result | Should -Be 'ManualCheck'
        $a.collection.incomplete | Should -Be $true
        $text = ConvertTo-IadJson (New-IadDesignDocument $a (New-IadDecisionSet $a.assessmentId) AsIs en); $text | Should -Match 'Entra option not used'; @([regex]::Matches($text, 'Conditional Access policies')).Count | Should -BeLessThan 4
    }
    It 'is read when it is asked, with one more permission' {
        $keys = Get-IadTypeSelection -IncludeEntra; $keys.Count | Should -Be 59; (Get-IadReadPermission -TypeKey $keys) | Should -Contain 'Policy.Read.All'; (Get-IadTypeSelection).Count | Should -Be 56; Get-IadTypeSelection -TypeKey 'NamedLocation' | Should -Be 'NamedLocation'
    }
    It 'an application cannot read the enrollment scope: nothing is sent' {
        $app = $tenant.PSObject.Copy(); $app.AuthMode = 'Certificate'; Start-Server (New-Server (Get-TestFullSource))
        (Get-TestType (Read-IadTenantSource -TenantProfile $app -TypeKey 'MobilityScope') 'MobilityScope').state | Should -Be 'NotSupported'
        @((Get-IadGraphJournal) | Where-Object path -Match 'policies/mobile').Count | Should -Be 0
    }
    It 'counts the accounts, keeps the groups, and makes the ids of the scopes unique' {
        $source = Get-TestFullSource; $map = New-Server $source; $person = '00000000-0000-4000-8000-000000009999'
        $users = $map['/identity/conditionalAccess/policies'].value[0].conditions.users; $users.PSObject.Properties.Remove('excludeUserAccounts'); $users.excludeUsers = @($person, 'GuestsOrExternalUsers')
        foreach ($path in '/policies/mobileDeviceManagementPolicies', '/policies/mobileAppManagementPolicies') { $map[$path] = @{ value = @(@{ id = 'app'; displayName = 'Microsoft Intune'; appliesTo = 'selected'; includedGroups = @(@{ id = 'g'; displayName = 'GRP-X' }) }) } }
        Start-Server $map; $read = Read-IadTenantSource -TenantProfile $tenant -TypeKey $option
        ConvertTo-IadJson $read | Should -Not -Match $person
        $policy = (Get-TestType $read 'ConditionalAccessPolicy').objects[0]; $policy.conditions.users.excludeUserAccounts | Should -Be 1; $policy.conditions.users.excludeUsers | Should -Be 'GuestsOrExternalUsers'
        $scopes = (Get-TestType $read 'MobilityScope').objects; $scopes.id | Should -Be 'MDM-app', 'MAM-app'; $scopes[0].includedGroups | Should -Be 'GRP-X'
        @($read.groups).Count | Should -BeGreaterThan 0
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDhhCWgRIZ6g8oZ
# COSyP1z7oJCbcmEUuyaRaDTn7f7Ri6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILYiIUL//WB3oIXg3gjURpAGhSW18TsVcz0I0929iARfMA0GCSqG
# SIb3DQEBAQUABIIBgG1TazyG8bepxIO4m8oWFMA2Y98hlYRQS4ivPQmB0jmFfT75
# b0td1zhwsn1g+Pm7Nf8w19PuUfeSzILB1gMm1fxIRMVqivlAmxZrQJus5SKcDeBM
# ua6U+GUp0aUJRVR0jpKnt6vHdV7MG1Q5X2ibudO+BZhYV++9rfyzmY54H+hJp0Hw
# MNLLqG38h/GnuzNTd49z53x1iDZYslmuCVN2XstVOI5HUfLzquH0YG5DYC7fDwXa
# J6jviMGTiHRE62XqJUX3NEZmpCB5HciJziakSmnZvhitkwAvnPVSlRdbuhCl4089
# EELyoIrCdXoeek6HV0jXaNbDLxwFsBz6HgRC56iP37Ks6+fZxDhMXFvKXkmpOYRQ
# Bb7kY6OIofkVDawHRlSv/1R+uK44QK5lVFk+2Hedgp8mxnotiVFJ7vGxskylClKs
# VScj08lIe8p6hQOTo+yb7rP73K3Pm3Exnp71bI5OWw/0dpGKZFNlg6AR9aZAhYMq
# nz5W6bX/mSUaGJ5xeaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxOTI5
# MDRaMC8GCSqGSIb3DQEJBDEiBCDnrxgVJXhRNG2bFOy5pFgySWa/q6bhLgXIz3q8
# 1GmggzANBgkqhkiG9w0BAQEFAASCAgCJgsFuhiqIIbBUKJATGrGCvE7XGU0Xu35N
# 671XJUqFeQcNMyR/G/mUlQnSEgo2+ywLd/r0tGvsKiPDa2XAe5c2e7avS/2Qw235
# CujYlAWzYwvXBFIzjdXS9A9XQI6/7l//UtOBjg2RpCapZMr1pkOvyfXarhuLd8sC
# 8/3WV4agFbnl+NFHc5i+/rHe4qhjICMPEH4TsIdFhIa+Facb3y0moPcHZK9S2rGt
# zjSWr3Vsd+G4TAI3oHvuAG6QeyLO0hQFrU9aUtVVZa5DJ0QrDBT4dFfsGXUe2swd
# qAzCBaoO6LQO8k7BHRBCoNa7CVyf/65j7k67ks8P8h3J8h5eUyMRkzXOyQSrPKyk
# Xqeml7mMjYPzkVmenZiSAG4Xe65s/02HEdY++0t4IJDlA3Ucqir2VICK4KQ3BTN8
# kJSxG972sbtwQRck7xdedKeYaiwK+jjniwuQPBAeiEAdrc/ykfdOWRAzNt798Pvy
# ldd7iUAi0r4FgOtzc6BJ3tWSRKFIgAD3+paa76fc7mNIXpgDizIJyXyX6MDQ601M
# /K+vnz6g7FPSsyb2oMu+YXPSZBhuUI4fyb8jM4/Lx+942W/QJb+nQ+ex5KBirl58
# dka6KMWhd0VNnuR4+YE7cxq8gj7OlIkoCPEkepWq4VZ66u0j00uXH3UqI2bQ3sEF
# a76JwqCl6w==
# SIG # End signature block
