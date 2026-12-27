#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    function New-Folder { $path = Join-Path $TestDrive ([guid]::NewGuid().ToString('N')); [void](New-IadCollection -Source (Get-TestSource) -Path $path); return $path }
    function Edit-Manifest { param([string]$Path, [scriptblock]$Change) $file = Join-Path $Path 'manifest.json'; $m = Read-IadJsonFile $file; & $Change $m; Save-IadJsonFile $file $m }
    $ruleSet = Get-IadRuleSet
    # Fixed fictitious password, lowest number of iterations: tests only.
    $password = ConvertTo-SecureString 'Fictitious-Password-1' -AsPlainText -Force # secret-scan:allow
    $protection = New-IadPasswordProtection -Password $password -Iterations 100000
}

Describe 'Folder collection' {
    It 'is read without problem' { $c = Read-IadCollection (New-Folder); $c.Problems.Count | Should -Be 0; $c.Incomplete | Should -BeFalse; $c.Objects.Count | Should -Be 12 }
    It 'reports a <Case> object and never gives Compliant for its type' -ForEach @(
        @{ Case = 'changed'; Break = { param($f) Add-Content $f ' ' } }
        @{ Case = 'missing'; Break = { param($f) Remove-Item $f } }
        @{ Case = 'truncated'; Break = { param($f) Set-Content $f '{ "iad":' } }
    ) {
        $path = New-Folder
        & $Break (Get-ChildItem (Join-Path $path 'items\EndpointSecurityPolicy') -Filter 'HYPERLINK*' | Select-Object -First 1 -Expand FullName -ErrorAction Stop)
        $c = Read-IadCollection $path
        $c.Incomplete | Should -BeTrue; $c.Problems.code | Should -Contain 'DamagedObject'; $c.Objects.Count | Should -Be 11
        (Get-TestResult (New-IadAssessment $c $ruleSet) 'IAD-SEC-004').result | Should -Be 'NotEvaluated'
    }
    It 'reports a type missing from the manifest' {
        $path = New-Folder; Edit-Manifest $path { param($m) $m.types = @($m.types | Where-Object key -NE 'PowerShellScript'); $m.items = @($m.items | Where-Object typeKey -NE 'PowerShellScript') }
        $c = Read-IadCollection $path
        $c.Problems.code | Should -Contain 'TypeMissing'; (Get-TestResult (New-IadAssessment $c $ruleSet) 'IAD-SCR-001').result | Should -Be 'NotEvaluated'
    }
    It 'reports an object removed from the list' { $path = New-Folder; Edit-Manifest $path { param($m) $m.items = @($m.items | Select-Object -SkipLast 1) }; $c = Read-IadCollection $path; $c.Problems.code | Should -Contain 'CountMismatch'; (Get-TestResult (New-IadAssessment $c $ruleSet) 'IAD-SCR-001').result | Should -Be 'NotEvaluated' }
    It 'an empty type holding objects is not trusted' { $path = New-Folder; Edit-Manifest $path { param($m) ($m.types | Where-Object key -EQ 'EndpointSecurityPolicy').state = 'Empty' }; (Read-IadCollection $path).Incomplete | Should -BeTrue }
    It 'reports a policy without its settings' { $s = Get-TestSource; (Get-TestType $s 'EndpointSecurityPolicy').objects[2].PSObject.Properties.Remove('settings'); (New-TestCollection $s $TestDrive).Problems.detail | Should -Contain "list 'settings' missing" }
    It 'reports damaged groups and a file not listed' { $path = New-Folder; Add-Content (Join-Path $path 'groups.json') ' '; Set-Content (Join-Path $path 'other.txt') 'x'; $c = Read-IadCollection $path; $c.Problems.code | Should -Contain 'DamagedGroups'; $c.Problems.code | Should -Contain 'UnlistedFile' }
    It 'never reads a file outside the collection' { $path = New-Folder; Set-Content (Join-Path $TestDrive 'outside.json') '{}'; Edit-Manifest $path { param($m) $m.items[0].file = '../outside.json' }; (Read-IadCollection $path).Problems.detail | Should -Contain 'file missing' }
    It 'refuses <Case> with exit code 4' -ForEach @(
        @{ Case = 'a newer format'; Change = { param($m) $m.schemaVersion = 99 } }, @{ Case = 'an old invalid format'; Change = { param($m) $m.schemaVersion = 0 } }
        @{ Case = 'another kind of file'; Change = { param($m) $m.kind = 'Other' } }, @{ Case = 'a manifest without items'; Change = { param($m) $m.PSObject.Properties.Remove('items') } }
    ) { $path = New-Folder; Edit-Manifest $path $Change; $e = $null; try { [void](Read-IadCollection $path) } catch { $e = $_ }; $e.Exception.Data['IadExitCode'] | Should -Be 4 }
    It 'refuses a folder that is not a collection' { $path = Join-Path $TestDrive 'empty'; [void](New-Item $path -ItemType Directory); { Read-IadCollection $path } | Should -Throw '*manifest.json*' }
}

Describe 'Encrypted collection' {
    BeforeAll { $archive = Join-Path $TestDrive 'c.iadenc'; [void](New-IadCollection -Source (Get-TestSource) -Path $archive -Protection $protection) }
    It 'gives the same objects, and writes no plaintext' {
        $c = Read-IadCollection $archive $protection
        $c.Encrypted | Should -BeTrue; $c.Objects.Count | Should -Be 12; $c.Problems.Count | Should -Be 0
        @(Get-ChildItem $TestDrive -Recurse -File | Where-Object Name -Match '\.(tmp|partial|zip)$').Count | Should -Be 0
        [Text.Encoding]::UTF8.GetString([IO.File]::ReadAllBytes($archive)) | Should -Not -Match 'Contoso|WIN-ASR'
    }
    It 'refuses at once a certificate whose key cannot decrypt' {
        $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=Fictitious', [Security.Cryptography.RSA]::Create(2048), 'SHA256', [Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $certificate = $request.CreateSelfSigned([DateTimeOffset]::Now.AddDays(-1), [DateTimeOffset]::Now.AddDays(1))
        (New-IadCertificateProtection -Certificate $certificate).Kind | Should -Be 'Certificate'
        InModuleScope SmartM365.IntuneAssessmentDesign.Protection -Parameters @{ Good = $certificate } {
            Test-IadCertificateDecrypt -Certificate $Good | Should -BeTrue
            # Without its private key, the certificate cannot decrypt.
            Test-IadCertificateDecrypt -Certificate ([Security.Cryptography.X509Certificates.X509CertificateLoader]::LoadCertificate($Good.RawData)) | Should -BeFalse
        }
        Mock -ModuleName SmartM365.IntuneAssessmentDesign.Protection Test-IadCertificateDecrypt { $false }
        { New-IadCertificateProtection -Certificate $certificate } | Should -Throw '*cannot decrypt*'
    }
    It 'refuses a wrong password' { $wrong = New-IadPasswordProtection -Password (ConvertTo-SecureString 'Fictitious-Password-2' -AsPlainText -Force) -Iterations 100000; { Read-IadCollection $archive $wrong } | Should -Throw } # secret-scan:allow
    It 'refuses a changed byte' { $bad = Join-Path $TestDrive 'bad.iadenc'; $b = [IO.File]::ReadAllBytes($archive); $b[$b.Length - 40] = $b[$b.Length - 40] -bxor 1; [IO.File]::WriteAllBytes($bad, $b); { Read-IadCollection $bad $protection } | Should -Throw }
    It 'refuses a cut archive' { $bad = Join-Path $TestDrive 'cut.iadenc'; $b = [IO.File]::ReadAllBytes($archive); [IO.File]::WriteAllBytes($bad, $b[0..($b.Length - 200)]); { Read-IadCollection $bad $protection } | Should -Throw }
    It 'refuses the archive of another tool' { $bad = Join-Path $TestDrive 'ibr.iadenc'; $b = [IO.File]::ReadAllBytes($archive); $b[1] = 66; $b[2] = 82; [IO.File]::WriteAllBytes($bad, $b); { Read-IadCollection $bad $protection } | Should -Throw }
    It 'works with a certificate' {
        $rsa = [Security.Cryptography.RSA]::Create(2048)
        $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=Fictitious', $rsa, 'SHA256', [Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $certificate = New-IadCertificateProtection -Certificate $request.CreateSelfSigned([DateTimeOffset]::Now.AddDays(-1), [DateTimeOffset]::Now.AddDays(1))
        (New-TestCollection (Get-TestSource) $TestDrive $certificate).Objects.Count | Should -Be 12
    }
    It 'is required for production' { $s = Get-TestSource; $s.tenant.environment = 'Production'; $e = $null; try { [void](New-IadCollection -Source $s -Path (Join-Path $TestDrive 'p')) } catch { $e = $_ }; $e.Exception.Data['IadExitCode'] | Should -Be 5; (New-TestCollection $s $TestDrive $protection).Encrypted | Should -BeTrue }
}

Describe 'Assessment file' {
    BeforeAll { $assessment = New-TestAssessment (Get-TestSource) $TestDrive; $set = New-IadDecisionSet $assessment.assessmentId }
    It 'is read back from a folder and from an archive' {
        foreach ($p in $null, $protection) { $path = Join-Path $TestDrive ('a' + [bool]$p + $(if ($p) { '.iadenc' })); [void](Save-IadAssessment $assessment $set $path $p); (Read-IadAssessment $path $p).Assessment.recommendations.Count | Should -Be $assessment.recommendations.Count }
    }
    It 'refuses a production assessment in clear' { $copy = Copy-IadJsonValue $assessment; $copy.collection.tenant.environment = 'Production'; { Save-IadAssessment $copy $set (Join-Path $TestDrive 'prod') $null } | Should -Throw '*always encrypted*' }
    It 'refuses a clear file when the environment is <_>' -ForEach 'production', 'Unknown', '' {
        $copy = Copy-IadJsonValue $assessment; $copy.collection.tenant.environment = $_; { Save-IadAssessment $copy $set (Join-Path $TestDrive 'u') $null } | Should -Throw '*always encrypted*'
        $s = Get-TestSource; $s.tenant.environment = $_; { New-IadCollection -Source $s -Path (Join-Path $TestDrive 'u2') } | Should -Throw '*always encrypted*'
    }
    It 'refuses an id that could change the folder' { $copy = Copy-IadJsonValue $assessment; $copy.assessmentId = '..\..\x'; $path = Join-Path $TestDrive 'id'; [void](Save-IadAssessment $copy (New-IadDecisionSet '..\..\x') $path $null); { Read-IadAssessment $path } | Should -Throw '*id of the assessment*' }
    It 'refuses the decisions of another assessment' { $path = Join-Path $TestDrive 'mix'; [void](Save-IadAssessment $assessment (New-IadDecisionSet 'A-other') $path $null); { Read-IadAssessment $path } | Should -Throw '*another assessment*' }
    It 'refuses a collection' { { Read-IadAssessment (New-Folder) } | Should -Throw }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAoU+lMKZiP2dyz
# MD1HiHEaZWNVOdbl6Gm4asOD7S2l5KCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDBzBbzdWVvjUNYg1FaQI/Zpg0U8+HFPukrEIndIvd3+MA0GCSqG
# SIb3DQEBAQUABIIBgJeVxQktCGU5VnnCJrjUp2UhtiPteSz1p3CuXA+Fm5MHl8xB
# m3pm0amWyM08q8+CSo2wQoZjDA5fbhmdt0i2LyBGT1OLI8HjpLTB3Q1KclqrKg5x
# kv2q7qAmowcW+DBfQSOe37EXY9QjgatzkbhzGTU3RUysaKTOFf/RQ51dg2FaDbL4
# BBB+YNRL5uFJfq8ySO63zRzp0fm3/TOOhIORbQIB56pnzC/9qDRvTQ6pZg3Ayfap
# /F8Wj//Gr6TQ9B4Aj8FxkqzkDrs7MPkSeBzEjb7niYFfG570CUTY4qyM9cFtyxlh
# tckvM5GhQ+Mt7BF1RIJqPng/MP2FFtN60GJATAuYDPF2/tcfgK8/gszM8ZXFhHdv
# WNG8whJYl8dgktk3I7Iyj7sbyF4feFopQC6poh/OI/PKA4DzBvJZ4qAd95l3CnLU
# jEP6L7doqmhuMF5fKC49WazCPMIuXOpQO1e5+Ticll7De4DZQrwFczktovov900Z
# dcv5x7QhGsycUSeVqKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwODUx
# MjhaMC8GCSqGSIb3DQEJBDEiBCCzEk7/8oriGvH9ZmBkcbX7V8Gt/z7PTTV+bNWs
# JW6QBTANBgkqhkiG9w0BAQEFAASCAgAJbXc7JqZF22P5wLH///e4tukFXkClross
# JZUJTyH1LpyoV/C6ZUlo+2tFQVDzrW1QZprp4mqp9IE/36XeKHsVooLR64FgYVSx
# 2PdC32dV/GvYMiqlvxaLm48lNBwzBB/azKu+LRHn9MwC8SKU5ReEgisQFnuz1CJP
# PMstjJexqmwnX6kr+vHJFIp/3ARL3Rk8aJyfrJvzQ3T75AgfLuVOXvq0YDbKUzg5
# Si47xjScp8zBPHPz44uGF9IKVuEtZhO0S4M2HYuudKzUHQayqAfi2ZQdyhugEEsm
# Tzr9HAMN+2r0ot+1E9oo26+PCXJbX7s5n7dqKoPmgMDpg20MvUwt7mS8wVXeCkDf
# 1lMepDu7ZNi9gg+23hRBERQE+pQy3hosjkq6ORWbuZmUoN6m4ubTzfOWwY225eSC
# TLSJDhzCDHTa5ufAnLmALlVb3Qmp+SgXfHB3gR7C13rTUtKUpNMskK1RdJPYxtDE
# 4xJUw00cpvt8wSh1JZFEplu10e5gtw9DUW0kVbo66AgqzErjF1zt8nE9V6slfAwC
# /AWOt/JDvI2yWl1Mh2f2X7D1xj/jVqHLvUG2XUk+U2kaV++t3Z8OwUWa0h6WDGkj
# w+P397Cl7awQuAu/HQHu+pURjdY33UENnntsO9jsZ9LnCpXEZ7BZGxtZUl5y+28g
# JeZq4AytTQ==
# SIG # End signature block
