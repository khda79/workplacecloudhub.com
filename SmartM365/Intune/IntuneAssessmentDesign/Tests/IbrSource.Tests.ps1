#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.TestHelpers.psm1') -Force
    Import-Module (Join-Path $PSScriptRoot '..\Modules\SmartM365.IntuneAssessmentDesign.IbrSource.psm1') -Force
    $protection = New-IadPasswordProtection -Password (ConvertTo-SecureString 'Fictitious-Password-1' -AsPlainText -Force) -Iterations 100000 # secret-scan:allow
    # The first 41 types are the ones of a backup 1.0.0.
    $backupTypes = @((Get-IadCatalog).types | Where-Object id -LE 41)
    function New-Backup {
        # Fictitious backup, in the format of the other tool, made from the fictitious tenant.
        param([int]$Schema = 3, [string[]]$Without = @(), [scriptblock]$Change)
        $source = Get-TestFullSource; $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N')); [void][IO.Directory]::CreateDirectory($root)
        $results = foreach ($type in $backupTypes) {
            if ($type.key -in $Without) { continue }
            $objects = @((Get-TestType $source $type.key).objects); $n = 0
            foreach ($object in $objects) {
                $n++; $base = "$($type.key)/item$n"; $list = ''
                if ($object.PSObject.Properties['assignments']) { $list = "item$n.assignments.json"; Save-IadJsonFile (Join-Path $root "$base.assignments.json") ([ordered]@{ typeKey = $type.key; sourceId = $object.id; assignments = @($object.assignments) }); $object.PSObject.Properties.Remove('assignments') }
                Save-IadJsonFile (Join-Path $root "$base.json") ([ordered]@{ ibr = [ordered]@{ typeKey = $type.key; sourceId = $object.id; odataType = (Get-IadPropertyText $object '@odata.type'); endpoint = $type.endpoints[0].path; assignmentsFile = $list; sideFiles = @() }; object = $object })
            }
            [ordered]@{ key = $type.key; status = 'Exported'; count = $objects.Count; excluded = 0; failed = 0; errors = @() }
        }
        $names = [ordered]@{}; foreach ($group in $source.groups) { $names[$group.id] = [ordered]@{ resolved = $true; displayName = $group.displayName; groupTypes = @(); membershipRule = (Get-IadPropertyText $group 'membershipRule') } }
        $names['00000000-0000-4000-8000-00000000dead'] = [ordered]@{ resolved = $false; displayName = ''; reason = 'x' }
        Save-IadJsonFile (Join-Path $root 'references.json') ([ordered]@{ Group = $names })
        Set-Content (Join-Path $root 'secrets.json') 'NEVER-READ-THIS'
        $files = foreach ($file in Get-ChildItem $root -Recurse -File) { [ordered]@{ path = [IO.Path]::GetRelativePath($root, $file.FullName).Replace('\', '/'); sha256 = (Get-FileHash $file.FullName).Hash; size = $file.Length } }
        $manifest = [pscustomobject]@{ backupSchemaVersion = $Schema; toolName = 'x'; toolVersion = '1.0.0'; createdUtc = '2026-12-20T08:00:00Z'; tenantId = '00000000-0000-4000-8000-000000000001'; tenantDisplayName = 'Contoso'; status = 'Complete'; types = @($results); unclassified = @(); files = @($files) }
        if ($Change) { & $Change $manifest $root }
        Save-IadJsonFile (Join-Path $root 'manifest.json') $manifest
        return $root
    }
    function Get-ImportedCollection { param([string]$Path) $result = Import-IadBackup -Path $Path -Protection $protection -DataRoot (Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))); return (Read-IadCollection -Path $result.Path -Protection $protection) }
    function Get-ExitCode { param([scriptblock]$Code) try { [void](& $Code) } catch { return $_.Exception.Data['IadExitCode'] } return 0 }
}

Describe 'Import of a backup' {
    It 'gives the same results as the collection of the same tenant' {
        $collection = Get-ImportedCollection (New-Backup); $rules = Get-IadRuleSet
        $collection.Problems.Count | Should -Be 0; $collection.Manifest.createdAt | Should -Be '2026-12-20T08:00:00Z'
        @($collection.Types.Values | Where-Object State -EQ 'NotInSource').Count | Should -Be 18; $collection.Types['VppToken'].State | Should -Be 'NotInSource'
        $source = Get-TestFullSource; $source.PSObject.Properties.Remove('managedPlatforms')
        foreach ($type in $source.types) { if ($type.key -notin $backupTypes.key) { $type.state = 'NotInSource'; $type.objects = @() } }
        $expected = New-TestAssessment $source $TestDrive; $actual = New-IadAssessment $collection $rules
        foreach ($finding in $expected.findings) { (Get-TestResult $actual $finding.ruleId).result | Should -Be $finding.result -Because $finding.ruleId }
        $actual.recommendations.recommendationId | Should -Be $expected.recommendations.recommendationId
        @($collection.Groups.Values | Where-Object displayName -EQ '').Count | Should -Be 0; $collection.Groups.Count | Should -Be @($source.groups).Count
        (Get-TestResult $actual 'IAD-CON-001').result | Should -Be 'NotEvaluated'
        ConvertTo-IadJson (New-IadDesignDocument $actual (New-IadDecisionSet $actual.assessmentId) AsIs en) | Should -Match 'from a backup of Smart Intune Backup'
    }
    It 'never opens the file of secrets, and changes nothing in the backup' {
        $path = New-Backup; $before = Get-ChildItem $path -Recurse -File | Get-FileHash | ForEach-Object Hash
        $lock = [IO.File]::Open((Join-Path $path 'secrets.json'), 'Open', 'Read', 'None')
        try { (Get-ImportedCollection $path).Problems.Count | Should -Be 0 } finally { $lock.Dispose() }
        Get-ChildItem $path -Recurse -File | Get-FileHash | ForEach-Object Hash | Should -Be $before
    }
    It 'reads format <_>' -ForEach 1, 2, 3 { (Get-ImportedCollection (New-Backup -Schema $_ -Without 'TenantSetting', 'ReusableSetting')).Types['TenantSetting'].State | Should -Be 'NotInSource' }
    It 'refuses <Case> with exit code 4' -ForEach @(
        @{ Case = 'a newer format'; Change = { param($m) $m.backupSchemaVersion = 4 } }, @{ Case = 'another manifest'; Change = { param($m) $m.PSObject.Properties.Remove('backupSchemaVersion') } }, @{ Case = 'a manifest without types'; Change = { param($m) $m.PSObject.Properties.Remove('types') } }
    ) { $path = New-Backup -Change $Change; Get-ExitCode { Read-IadBackupSource $path } | Should -Be 4 }
    It 'refuses an interrupted backup' { $path = New-Backup; Rename-Item $path 'x.partial'; Get-ExitCode { Read-IadBackupSource (Join-Path $TestDrive 'x.partial') } | Should -Be 4 }
    It 'reports <Case>, never as compliant' -ForEach @(
        @{ Case = 'a changed object'; Change = { param($m, $r) [void]$m; Add-Content (Join-Path $r 'EndpointSecurityPolicy\item1.json') ' ' } }
        @{ Case = 'a missing object'; Change = { param($m, $r) [void]$m; Remove-Item (Join-Path $r 'EndpointSecurityPolicy\item1.json') } }
        @{ Case = 'changed assignments'; Change = { param($m, $r) [void]$m; Add-Content (Join-Path $r 'EndpointSecurityPolicy\item1.assignments.json') ' ' } }
        @{ Case = 'an object out of the list'; Change = { param($m) $m.files = @($m.files | Where-Object path -NE 'EndpointSecurityPolicy/item1.json') } }
        @{ Case = 'a type read in part'; Change = { param($m) ($m.types | Where-Object key -EQ 'EndpointSecurityPolicy').status = 'Partial' } }
    ) {
        $collection = Get-ImportedCollection (New-Backup -Change $Change); $collection.Types['EndpointSecurityPolicy'].State | Should -Be 'Failed'; $collection.Incomplete | Should -BeTrue
        (Get-TestResult (New-IadAssessment $collection (Get-IadRuleSet)) 'IAD-SEC-004').result | Should -Not -Be 'Compliant'
    }
    It 'opens an encrypted backup in memory' {
        $path = New-Backup; $file = Join-Path $TestDrive 'backup.ibrenc'
        [void](Protect-IadCollectionFolder -Path $path -Protection $protection -DestinationPath $file); $bytes = [IO.File]::ReadAllBytes($file); $bytes[1] = [byte][char]'B'; $bytes[2] = [byte][char]'R'; [IO.File]::WriteAllBytes($file, $bytes)
        Test-IadBackupPath $file | Should -BeTrue; (Read-IadBackupHeader $file).protection.kind | Should -Be 'Password'
        (Get-ImportedCollection $file).Problems.Count | Should -Be 0; Get-ExitCode { Read-IadCollection -Path $file -Protection $protection } | Should -Be 4
        Get-ExitCode { Read-IadBackupSource $file (New-IadPasswordProtection -Password (ConvertTo-SecureString 'Fictitious-Password-2' -AsPlainText -Force) -Iterations 100000) } | Should -Be 4 # secret-scan:allow
    }
    It 'must be encrypted when the tenant is unknown' { $path = New-Backup; Get-ExitCode { Import-IadBackup -Path $path -Protection $null -DataRoot $TestDrive } | Should -Be 5; Test-IadBackupPath $path | Should -BeTrue; Test-IadBackupPath (New-Item (Join-Path $TestDrive 'empty') -ItemType Directory -Force).FullName | Should -BeFalse }
}

Describe 'The import is optional' {
    It 'no other file needs it' {
        $root = Split-Path $PSScriptRoot -Parent
        foreach ($file in Get-ChildItem (Join-Path $root 'Modules') -Filter '*.psm1') { if ($file.Name -notlike '*IbrSource*') { Get-Content $file.FullName -Raw | Should -Not -Match 'IbrSource' -Because $file.Name } }
        $copy = Join-Path $TestDrive 'app'; Copy-Item $root $copy -Recurse; Remove-Item (Join-Path $copy 'Modules\*IbrSource.psm1'); Remove-Item (Join-Path $copy '*.config.json')
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -NonInteractive -File (Join-Path $copy 'SmartM365-IntuneAssessmentDesign.ps1') -Action ValidateRules 2>&1 | Out-String; $LASTEXITCODE | Should -Be 0; $text | Should -Match 'Rules valid'
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -NonInteractive -File (Join-Path $copy 'SmartM365-IntuneAssessmentDesign.ps1') -Action Import -BackupPath x -OutputPath (Join-Path $TestDrive 'o') 2>&1 | Out-String; $LASTEXITCODE | Should -Be 1; $text | Should -Match 'optional'
        $text = & (Join-Path $PSHOME 'pwsh.exe') -NoProfile -NonInteractive -STA -File (Join-Path $copy 'SmartM365-IntuneAssessmentDesign-GUI.ps1') -ValidateOnly 2>&1 | Out-String; $LASTEXITCODE | Should -Be 0 -Because $text
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCzzYyGR1NvgMXf
# djK6gJrIVvyUOZeTWv0mf41lpAg7iqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIAIU26+U+7kz4PpfohSAWskTYSoL9/97xJLE9eGQLeaqMA0GCSqG
# SIb3DQEBAQUABIIBgEAKMTXdLfm0ryAcYsMFmssqdvgwXCV8W5NwGMoopP/l08D3
# jR9v8msruKIwc0zoxqkYLQNe3OW4YtKy1sQmMME0AZqpCf9b0uOclfYxaBiJ3BE9
# hJUe49sX05EOnRp3srXkImOPlRHU1EtetkW/1856B3CaBbaksKnaIscHSZHFW4ii
# OdOAeIxwFyGc2+DudjSbeFbnYven+QdDyJVPunxLS1UyoNWKc7GdIBx9qthSXoF4
# Vl+vxBbm4jQk62dCwhElx81bz6DmtVJtcv6rt0QvjRsUzm1r8ckuza8hNHeilB/f
# MXONTPr/DArTdOU2GQk80xKlmtX+3xH/5IfElzNURDk4PA1buDpALSRuqGwZB0AR
# FxuKBomChVk8820OTA9HK9LJz5ncR24ElbWQ0hA1a9Vsbf9H0dmrGentb8RVWRf4
# 6sRczVbOnZ9J/BF6A0/jHEK3y/EoHpev6ltcaouG+TLgarHlxmJ8ayGEXCH267Vr
# AlmMIXjbcRUqZEoAfaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwODUx
# MjlaMC8GCSqGSIb3DQEJBDEiBCBMobUtjBWhBH6Ir85thnV6VboOs+phtKNYkdm8
# HRTewTANBgkqhkiG9w0BAQEFAASCAgA94JRAsdvROTNJF5n3WIUhHnEcnlxP0UuB
# ZtMm8odDilXibv3byLKH9V/j+EvJBIw/vfgcCqwheZScQ0xgOtzziYPxXivr7TSe
# g/nO1spFCkJ/BUmsU7HO1UisUh7XxJ/OzlkXDTw3SRuDBYKPOcZtE+DFJ90zUOh6
# qbRolVoGdX0+s8tloj22jbKLFJmEkEtxdiloaRamaGH0VAtgcJ/F0yYjQWod/9CV
# Mn2nxhQ/YluyeVXL99JJc0zMftGTLu05ZzUcbsHnaqqEDAeCuAEkSrBdXQ69Xt1t
# fCo+4xVzK47H9T+K89d6RuNV7UoSFlrMOeWaz3H6VlkVC69dBo8TpfA1L8JfCBpY
# AJ4LXrnixOlRxCv47N3xmDlPfZCQMPWb/Ok0oRlQEssO5E880MLBlJEqNEWMAj1p
# KDmJQTpWlKong4aBtIskjDK2qVAd3kyluCaPz/8WAU1V6Wu2809SlxCgf7vHfAcV
# ClxqrNq5tOPruGyEOxNOQC91yv3SdCl0f4F+2ZZ7Hy3x5/68Ygkr+F5Uf0hCHsVQ
# atMYrXDv0Or9ZEf0VMGpD444r/z9T+JZyING7VeelSoIN1FhBJjTjD6RBwF1PnAF
# Sa+nal9Aq7Jd40y8NHhlorByqNp7dNff+O4ihNQPIWoZwb0n+ksm9hvAp8s1pCFS
# dhiDTDxT/g==
# SIG # End signature block
