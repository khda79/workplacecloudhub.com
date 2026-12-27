#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests for SmartM365.IntuneBackupRecovery.Graph.psm1. The transport is replaced;
    no network request is sent.

.VERSION
    0.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Core.psm1') -Force
    Import-Module (Join-Path $script:AppRoot 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1') -Force
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 3 -SleepMultiplier 0
}

AfterAll { Set-IbrGraphTransport -Transport $null }

Describe 'Requests' {
    It 'retries on HTTP 429 and returns the parsed response' {
        $script:Calls = 0
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            $script:Calls++
            if ($script:Calls -lt 3) { throw (New-IbrFakeHttpException -StatusCode 429 -RetryAfterSeconds 7) }
            return '{"id":"1","lastModifiedDateTime":"2026-11-02T08:15:30.1234567Z"}'
        }
        $result = Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/x/1' -Step 'Test'
        $script:Calls | Should -Be 3
        $result.lastModifiedDateTime | Should -Be '2026-11-02T08:15:30.1234567Z'
    }

    It 'stops after MaxRetries and reports the status and the step' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) throw (New-IbrFakeHttpException -StatusCode 503) }
        { Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/x' -Step 'StepName' } | Should -Throw '*[StepName]*HTTP 503*'
    }

    It 'does not retry on HTTP 403 and exposes the status code' {
        $script:Calls = 0
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) $script:Calls++; throw (New-IbrFakeHttpException -StatusCode 403) }
        $caught = $null
        try { Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/x' } catch { $caught = $_ }
        $script:Calls | Should -Be 1
        Get-IbrGraphErrorStatus -ErrorRecord $caught | Should -Be 403
    }

    It 'uses the v1.0 base for Api v1.0 and keeps absolute URIs' {
        Resolve-IbrGraphUri -Uri '/groups' -Api 'v1.0' | Should -Be 'https://graph.microsoft.com/v1.0/groups'
        Resolve-IbrGraphUri -Uri 'https://graph.microsoft.com/beta/x?$skiptoken=1' | Should -Be 'https://graph.microsoft.com/beta/x?$skiptoken=1'
    }

    It 'computes the retry delay from Retry-After, otherwise exponential with a cap' {
        Get-IbrRetryDelaySeconds -Attempt 1 -RetryAfterSeconds 12 | Should -Be 12
        Get-IbrRetryDelaySeconds -Attempt 3 -RetryAfterSeconds $null | Should -Be 8
        Get-IbrRetryDelaySeconds -Attempt 10 -RetryAfterSeconds $null | Should -Be 60
    }
}

Describe 'Object not found on a read by id' {
    BeforeAll {
        $script:PolicyId = 'f1e2d3c4-0000-4000-8000-000000000001'
        function Get-NotFoundError {
            param([string]$Method = 'GET', [string]$Uri, [int]$StatusCode, [string]$Code)
            $message = if ($Code) { '{"error":{"code":"' + $Code + '","message":"Fake"}}' } else { 'Fake' }
            $newError = ${function:New-IbrFakeHttpException}
            Set-IbrGraphTransport -Transport { param($M, $U, $B) throw (& $newError -StatusCode $StatusCode -Message $message) }.GetNewClosure()
            try { [void](Invoke-IbrGraphRequest -Method $Method -Uri $Uri -MaxRetries 0); throw 'expected an error' }
            catch { return $_ }
        }
    }
    AfterAll { Set-IbrGraphTransport -Transport $null }

    It 'treats HTTP 404 as an absent object' {
        $err = Get-NotFoundError -Uri "/deviceManagement/configurationPolicies/$($script:PolicyId)" -StatusCode 404
        Get-IbrGraphErrorStatus -ErrorRecord $err | Should -Be 404
        Test-IbrGraphObjectNotFound -ErrorRecord $err -Id $script:PolicyId | Should -BeTrue
    }

    It 'treats HTTP 400 with the exact code ResourceNotFound on the GET of that id as an absent object' {
        $err = Get-NotFoundError -Uri "/deviceManagement/configurationPolicies/$($script:PolicyId)" -StatusCode 400 -Code 'ResourceNotFound'
        Get-IbrGraphErrorStatus -ErrorRecord $err | Should -Be 400
        $err.Exception.Data['GraphErrorCode'] | Should -Be 'ResourceNotFound'
        Test-IbrGraphObjectNotFound -ErrorRecord $err -Id $script:PolicyId | Should -BeTrue
    }

    It 'reads the code from the full HTTP dump that the Graph SDK puts in ErrorDetails' {
        foreach ($case in @(@{ Code = 'ResourceNotFound'; Expected = $true }, @{ Code = 'BadRequest'; Expected = $false })) {
            $dump = "GET https://graph.microsoft.com/beta/deviceManagement/configurationPolicies/$($script:PolicyId)`r`nHTTP/2.0 400 Bad Request`r`nrequest-id: 00000000-0000-4000-8000-0000000000aa`r`nContent-Type: application/json`r`n`r`n" + '{"error":{"code":"' + $case.Code + '","message":"{\r\n  \"_version\": 3,\r\n  \"Message\": \"An error has occurred\"\r\n}","innerError":{"date":"2026-12-19T08:25:06"}}}'
            Set-IbrGraphTransport -Transport {
                param($M, $U, $B)
                # As Invoke-MgGraphRequest does: the same HTTP dump in the exception message and in ErrorDetails.
                $record = [Management.Automation.ErrorRecord]::new([Exception]::new($dump), 'GraphError', 'InvalidOperation', $null)
                $record.ErrorDetails = [Management.Automation.ErrorDetails]::new($dump)
                throw $record
            }.GetNewClosure()
            $err = $null
            try { [void](Invoke-IbrGraphRequest -Method GET -Uri "/deviceManagement/configurationPolicies/$($script:PolicyId)" -MaxRetries 0) } catch { $err = $_ }
            Get-IbrGraphErrorStatus -ErrorRecord $err | Should -Be 400
            $err.Exception.Data['GraphErrorCode'] | Should -Be $case.Code
            Test-IbrGraphObjectNotFound -ErrorRecord $err -Id $script:PolicyId | Should -Be $case.Expected -Because "code $($case.Code)"
        }
    }

    It 'keeps HTTP 400 with another code, or without a code, as a real error' {
        foreach ($code in @('BadRequest', 'resourcenotfound', 'ResourceNotFoundX', '')) {
            $err = Get-NotFoundError -Uri "/deviceManagement/configurationPolicies/$($script:PolicyId)" -StatusCode 400 -Code $code
            Get-IbrGraphErrorStatus -ErrorRecord $err | Should -Be 400
            Test-IbrGraphObjectNotFound -ErrorRecord $err -Id $script:PolicyId | Should -BeFalse -Because "code '$code'"
        }
    }

    It 'limits HTTP 400 ResourceNotFound to the GET of the object itself' {
        $child = Get-NotFoundError -Uri "/deviceManagement/configurationPolicies/$($script:PolicyId)/settings" -StatusCode 400 -Code 'ResourceNotFound'
        $child.Exception.Data['GraphErrorCode'] | Should -Be 'ResourceNotFound' -Because 'the error must really be a 400 ResourceNotFound'
        Test-IbrGraphObjectNotFound -ErrorRecord $child -Id $script:PolicyId | Should -BeFalse -Because 'a child collection is not the object'
        $other = Get-NotFoundError -Uri '/deviceManagement/configurationPolicies/b0000000-0000-4000-8000-000000000002' -StatusCode 400 -Code 'ResourceNotFound'
        Test-IbrGraphObjectNotFound -ErrorRecord $other -Id $script:PolicyId | Should -BeFalse -Because 'another id was read'
        $write = Get-NotFoundError -Method DELETE -Uri "/deviceManagement/configurationPolicies/$($script:PolicyId)" -StatusCode 400 -Code 'ResourceNotFound'
        Test-IbrGraphObjectNotFound -ErrorRecord $write -Id $script:PolicyId | Should -BeFalse -Because 'only a read counts'
        Test-IbrGraphObjectNotFound -ErrorRecord ([Exception]::new('no status')) -Id $script:PolicyId | Should -BeFalse
    }
}

Describe 'Request journal and read-only plan' {
    AfterEach { Stop-IbrGraphRequestJournal -Confirm:$false; Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false }

    It 'journals method, path, query and outcome of every request, never the body' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) if ($Uri -like '*missing*') { throw (New-IbrFakeHttpException -StatusCode 404) }; '{"value":[]}' }
        Start-IbrGraphRequestJournal -Confirm:$false
        $null = Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/configurationPolicies?$top=5'
        { Invoke-IbrGraphRequest -Method POST -Uri '/missing' -Body @{ secret = 'FakeJournalSecret' } } | Should -Throw
        $journal = @(Get-IbrGraphRequestJournal)
        $journal.Count | Should -Be 2
        $journal[0].path | Should -Be '/beta/deviceManagement/configurationPolicies'
        $journal[0].query | Should -Be '?$top=5'
        $journal[0].outcome | Should -Be 'OK'
        $journal[1].method | Should -Be 'POST'
        $journal[1].outcome | Should -Be 'HTTP 404'
        ($journal | ConvertTo-Json -Depth 5) | Should -Not -BeLike '*FakeJournalSecret*'
        Stop-IbrGraphRequestJournal -Confirm:$false
        @(Get-IbrGraphRequestJournal).Count | Should -Be 0
    }

    It 'refuses every write in a read-only session before the transport, and the journal shows nothing sent' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) '{}' }
        Start-IbrGraphRequestJournal -Confirm:$false
        Set-IbrGraphSessionMode -Mode ReadOnly -Confirm:$false
        foreach ($method in 'POST', 'PATCH', 'PUT', 'DELETE') { { Invoke-IbrGraphRequest -Method $method -Uri '/deviceManagement/configurationPolicies' -Body @{} } | Should -Throw '*read only*' }
        @(Get-IbrGraphRequestJournal).Count | Should -Be 0
    }

    It 'gives the real reason of a read-only refusal, never a certificate for a delegated dry run' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) '{}' }
        Set-IbrGraphSessionMode -Mode ReadOnly -Confirm:$false
        $caught = $null
        try { Invoke-IbrGraphRequest -Method PUT -Uri '/deviceManagement/configurationPolicies/1' -Body @{} } catch { $caught = $_.Exception }
        $caught.Message | Should -BeLike '*read only (plan, dry run or simulation)*Nothing was written*'
        $caught.Message | Should -Not -BeLike '*certificate*'
        Set-IbrGraphSessionMode -Mode ReadOnly -Reason 'custom reason' -Confirm:$false
        { Invoke-IbrGraphRequest -Method DELETE -Uri '/deviceManagement/configurationPolicies/1' } | Should -Throw '*read only (custom reason)*'
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
        Set-IbrGraphSessionMode -Mode ReadOnly -Confirm:$false
        { Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/configurationPolicies' -Body @{} } | Should -Throw '*read only (plan, dry run or simulation)*'
        Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    }

    It 'makes the command-line plan read only and journals its requests' {
        $cli = Get-Content -LiteralPath (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'SmartM365-IntuneBackupRecovery.ps1') -Raw
        $cli | Should -Match "(?s)Start-IbrGraphRequestJournal.*if \(\`$Action -eq 'Plan' -or \`$DryRun\) \{\s+# A plan only reads.*Set-IbrGraphSessionMode -Mode ReadOnly"
        $cli | Should -Match '(?s)finally \{\s+\$journal = @\(Get-IbrGraphRequestJournal\)'
    }
}

Describe 'Collections' {
    It 'follows @odata.nextLink across pages' {
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if ($Uri -like '*skiptoken=2') { return '{"value":[{"id":"3"}]}' }
            return '{"value":[{"id":"1"},{"id":"2"}],"@odata.nextLink":"https://graph.microsoft.com/beta/items?$skiptoken=2"}'
        }
        (@(Get-IbrGraphCollection -Uri '/items') | ForEach-Object id) | Should -Be @('1', '2', '3')
    }

    It 'returns an empty array for an empty collection' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) '{"value":[]}' }
        @(Get-IbrGraphCollection -Uri '/items').Count | Should -Be 0
    }

    It 'stops when Graph returns the same nextLink twice' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) '{"value":[{"id":"1"}],"@odata.nextLink":"https://graph.microsoft.com/beta/items?$skiptoken=same"}' }
        { Get-IbrGraphCollection -Uri '/items' } | Should -Throw '*same @odata.nextLink twice*'
    }

    It 'rejects a response that is not a collection' {
        Set-IbrGraphTransport -Transport { param($Method, $Uri, $Body) '{"id":"1"}' }
        { Get-IbrGraphCollection -Uri '/items' } | Should -Throw '*not a collection*'
    }
}

Describe 'Sign-in mode' {
    It 'resolves <Expected>' -ForEach @(
        @{ Profile = @{ AuthMode = 'Certificate'; DelegatedSignIn = 'Auto'; ClientId = 'x' }; DeviceCode = $false; Expected = 'Certificate' }
        @{ Profile = @{ AuthMode = 'Delegated'; DelegatedSignIn = 'Auto'; ClientId = 'x' }; DeviceCode = $false; Expected = 'Browser' }
        @{ Profile = @{ AuthMode = 'Delegated'; DelegatedSignIn = 'Auto'; ClientId = '' }; DeviceCode = $false; Expected = 'Wam' }
        @{ Profile = @{ AuthMode = 'Delegated'; DelegatedSignIn = 'Browser'; ClientId = 'x' }; DeviceCode = $true; Expected = 'DeviceCode' }
    ) {
        Resolve-IbrSignInMode -TenantProfile ([pscustomobject]$Profile) -UseDeviceCode:$DeviceCode | Should -Be $Expected
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB1Evy0yyqf9ywX
# qJevn6bpSi5ZyH3WHO1Yu51NSS9r1qCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEID+82CDBXJTszWz02aw/4pABfQFKIUum7TjHE7XV21yTMA0GCSqG
# SIb3DQEBAQUABIIBgJ0ofYZGvLnObjeZrtTvi65V0y/KQ8Esa82PmuYNq8a4Otao
# OcM5MSyDVtmElaH2MXE708AyVSvLYsiZJKAm9hRzaD8kPfTR2Z2hCjjMrrAKh2Hn
# qzO1Aw+O0z0ikgPTU25+QfYDDp4Cpb1vN9TDVLNcgRuY0z4OyVVXvFcIzrfNfm+x
# Irt7wLpPK8FHbNianwRgzmbfgxG9hgBX1r1OpyPhaROi+X6v9+mnzHqETziOqDF/
# 3CX5nsttWnvsyhgtITvnnYPE9HV3tNQ0JRBt/pSCXX/bldZPh9+YfuyQkzFLHbAE
# CdNpeQHJZhk+dFnUbHpHLjukjQW+xx+SEu6pbeERWxjQt8Q/uT3A9P2yShGJTjYU
# YT4rmMnCkpAoo96BUURi23XOsA2LnEomi7Om2MymxU4XFH4LaaOASYLHtDpfF+N/
# GXHKnon4KdiTUE1noGGVR6xxuNkZrZnm+x+VpV9j5g7591Mrwq1MrZAaU++aLzws
# ZCVR3zeA+5jeiJfAbqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTFaMC8GCSqGSIb3DQEJBDEiBCCp7gv6jsjESvwIptdm8yWKGUHp0b3uON2EFoMg
# YhaO8DANBgkqhkiG9w0BAQEFAASCAgB8h9CAN+ftS3IKdJeDfkCKPfr8t73laFqI
# gsReQqo/wqsIMOe2A3loyLacBmsmsL1KPeYPM4WQ+jmP0OeKlt8nXOafuRFOtU+5
# +f4WfmhEILSiyEa/g02SaqzY2STeZrwteZNI/wPhC5AUwJRqMTQjBjAFDbCf2wPW
# FM4konZs7+PnhKZf39VkdJYq1uRWgTaPSdxwF8puiStTJCaeTfIido1vFDcG4KeN
# L6GB+aH10tN5/D5S2h+T5Kp3R1of94sjkgmX1XOAD6w9ARt6rgmXve0SNJyCIN6T
# /DC/k0y8CZDa0HHL+ZvIfQVFoOLeknMa4gCqvnnuN3NC0anBKKzdbZ1TCdDMY83f
# MoPjsC8Ld2wDghFVI8WD8rwuUS694tDTxkq28XnPYyOwbyMDaBI92SZt6b0PHxpB
# EqxtQBJDP2MzREIHwh1acfae23tk/yidH7YDZGXyTP6OJ2NBbrlQW61i5YlyrcGa
# WO9ukzSZdFM67NB0wS5jmkxjkOIhsPeKZKs+TJ2+AKchjqhreVUodTmjVY25af6g
# ZKHOOWL6q5r1f9plYaV1Ge9ZPaP+FyG2SNOsPzkz1mqUyVXvIp2ty4aki67FgevM
# t9sqiS48bNsjJ3vZvnbzZ39RS9MNGpPaFsKeUZTLv3SI4DnHsr/4tM8iPJqpK2dm
# wOYs5G+riA==
# SIG # End signature block
