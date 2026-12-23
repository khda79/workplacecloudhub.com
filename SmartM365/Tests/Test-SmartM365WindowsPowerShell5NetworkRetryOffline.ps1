<#
.SYNOPSIS
    Offline checks of the network retries in the Windows PowerShell 5 Core module and of the Autopatch export wait.
    Graph is mocked: no network, authentication or tenant access.
.VERSION
1.0.0
#>
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$workRoot = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-Ps5Retry-{0}' -f [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $workRoot -Force | Out-Null
$global:SmartM365GlobalConfig = [pscustomobject]@{ ProfileKey = 'synthetic'; TenantKey = 'synthetic'; OrganizationKey = 'contoso'; MailTenantName = 'CONTOSO'; DataAllRootPath = $workRoot }
$global:LogTextFile = Join-Path $workRoot 'test.log'
Import-Module (Join-Path $root 'Modules\SmartM365.Core\Compatibility\WindowsPowerShell5\SmartM365-WindowsPowerShell5.psd1') -MinimumVersion '1.0.79' -Force
$module = Get-Module SmartM365-WindowsPowerShell5
$script:checks = 0
function Check([bool]$Condition, [string]$Message) { if (-not $Condition) { throw "FAILED: $Message" }; $script:checks++ }

try {
    & $module {
        $script:Answers = New-Object System.Collections.Queue
        $script:Calls = 0
        $script:Slept = @()
        $script:Logs = @()
        function script:Start-Sleep { param([int]$Seconds) $script:Slept += $Seconds }
        function script:WriteLog { param($Message, $Level) $script:Logs += [pscustomobject]@{ Message = $Message; Level = $Level } }
        function script:Next-Answer { $script:Calls++; $answer = $script:Answers.Dequeue(); if ($answer -is [Exception]) { throw $answer }; $answer }
        function script:Invoke-MgGraphRequest {
            [CmdletBinding()] param($Method, $Uri, $Body, $ContentType, $Headers, $OutputFilePath)
            $answer = Next-Answer
            if ($OutputFilePath) { [IO.File]::WriteAllText($OutputFilePath, [string]$answer) } else { $answer }
        }
        function script:Invoke-WebRequest { [CmdletBinding()] param($Method, $Uri, $Headers, $ContentType, $Body, $TimeoutSec, [switch]$UseBasicParsing) Next-Answer }
    }
    $run = {
        param($Answers, $Action, $Argument)
        & $module {
            param($Answers, $Action, $Argument)
            $script:Answers.Clear(); $script:Calls = 0; $script:Slept = @(); $script:Logs = @()
            foreach ($answer in $Answers) { $script:Answers.Enqueue($answer) }
            $value = $null; $failure = $null
            try {
                $value = switch ($Action) {
                    'rest' { Invoke-SmartM365GraphRestWithRetry -Method PUT -Uri 'https://graph.microsoft.test/v1.0/x' -Body 'x' -Operation 'Synthetic upload' }
                    'download' { Invoke-SmartM365GraphFileDownloadWithRetry -Uri 'https://graph.microsoft.test/v1.0/x/content' -OutputFilePath $Argument -Operation 'Synthetic download' }
                    'chunk' { Invoke-SmartM365SharePointLargeFileUpload -LocalFilePath $Argument -DriveId 'drive' -TargetPath 'folder/file.csv' }
                }
            } catch { $failure = $_.Exception }
            [pscustomobject]@{ Value = $value; Failure = $failure; Calls = $script:Calls; Slept = ($script:Slept -join ','); Logs = @($script:Logs) }
        } $Answers $Action $Argument
    }

    $nameFailure = New-Object Net.WebException ("The remote name could not be resolved: 'graph.microsoft.com'", [Net.WebExceptionStatus]::NameResolutionFailure)
    # Exact failure of 2026-12-20: Windows PowerShell hides the cause behind a generic HttpClient message.
    Add-Type -AssemblyName System.Net.Http
    $sending = New-Object Net.Http.HttpRequestException ('An error occurred while sending the request.', $nameFailure)
    $secretUrl = New-Object Net.Http.HttpRequestException ('No such host is known. PUT https://contoso.sharepoint.com/upload?tempauth=SECRET', $nameFailure)
    $trust = New-Object InvalidOperationException 'Synthetic permanent failure.'
    $forbidden = New-Object Exception 'Forbidden'
    $response = New-Object Net.Http.HttpResponseMessage ([Net.HttpStatusCode]::Forbidden)
    $forbidden | Add-Member -NotePropertyName Response -NotePropertyValue $response
    $ok = [pscustomobject]@{ id = 'item'; webUrl = 'https://contoso.sharepoint.test/item' }
    $target = Join-Path $workRoot 'download.bin'

    $r = & $run @($sending, $ok) 'rest'
    Check ($null -eq $r.Failure -and $r.Value.id -eq 'item' -and $r.Calls -eq 2 -and $r.Slept -eq '15') 'A connection failure was not retried by the Graph request.'
    Check (@($r.Logs | Where-Object { $_.Message -match 'attempt 1/4.*Reason=An error occurred while sending the request\. The remote name could not be resolved' }).Count -eq 1) 'The Graph retry warning does not name the root cause.'
    $r = & $run @($nameFailure, $nameFailure, $nameFailure, $nameFailure) 'rest'
    Check ($null -ne $r.Failure -and $r.Calls -eq 4 -and $r.Slept -eq '15,30,45') 'A lasting DNS failure did not stop after four attempts.'
    $r = & $run @($trust, $ok) 'rest'
    Check ($null -ne $r.Failure -and $r.Calls -eq 1) 'A permanent failure was retried by the Graph request.'
    $r = & $run @($forbidden, $ok) 'rest'
    Check ($null -ne $r.Failure -and $r.Calls -eq 1 -and $r.Failure.Data['StatusCode'] -eq 403) 'A 403 was retried by the Graph request.'
    $r = & $run @($secretUrl, $ok) 'rest'
    Check ($r.Calls -eq 2 -and (@($r.Logs.Message) -join ' ') -notmatch 'SECRET|/upload') 'A retry warning logged an upload-session URL.'

    $r = & $run @($sending, $nameFailure, 'content') 'download' $target
    Check ($null -eq $r.Failure -and $r.Calls -eq 3 -and $r.Slept -eq '15,30' -and [IO.File]::ReadAllText($target) -eq 'content') 'The manifest download was not retried to success.'
    $r = & $run @($sending, $sending, $sending, $sending) 'download' $target
    Check ($null -ne $r.Failure -and $r.Calls -eq 4) 'A lasting download failure did not stop after four attempts.'
    $r = & $run @($forbidden, 'content') 'download' $target
    Check ($null -ne $r.Failure -and $r.Calls -eq 1) 'A 403 download was retried.'

    $source = Join-Path $workRoot 'source.csv'; [IO.File]::WriteAllText($source, 'a,b')
    $session = [pscustomobject]@{ uploadUrl = 'https://contoso.sharepoint.test/upload?tempauth=SECRET' }
    $stored = [pscustomobject]@{ StatusCode = 201; Content = '{"id":"item"}' }
    $r = & $run @($session, $nameFailure, $stored) 'chunk' $source
    Check ($null -eq $r.Failure -and $r.Calls -eq 3 -and $r.Slept -eq '10' -and (@($r.Logs.Message) -join ' ') -match 'chunk upload transient failure.*Reason=\S') 'A chunk upload did not survive a DNS failure.'

    $modulePath = Join-Path $root 'Modules\SmartM365.Core\Compatibility\WindowsPowerShell5\SmartM365-WindowsPowerShell5.psm1'
    $tokens = $null; $errors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile($modulePath, [ref]$tokens, [ref]$errors)
    $direct = @($ast.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Invoke-MgGraphRequest' -and $n.Extent.Text -match 'OutputFilePath' }, $true))
    Check ($direct.Count -eq 1 -and $direct[0].Extent.Text -match '\$OutputFilePath') 'A SharePoint download bypasses the retry helper.'

    # Autopatch: the wait limit is configurable, 3600 s by default, and reaches the export loop.
    $autopatch = Join-Path $root 'SmartInventory\M365Inventory\IntuneInventory\WindowsUpdate\AutopatchAlerts\SmartM365-Intune-WindowsAutopatch-Alerts-Inventory.ps1'
    $text = [IO.File]::ReadAllText($autopatch)
    Check ($text -match "-Name 'ExportTimeoutSeconds' -DefaultValue 3600" -and $text -match 'Wait-ExportJob -JobId \$job\.id -TimeoutSeconds \$ExportTimeoutSeconds') 'The Autopatch export wait limit is not 3600 s or is not passed to the wait loop.'
    $template = Get-Content -LiteralPath ($autopatch -replace '\.ps1$', '.local.json.template') -Raw | ConvertFrom-Json
    Check ($template.ExportTimeoutSeconds -eq 3600) 'The Autopatch template does not document ExportTimeoutSeconds.'

    "PASS: $script:checks Windows PowerShell 5 network retry and Autopatch wait checks; PowerShell $($PSVersionTable.PSVersion)."
}
finally {
    Remove-Module SmartM365-WindowsPowerShell5 -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $workRoot -Recurse -Force -ErrorAction SilentlyContinue
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA7NTdqtmWkKPE+
# wvmIJ0NfBQHBRCNjWW7AiBdhpS8GvKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIJcfnXWUpVjAWPwW3J0cM2hqT4tPCAgTlTg3/aPf5A+vMA0GCSqG
# SIb3DQEBAQUABIIBgFxSdQQ9napfwsCoqdKpF3ymFIlNPLhTmZZXEgyqMVTg1yi7
# ctQ2qs55N4sYrM9i7QxPBGen0twAp27WaPA2ENo9E6suTXFrbFlolB7faW54LpTs
# kw5ej1HE7t2jSi6KSC34IWYxWJt3+oV+K7SYI+4jdrNEIkwNjFIh2UmKAxDdjnSE
# 09rMAMIrPaDhzgbZ/O2StkyvShvsvk7ago9bQT5gkD0Aatt83AMUvnN5WzCqq23J
# 8iSjpDBIVg+AOIqAS7nLSKH0JFKDIQYkZlt+7dl8k9f4acyb1i7Glsp3xqguGWsW
# 7MWEhCRMz6sWgsMDZMCkUaA5ONsclUiVCFHNLorjiupalDNzf+NAcAwpzsTzR+NB
# XjfBeT6dLiLeUb6R+AaWu8N4c9K4+5LDz/vBCQdSif+yRQyZQkfNKu9tUzbTQVsS
# /yJvJkLxowlcQa3CYk5W92ZNvF5qGO4pCG7fAH56elT+SziiHKjQPNfzENtHQO1e
# tnUE1uzuUk39oijumKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjMyMzE1
# MTdaMC8GCSqGSIb3DQEJBDEiBCDtZMd+zaBy0u3vx8S9GxIEjUyoB/Y+z1ePEhH5
# nvKzETANBgkqhkiG9w0BAQEFAASCAgASsFzTIp1q0mJFy6ED3pGI6CS54nNpnq2L
# ijczA9HxkET+Fys/PwWC9yop7eLZtQeuLOPPFKeeTMo3e2LX/NJZkAxCzOYOhVdQ
# z2Wl39ny7APac+44MdA/DM3TsnOrnqOMGFjIcUav4Ryj/FjZUja6eTeQjJV2Nnuo
# 4uXIJKDKBvUT9aLspQ9PG88p/SmxJg8s+OWchom4KkohmyyvWArj9coQRvYRy5oc
# AhQR6I7Wu6UTZUdfg/Cf+4RDLmrL9UvvtY62xbCENsOt8Z69PpDF6h8gRtPiezDv
# JxRNsWeWFcNHoPDkMI93YcTzOaxlOEUeQFMT7/pEZ2W2PNOgVeuOxDhDzPwYQLuX
# dDQLjVeXr5hKevn/bCGr22nwvvJDHU0wzC4tEHQDNI3WPAHSxsNn8S5+3KvP6vZ2
# QNOOXM1UorawevcJj1QVM0DvlhEZoFoSZqN76nodOLed03U8DWpVLFYYaWCRKNUP
# kv/zRKNnBZ1Seb7OYSK8WbaF9A49puoBpqzFyzrnKHu3ZWSFPDcYAVNwvcYB5JKu
# 8TpQ8zFQjIWqSWE0uHTLXQUTzQo7sz5K4c3U6LJHNF9EajM5xCthXY/0bYmwqmkR
# VaQZk3QQA0K8IQcMt/xdoDrd71mHl17r6qyUuSNTN5KaaTDoiDzaTjjOvh1f2qZU
# O4SDicy1Nw==
# SIG # End signature block
