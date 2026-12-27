#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of the notification message template create (type 15) and of the Graph error
    diagnosis. Graph refused the create on the test tenant with HTTP 400 and an opaque Intune
    message; these tests rebuild the body that was sent, replay that answer on the fake tenant and
    check what the engine does and reports: one POST, no localized message sent, the creation
    recorded as not done, and a report with the Graph error code, the correlation ids and the
    names (never the values) of the properties sent. No network request is sent.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    Set-IbrLogSink -Sink $null -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:Type = @($script:Catalog.types | Where-Object key -eq 'NotificationMessageTemplate')[0]
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    Initialize-IbrFakeWritableGraph
    $script:BackupPath = (Invoke-IbrBackup -Catalog $script:Catalog -Types @(Select-IbrCatalogType -Catalog $script:Catalog) -BackupRoot (Join-Path $TestDrive 'backups') -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 20, 9, 0, 0, [DateTimeKind]::Utc))).Path
    $script:Source = Import-IbrRestoreSource -Path $script:BackupPath -Catalog $script:Catalog
    $script:Key = 'NotificationMessageTemplate|70000001-c2d3-4e4f-b5a6-b7c8d9e0f101'
    $script:Collection = '/deviceManagement/notificationMessageTemplates'

    # The shape of the object of the global campaign (synthetic backup G1), with the scope tags already mapped.
    $script:CampaignObject = [pscustomobject]@{
        id = 'a1b2c3d4-0020-4000-8000-1b7e57000215'; displayName = 'IBR-TEST - G Notification'
        description = 'Fictitious IBR-TEST global campaign notification template. Safe to delete.'
        defaultLocale = 'en-US'; brandingOptions = 'includeCompanyLogo,includeCompanyName'; roleScopeTagIds = @('0', '1')
        lastModifiedDateTime = '2026-12-20T09:00:00Z'
        localizedNotificationMessages = @(
            [pscustomobject]@{ id = 'a1b2c3d4-0020-4000-8000-1b7e57000215_en-US'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; locale = 'en-US'; subject = 'IBR-TEST G notice'; messageTemplate = 'Fictitious IBR-TEST notification.'; isDefault = $true },
            [pscustomobject]@{ id = 'a1b2c3d4-0020-4000-8000-1b7e57000215_fr-FR'; lastModifiedDateTime = '2026-12-20T09:00:00Z'; locale = 'fr-FR'; subject = 'Avis IBR-TEST G'; messageTemplate = 'Notification IBR-TEST fictive.'; isDefault = $false }
        )
    }

    # The answer Graph gave on the test tenant (ids replaced by fictitious ones): the SDK puts the
    # request line, the headers and the JSON body in the error text; Intune wraps its own error as JSON text.
    $script:RequestId = '11111111-2222-4333-8444-555555555555'
    $script:ClientRequestId = '66666666-7777-4888-9999-aaaaaaaaaaaa'
    $script:IntuneDump = @(
        'POST https://graph.microsoft.com/beta/deviceManagement/notificationMessageTemplates'
        'HTTP/2.0 400 Bad Request'
        'Strict-Transport-Security: max-age=31536000'
        ('request-id: ' + $script:RequestId)
        ('client-request-id: ' + $script:ClientRequestId)
        'Content-Type: application/json'
        ''
        ('{"error":{"code":"BadRequest","message":"{\r\n  \"_version\": 3,\r\n  \"Message\": \"An error has occurred - Operation ID (for customer support): 00000000-0000-0000-0000-000000000000 - Activity ID: ' + $script:ClientRequestId + '\",\r\n  \"CustomApiErrorPhrase\": \"\"\r\n}","innerError":{"date":"2026-12-20T12:32:53","request-id":"' + $script:RequestId + '","client-request-id":"' + $script:ClientRequestId + '"}}}')
    ) -join "`r`n"

    function Set-NtCreateAnswer {
        # The create of a template answers HTTP 400 like the test tenant; everything else goes to the fake tenant.
        $inner = Get-IbrGraphTransport
        $dump = $script:IntuneDump
        $store = $script:IbrFakeStore
        Set-IbrGraphTransport -Transport {
            param($Method, $Uri, $Body)
            if ($Method -eq 'POST' -and ([Uri]$Uri).AbsolutePath -eq '/beta/deviceManagement/notificationMessageTemplates') {
                $store.Writes.Add([pscustomobject]@{ Method = $Method; Api = 'beta'; Path = '/deviceManagement/notificationMessageTemplates'; Body = (ConvertFrom-Json -InputObject $Body -AsHashtable) })
                $exception = [Exception]::new($dump)
                $exception | Add-Member -NotePropertyName Response -NotePropertyValue ([pscustomobject]@{ StatusCode = 400; Headers = [pscustomobject]@{ RetryAfter = $null } })
                throw $exception
            }
            return (& $inner $Method $Uri $Body)
        }.GetNewClosure()
    }
    function Invoke-NtRestore([string]$RunRoot) {
        $types = @($script:Catalog.types | Where-Object { $_.key -in @($script:Source.Items.TypeKey) -or $_.referenceKind -in @('Group', 'ScopeTag', 'AssignmentFilter') })
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types $types
        $map = New-IbrReferenceMap -Source $script:Source -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant -RunRoot $RunRoot
        $plan = New-IbrRestorePlan -Source $script:Source -Catalog $script:Catalog -Map $map -Mode MissingOnly -IncludeKey @($script:Key) -TargetEnvironment Test -AllowUnvalidatedTypes
        return Invoke-IbrRestorePlan -Plan $plan -Source $script:Source -Catalog $script:Catalog -Map $map -RunRoot $RunRoot -Confirm:$false
    }
    function Get-NtWrite([string]$Like) { @($script:IbrFakeStore.Writes | Where-Object { $_.Method -ne 'GET' -and $_.Path -like $Like }) }
}

Describe 'Notification message template: the create body' {
    It 'sends only displayName, description, brandingOptions and roleScopeTagIds: never defaultLocale, which Intune refuses' {
        $body = ConvertTo-IbrWriteBody -InputObject $script:CampaignObject -Type $script:Type -Operation Create
        @($body.PSObject.Properties.Name | Sort-Object) | Should -Be @('brandingOptions', 'description', 'displayName', 'roleScopeTagIds')
    }

    It 'leaves out the read-only properties, the localized messages and @odata.type' {
        $body = ConvertTo-IbrWriteBody -InputObject $script:CampaignObject -Type $script:Type -Operation Create
        foreach ($name in @('id', 'lastModifiedDateTime', 'localizedNotificationMessages', '@odata.type')) { $body.PSObject.Properties[$name] | Should -BeNullOrEmpty -Because $name }
    }

    It 'sends brandingOptions as the backup holds it: several flags in one comma-separated string' {
        $body = ConvertTo-IbrWriteBody -InputObject $script:CampaignObject -Type $script:Type -Operation Create
        $body.brandingOptions | Should -BeExactly 'includeCompanyLogo,includeCompanyName'
        @($body.roleScopeTagIds) | Should -Be @('0', '1')
    }

    It 'writes each localized message after the create with locale, subject, messageTemplate and isDefault only' {
        $spec = @((Get-IbrRestoreSpec -Type $script:Type).childrenAfterCreate)[0]
        $spec.path | Should -Be 'localizedNotificationMessages'
        @($spec.removeOnWrite) | Should -Contain 'lastModifiedDateTime'
        Initialize-IbrFakeWritableGraph -Empty
        $run = Invoke-NtRestore -RunRoot (Join-Path $TestDrive 'runs-ok')
        @($run.Items)[0].status | Should -Be 'Succeeded'
        @(Get-NtWrite $script:Collection).Count | Should -Be 1
        $children = @(Get-NtWrite ($script:Collection + '/*/localizedNotificationMessages'))
        $children.Count | Should -Be 1
        @($children[0].Body.Keys | Sort-Object) | Should -Be @('isDefault', 'locale', 'messageTemplate', 'subject')
    }
}

Describe 'Notification message template: HTTP 400 on the create (test tenant answer replayed)' {
    BeforeAll {
        Initialize-IbrFakeWritableGraph -Empty
        Set-NtCreateAnswer
        Start-IbrGraphRequestJournal
        $script:Run = Invoke-NtRestore -RunRoot (Join-Path $TestDrive 'runs-400')
        $script:Requests = @(Get-IbrGraphRequestJournal)
        Stop-IbrGraphRequestJournal -Confirm:$false
        $script:Journal = @(Get-Content -LiteralPath (Join-Path $script:Run.RunFolder 'journal.jsonl') | ConvertFrom-Json)
    }

    It 'sends one POST, never a localized message, and the item fails' {
        @(Get-NtWrite $script:Collection).Count | Should -Be 1
        @(Get-NtWrite ($script:Collection + '/*')).Count | Should -Be 0
        @($script:Run.Items)[0].status | Should -Be 'Failed'
    }

    It 'records the creation as not done (HTTP 400, NotCreated), so a later restore may create it' {
        $failed = @($script:Journal | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Failed' })[0]
        $failed.httpStatus | Should -Be 400
        $failed.createResult | Should -Be 'NotCreated'
    }

    It 'reports the Graph error code, the Intune message, the correlation ids and the names of the properties sent' {
        $message = [string]@($script:Journal | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Failed' })[0].message
        $message | Should -Match 'POST /beta/deviceManagement/notificationMessageTemplates failed \(HTTP 400, BadRequest\)'
        $message | Should -Match 'An error has occurred'
        $message | Should -Match ([regex]::Escape('request-id ' + $script:RequestId))
        $message | Should -Match ([regex]::Escape('client-request-id ' + $script:ClientRequestId))
        $message | Should -Match 'properties sent: displayName, brandingOptions, roleScopeTagIds'
    }

    It 'keeps neither the HTTP headers nor any value of the body in the report' {
        $message = [string]@($script:Journal | Where-Object { $_.operation -eq 'CREATE' -and $_.status -eq 'Failed' })[0].message
        $message | Should -Not -Match 'HTTP/2\.0|Strict-Transport-Security|Content-Type'
        # The object is named in the step label, as in every log line; no value of the body follows.
        $message.Substring($message.IndexOf(']')) | Should -Not -Match 'Contoso noncompliance notice|includeCompanyLogo|en-us'
        $message.Split("`n").Count | Should -Be 1
    }

    It 'gives the same diagnosis in the list of requests of the session' {
        $post = @($script:Requests | Where-Object { $_.method -eq 'POST' })[0]
        $post.outcome | Should -Be 'HTTP 400'
        $post.diagnostic | Should -Be ('code BadRequest; request-id {0}; client-request-id {1}; properties sent: displayName, brandingOptions, roleScopeTagIds' -f $script:RequestId, $script:ClientRequestId)
    }
}

Describe 'Graph error diagnosis' {
    It 'reads code, message and correlation ids from an HTTP dump in ErrorDetails' {
        $record = [Management.Automation.ErrorRecord]::new([Exception]::new('Response status code does not indicate success: BadRequest (Bad Request).'), 'x', 'InvalidOperation', $null)
        $record.ErrorDetails = [Management.Automation.ErrorDetails]::new($script:IntuneDump)
        $info = Get-IbrHttpErrorInfo -ErrorRecord $record
        $info.StatusCode | Should -Be 400
        $info.ErrorCode | Should -Be 'BadRequest'
        $info.RequestId | Should -Be $script:RequestId
        $info.ClientRequestId | Should -Be $script:ClientRequestId
        $info.Message | Should -BeLike 'An error has occurred*'
        $info.Message | Should -Not -Match 'HTTP/2\.0|request-id:'
    }

    It 'keeps the first line only when the error has no JSON body' {
        $record = [Management.Automation.ErrorRecord]::new([Exception]::new('x'), 'x', 'InvalidOperation', $null)
        $record.ErrorDetails = [Management.Automation.ErrorDetails]::new("HTTP/2.0 502 Bad Gateway`r`nrequest-id: $($script:RequestId)`r`n`r`n<html>gateway</html>")
        $info = Get-IbrHttpErrorInfo -ErrorRecord $record
        $info.StatusCode | Should -Be 502
        $info.RequestId | Should -Be $script:RequestId
        $info.Message | Should -Not -Match 'html|request-id:'
    }

    It 'lists the property names of a body, never its values, and survives a body that is not JSON' {
        Get-IbrJsonPropertyName -Json '{"displayName":"Secret name","password":"P@ss","roleScopeTagIds":["0"]}' | Should -Be @('displayName', 'password', 'roleScopeTagIds')
        Get-IbrJsonPropertyName -Json '[{"a":1},{"b":2,"a":3}]' | Should -Be @('a', 'b')
        Get-IbrJsonPropertyName -Json 'not json' | Should -Be @('(body not JSON)')
        @(Get-IbrJsonPropertyName -Json '') | Should -HaveCount 0
    }

    It 'formats one line and leaves out the empty parts' {
        Format-IbrGraphErrorDiagnostic -ErrorCode 'BadRequest' -SentProperty @('a', 'b') | Should -Be 'code BadRequest; properties sent: a, b'
        Format-IbrGraphErrorDiagnostic | Should -Be ''
    }

    It 'adds the correlation ids and the properties sent to the error of a failed write, as exception data too' {
        Initialize-IbrFakeWritableGraph -Empty
        Set-NtCreateAnswer
        $failure = $null
        try { [void](Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/notificationMessageTemplates' -Body ([pscustomobject]@{ displayName = 'IBR-TEST'; brandingOptions = 'none' }) -Step 'Test' -MaxRetries 0) } catch { $failure = $_ }
        $failure | Should -Not -BeNullOrEmpty
        $failure.Exception.Data['StatusCode'] | Should -Be 400
        $failure.Exception.Data['GraphErrorCode'] | Should -Be 'BadRequest'
        $failure.Exception.Data['RequestId'] | Should -Be $script:RequestId
        $failure.Exception.Data['ClientRequestId'] | Should -Be $script:ClientRequestId
        $failure.Exception.Data['SentProperties'] | Should -Be 'displayName,brandingOptions'
        $failure.Exception.Message | Should -Not -Match 'IBR-TEST|none'
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDy+mHLxi4f6bp1
# HNozmOPauV7jvUxMSeywUkJsw5s63qCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIBGXsXKkicEXjEH65Xzvu3+L0caNOX1wNbKfP6GAw/YgMA0GCSqG
# SIb3DQEBAQUABIIBgAsvFQUSW6TlcBWZtGwkTfVsSEvOP48iApWQ2uSsxMM+ryvI
# sUqYBZZOlyjUtArq6E57eT15XSSmOULWbkX74/UpM96Ayj8a94XjSNboyi0WBmXe
# P5PtH+20aBQcATHX3UTFKX7Uy7/UE/uLrQsf3+PaoHp2SZ6yQV63fR87o5+N1oRH
# GoMOHjdLaN08YJqBJpTd5HETxI2BXrTFApQSxhKJBTLGCzIbeK3GaGmChZjsTWLV
# KbVb2PX1bBRrOoocms2hM5sydtxwAEskFaI0FAh5BgtDHjz4ZyvmUd/szFBtWr+g
# JnfMREUBTu/V92+Vs1wvXe9rzmxTJw2yXaUC4MNuxRb3XZZsOKO+1vVk3dhdvhsi
# ZnJ2Db94rw0Qe9MoEmFdv9wGXBTyO2by2WGcBZQ+Y4jWBrbUmPT0Ir1bDKXZe4Rx
# tIPo0rD5tvIaM8AvoVOS0AMV1fxicYOoJtJ1j6UiDoz2kac1/REOsdcitdFnpvnM
# GXiehEv6E7txG00FmaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MTNaMC8GCSqGSIb3DQEJBDEiBCCcVZvwYZwI9RnvfJdNGIjA2oiYCF1MEwfRPwHF
# vXUIlTANBgkqhkiG9w0BAQEFAASCAgB76sPCH5OprglIrCaagSb77iynnWm3kNJJ
# QTgI0znlBfMK4z6jFkruG1FsQXHHYhKVq8aaBjwP92KEWCqhyZi0q/4UH9kv2+Dw
# L5nIiPdR+/C0UTsNHfcvdkVncn9zFCF9EfAF3RF90YY6r8j6gWtLBXqiElqJz0Z3
# 8y0AczHfUPHbAQCF7VaBYxtFuWX7SsJ1HDk4og4va90XO3s7Y0jOCvCmmdPt+pEQ
# 5+0J056ceIRR2DqSqwpwNkY2OWWnZXnqKwNaQiy+tEobnZQlGzBZ8ezRIao5nyMd
# OK4HnnE1cAriMnrOnHvCIuNShQIZkLimTmaumFdo9Ams1xJ9sQarVhQZ48JAdeb6
# BQH93Dxj2CUIW/GvuurwI/pT5b+Ab1KW2WhUjySSByVgEIpe9kenpMQon0wCxPvd
# D79MM4ag1URrLGtc1auEh+A95KTHCP49GaoEO+XPU3FxI7RlFK6/rgRJmyshlyeP
# 67IEuVX4mC4+ar5BCXo1NvLetBhWZaUVOvairiDuB/s+g7KBQXxb4Zyvtv8mFsRV
# 3SfIDPBg/eyN5sV3XTN5ZTIpPHeaU7a2XsazzLsH0Zsyv0sNrIQbPueJol3Yi7cz
# sYL9nCFghXBPnPjGHOSPC1dwuSgoiM4spWsUIvj9+VdNEVIwZuiZraHTsMPh4lB/
# +oRVJ29tog==
# SIG # End signature block
