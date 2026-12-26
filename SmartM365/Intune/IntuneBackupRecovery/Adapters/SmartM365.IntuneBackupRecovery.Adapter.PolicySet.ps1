<#
.SYNOPSIS
    Policy set adapter. The items of a policy set point to other objects by their ids: each one is saved as
    a reference, so that a restore writes the ids of the target. The items and the assignments of an
    existing policy set are changed with its update action.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
# Kind of the object an item points to, by the Graph type of the item.
$script:IbrPolicySetKinds = @{
    mobileAppPolicySetItem                                     = 'App'
    deviceConfigurationPolicySetItem                           = 'DeviceConfiguration'
    deviceManagementConfigurationPolicyPolicySetItem           = 'SettingsCatalogPolicy'
    deviceCompliancePolicyPolicySetItem                        = 'CompliancePolicy'
    deviceManagementScriptPolicySetItem                        = 'PowerShellScript'
    managedAppProtectionPolicySetItem                          = 'AppProtectionPolicy'
    mdmWindowsInformationProtectionPolicyPolicySetItem         = 'WindowsInformationProtection'
    managedDeviceMobileAppConfigurationPolicySetItem           = 'ManagedDeviceAppConfiguration'
    targetedManagedAppConfigurationPolicySetItem               = 'ManagedAppConfiguration'
    windowsAutopilotDeploymentProfilePolicySetItem             = 'AutopilotProfile'
    windows10EnrollmentCompletionPageConfigurationPolicySetItem = 'EnrollmentStatusPage'
    enrollmentRestrictionsConfigurationPolicySetItem           = 'EnrollmentRestriction'
}

function Get-IbrPolicySetItemKind {
    # Reference kind of an item, or an empty string for an item the tool does not know.
    param([Parameter(Mandatory = $true)]$Item)
    $name = (Get-IbrPropertyText $Item '@odata.type') -replace '^#?microsoft\.graph\.', ''
    if ($name -eq 'deviceConfigurationPolicySetItem') {
        switch -Regex (Get-IbrPropertyText $Item 'itemType') {
            'groupPolicyConfiguration$' { return 'AdministrativeTemplate' }
            'windowsUpdateForBusinessConfiguration$' { return 'WindowsUpdateRing' }
        }
    }
    return [string]$script:IbrPolicySetKinds[$name]
}

function ConvertTo-IbrPolicySetItemBody {
    # What the tool writes of an item: no id, state nor name, which Intune gives, and no item type, which
    # Intune finds itself (HTTP 400 when it is sent, test tenant, 2026-12-26).
    param([Parameter(Mandatory = $true)]$Item)
    $copy = Copy-IbrJsonValue $Item
    Remove-IbrObjectProperty -InputObject $copy -Path @('id', 'createdDateTime', 'lastModifiedDateTime', 'status', 'errorCode', 'displayName', 'itemType') -Confirm:$false
    Remove-IbrWriteLinkProperty -Value $copy
    return $copy
}

function Get-IbrPolicySetItemChange {
    <#
    .SYNOPSIS
        Body of the update action that gives a policy set the wanted items, or $null when it already
        has them. An item is recognized by the object it points to.
    #>
    param([AllowNull()]$Wanted, [AllowNull()]$Current)
    $list = { param($Object) if ($null -ne $Object -and $Object.PSObject.Properties['items']) { @($Object.items | Where-Object { $null -ne $_ }) } }
    $text = { param($Item) ConvertTo-Json -InputObject (ConvertTo-IbrSortedValue -Value (ConvertTo-IbrPolicySetItemBody -Item $Item)) -Depth 30 -Compress }
    $wantedItems = @(& $list $Wanted); $currentItems = @(& $list $Current)
    $added = [Collections.Generic.List[object]]::new(); $updated = [Collections.Generic.List[object]]::new()
    foreach ($item in $wantedItems) {
        $payload = Get-IbrPropertyText $item 'payloadId'
        $existing = @($currentItems | Where-Object { (Get-IbrPropertyText $_ 'payloadId') -eq $payload }) | Select-Object -First 1
        $body = ConvertTo-IbrPolicySetItemBody -Item $item
        if ($null -eq $existing) { $added.Add($body); continue }
        if ((& $text $item) -ceq (& $text $existing)) { continue }
        $body | Add-Member -NotePropertyName 'id' -NotePropertyValue (Get-IbrPropertyText $existing 'id') -Force
        $updated.Add($body)
    }
    $kept = @($wantedItems | ForEach-Object { Get-IbrPropertyText $_ 'payloadId' })
    $deleted = @($currentItems | Where-Object { (Get-IbrPropertyText $_ 'payloadId') -notin $kept } | ForEach-Object { Get-IbrPropertyText $_ 'id' })
    if ($added.Count + $updated.Count + $deleted.Count -eq 0) { return $null }
    return [pscustomobject][ordered]@{ addedPolicySetItems = $added.ToArray(); updatedPolicySetItems = $updated.ToArray(); deletedPolicySetItems = [string[]]$deleted }
}

Register-IbrAdapter -Name 'PolicySet' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        $index = 0
        foreach ($entry in @(Get-IbrObjectPropertyOrDefault $Item.Body 'items' @() | Where-Object { $null -ne $_ })) {
            $kind = Get-IbrPolicySetItemKind -Item $entry
            if ($kind) { Add-IbrExportReference -Item $Item -Kind $kind -Path ('items[{0}].payloadId' -f $index) -Id (Get-IbrPropertyText $entry 'payloadId') }
            else { Add-IbrExportWarning -Item $Item -Message ('Item {0} of the policy set has a type the tool does not know ({1}): the policy set can be read, not restored.' -f $index, (Get-IbrPropertyText $entry '@odata.type')) }
            $index++
        }
    }
    PlanCheck = {
        param($Envelope, $Type, $Context)
        if ($Context.Action -notin 'Create', 'Update') { return }
        $index = 0
        foreach ($entry in @(Get-IbrObjectPropertyOrDefault $Envelope.object 'items' @() | Where-Object { $null -ne $_ })) {
            $path = 'items[{0}].payloadId' -f $index
            if (-not (Get-IbrPolicySetItemKind -Item $entry)) { [pscustomobject]@{ kind = 'Block'; message = ('The policy set holds an item the tool does not know ({0}). Nothing is written.' -f (Get-IbrPropertyText $entry '@odata.type')) } }
            elseif (@($Envelope.ibr.references | Where-Object { [string]$_.path -eq $path }).Count -eq 0) { [pscustomobject]@{ kind = 'Block'; message = ('The backup does not say which object the item {0} of the policy set points to (backup made before the restore of policy sets). Back it up again.' -f $index) } }
            $index++
        }
    }
    UpdateOverride = {
        param($Body, $Envelope, $Type, $Context)
        $current = Get-IbrTargetObjectState -Type $Type -EndpointPath $Context.EndpointPath -TargetId $Context.TargetId
        if ($null -eq $current) { throw 'The target object no longer exists.' }
        $change = Get-IbrPolicySetItemChange -Wanted $Context.Object -Current $current.Body
        $own = Copy-IbrJsonValue $Body
        $own.PSObject.Properties.Remove('items')
        $uri = Get-IbrItemUri -EndpointPath $Context.EndpointPath -Id $Context.TargetId
        [void](Invoke-IbrGraphRequest -Method PATCH -Uri $uri -Api ([string]$Type.api) -Body $own -Step ('Update {0} {1}' -f $Type.key, $Context.TargetId))
        if ($null -ne $change) { [void](Invoke-IbrGraphRequest -Method POST -Uri ($uri + '/update') -Api ([string]$Type.api) -Body $change -Step ('Items {0} {1}' -f $Type.key, $Context.TargetId)) }
    }
    PreviewWrites = {
        param($Object, $Root, $TargetId, $Type, $Context)
        if ($Context.Operation -ne 'Update') { return }
        if ($null -ne (Get-IbrPolicySetItemChange -Wanted $Object -Current $Context.CurrentObject)) { return ('POST {0}/{1}/update' -f $Root, $TargetId) }
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAa8opnhz5qYOG0
# YSg2+LGS5l7UZAB6r7CexAqU6Zyfg6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIEEeTNPbeOj+eI59gsQQdvgp9y0DS3udBfKjCZh6maSIMA0GCSqG
# SIb3DQEBAQUABIIBgDISDRpVsu4CyJgMSeHn3ZGnUUHyIwgPQh8yfYrlkb1bunrE
# 11zJN9LTAKxWeEZa3pcs6bn4IPKfoZaPoj9vfgTh2FbR09oA0q0Bq+r2LTRvKoOy
# 5KuG64ZYhHORQWOOtOFK3AXdtXOjxnh6jOKygS5JC33y7tMQCZM2PU8OrlvcRfOX
# /F8KJM7L+8p0/kCMBZHIszxpbggy6FZKXHtn7FPzFHU2CmkO/ilO/rjes39eSW6i
# CkDW/7T3PoJgHEaOUqGH8obBQFf/GsDHj3Jhd6VTUbIlRGWIyWr89XUbL0JvPJdv
# GOZATKLwq3Twv7G+tsKOxweUXcULWBdm+oovKkZX7hAyl6VGA5soeCSSMwuEOcdS
# Ic+GenD89QlSaNa/aOxQfqqvllp5OSu0fvCmFvD5CbUUUoOmdmHqpYIqYfS+d8Ha
# EorojbaRSKpKwwFZr4LEBazMTyeb+BvPFwUDdQb5H/lz/W9VuX47lrlHFlIEnOB9
# P2oEG18utW2jtvd1CaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYxNDI4
# MDhaMC8GCSqGSIb3DQEJBDEiBCDRyf+RrmzYX2WVowtxvpNX/qxzL7djY6QYre0j
# P/om2zANBgkqhkiG9w0BAQEFAASCAgB68WRzYxAX6VGyZBV2GkD3mINZVR8Q0urQ
# z9apyLoi6Rspg7tsw53r0Fs/9aAtvnFBUxDFuHs2z2gqoEpgPWArH5k176UtION6
# NzHnU299aDDwNCLeMRhToLZXKrwEnT7uf519f4uuvYTJDYi3M3EwKjyX/ffcmZ61
# ySPMpYHlJnWAXSHFI6WSwQ1ah6Mag1gFEOTjpcBVXnASQrk2LZecmg4neILa5AN4
# gynLJUSyXFQAlqR0R7uP1pobd/Xj9HQLUvE6ZNYVtVCH0vRmqBdW576r78E5RF6A
# fcRio+FK7I+qyX4yPK9hwpI+c/AKYnQhHWZooCjQVuXmoJxUQQuarYMS0CUikCGP
# ht+7r70zP4d3H0YsMDujTvZbwvyjIw2lPnwa/9Y9rjMxZw30WQ73pAQlygcUzRtG
# SLzkMvhNh2V2jA7HIB4NJgQshbHS4MsmW8cBB/19O80oT+XTKEVfnJKATZjPw2PK
# 3Bgl5veqL0zQ6HIZgcsrdlNj0X1Rfh9Kuq8ZZBAU5/IrIn871AdTI01jiCoe9LLo
# JQi6usm8qoIw7RhVAO0GlyXhHwxXVYmuPPOqznS/vb55k9CUVU1rZTCpylajEzPO
# eMLxfLkgtzb+BbNS+sMSClzMRqFMxdFNbMXy6Qnvfx2QbSKtlB2Xw8bgUf5In8MG
# A38c5bQtPg==
# SIG # End signature block
