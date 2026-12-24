<#
.SYNOPSIS
    Device configuration adapter (template profiles, update rings). Encrypted OMA-URI values and certificate navigation references are reported at export; restore drops encrypted OMA-URI settings and binds certificate profiles created or found in the target. A profile whose certificate links are not read is reported at export and in the plan.

.VERSION
    0.3.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
function Get-IbrUnreadCertificateLink {
    <#
    .SYNOPSIS
        Message for a profile that uses certificates while the catalog lists no certificate
        navigation reference for its subtype (VPN, wired networks, other Wi-Fi and SCEP
        subtypes): the links are not in the backup. Nothing for the other profiles.
    #>
    [OutputType([string])]
    param($InputObject, $Type)
    $odataType = Get-IbrPropertyText -InputObject $InputObject -Path '@odata.type'
    $property = $Type.PSObject.Properties['navigationReferences']
    if ($null -eq $property -or @($property.Value | Where-Object { $_.odataType -eq $odataType }).Count -gt 0) { return }
    $method = Get-IbrPropertyText -InputObject $InputObject -Path 'authenticationMethod'
    if ($method -ne 'certificate' -and $odataType -notmatch 'EnterpriseWi-?Fi|WiredNetwork|Scep') { return }
    return 'The certificate links of this profile (root or identity certificate) are not in the backup: this version does not read them for this subtype. Link the certificates again by hand after the restore.'
}

Register-IbrAdapter -Name 'DeviceConfiguration' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        $index = 0
        $includeSecrets = $Context.ContainsKey('IncludeSecrets') -and [bool]$Context.IncludeSecrets
        foreach ($setting in @(Get-IbrPathValue -InputObject $Item.Body -Path 'omaSettings[]')) {
            if ((Get-IbrPropertyText -InputObject $setting.Value -Path 'isEncrypted') -eq 'True') {
                $reference = Get-IbrPropertyText -InputObject $setting.Value -Path 'secretReferenceValueId'
                $omaUri = Get-IbrPropertyText -InputObject $setting.Value -Path 'omaUri'
                if ($includeSecrets -and $reference -and $omaUri) {
                    # The only Intune secret that Graph gives back in clear text, for an account allowed to read it.
                    $uri = "{0}/{1}/getOmaSettingPlainTextValue(secretReferenceValueId='{2}')" -f $Context.EndpointPath.TrimEnd('/'), [Uri]::EscapeDataString($Item.SourceId), $reference.Replace("'", "''")
                    try {
                        $response = Invoke-IbrGraphRequest -Method GET -Uri $uri -Api ([string]$Type.api) -Step ('{0} {1} encrypted OMA-URI value' -f $Type.key, $Item.SourceId)
                        $value = if ($null -ne $response -and $response.PSObject.Properties['value']) { $response.value } else { $null }
                        if ($value -is [string] -and $value) {
                            $Item.Secrets.Add([pscustomobject][ordered]@{ kind = 'omaSetting'; omaUri = $omaUri; value = [string]$value })
                            $Item.Meta.secretsIncluded.Add(('omaSettings[{0}].value (encrypted, included)' -f $index))
                            $index++
                            continue
                        }
                        Add-IbrExportWarning -Item $Item -Message ('Encrypted OMA-URI value {0} not included: Graph returned no value.' -f $omaUri)
                    }
                    catch { Add-IbrExportWarning -Item $Item -Message ('Encrypted OMA-URI value {0} not included: {1}' -f $omaUri, $_.Exception.Message) }
                }
                $Item.Meta.secretsNotExported.Add(('omaSettings[{0}].value (encrypted)' -f $index))
            }
            $index++
        }
        $unread = Get-IbrUnreadCertificateLink -InputObject $Item.Body -Type $Type
        if ($unread) { Add-IbrExportWarning -Item $Item -Message $unread }
        $navigations = @()
        $property = $Type.PSObject.Properties['navigationReferences']
        if ($null -ne $property -and $null -ne $property.Value) { $navigations = @($property.Value | Where-Object { $_.odataType -eq $Item.ODataType }) }
        foreach ($navigation in $navigations) {
            $cast = ([string]$navigation.odataType).TrimStart('#')
            $uri = '{0}/{1}/{2}/{3}' -f $Context.EndpointPath.TrimEnd('/'), [Uri]::EscapeDataString($Item.SourceId), $cast, $navigation.navigation
            try {
                $response = Invoke-IbrGraphRequest -Method GET -Uri $uri -Api ([string]$Type.api) -Step ('{0} {1} {2}' -f $Type.key, $Item.SourceId, $navigation.navigation)
                $targets = if ($null -ne $response -and $response.PSObject.Properties['value']) { @($response.value) } elseif ($null -ne $response) { @($response) } else { @() }
                $ids = @($targets | ForEach-Object { Get-IbrPropertyText -InputObject $_ -Path 'id' } | Where-Object { $_ })
                $Item.Meta.navigationReferences.Add([pscustomobject][ordered]@{ navigation = [string]$navigation.navigation; ids = $ids })
                foreach ($id in $ids) { Add-IbrExportReference -Item $Item -Kind ([string]$navigation.kind) -Path ('navigation:' + $navigation.navigation) -Id $id }
            }
            catch {
                Add-IbrExportWarning -Item $Item -Message ("Navigation reference {0} not read: {1}" -f $navigation.navigation, $_.Exception.Message)
            }
        }
    }
    PlanCheck     = {
        param($Envelope, $Type, $Context)
        if ([string]$Context.Action -notin @('Create', 'Update')) { return }
        $unread = Get-IbrUnreadCertificateLink -InputObject $Envelope.object -Type $Type
        if ($unread) { [pscustomobject]@{ kind = 'Limitation'; message = $unread } }
    }
    BeforeWrite   = {
        param($Object, $Envelope, $Type, $Context)
        $oma = $Object.PSObject.Properties['omaSettings']
        if ($null -ne $oma -and $null -ne $oma.Value) {
            $kept = [Collections.Generic.List[object]]::new()
            $current = if ($Context.ContainsKey('CurrentObject') -and $null -ne $Context.CurrentObject) { @(Get-IbrPathValue -InputObject $Context.CurrentObject -Path 'omaSettings[]' | ForEach-Object Value) } else { @() }
            foreach ($setting in @($oma.Value)) {
                if ((Get-IbrPropertyText -InputObject $setting -Path 'isEncrypted') -eq 'True') {
                    $omaUri = Get-IbrPropertyText -InputObject $setting -Path 'omaUri'
                    $secret = if ($Context.ContainsKey('Secrets') -and $null -ne $Context.Secrets) { @($Context.Secrets | Where-Object { $_.kind -eq 'omaSetting' -and $_.omaUri -eq $omaUri }) | Select-Object -First 1 } else { $null }
                    if ($null -ne $secret) {
                        # Value from an encrypted backup: sent in clear text over TLS, encrypted again by Intune.
                        # isEncrypted and secretReferenceValueId are read-only.
                        $restored = Copy-IbrJsonValue $setting
                        Remove-IbrObjectProperty -InputObject $restored -Path @('isEncrypted', 'secretReferenceValueId') -Confirm:$false
                        $restored.value = [string]$secret.value
                        $kept.Add($restored)
                        $Context.Limitations.Add(("OMA-URI setting {0}: the encrypted value was restored from the encrypted backup; Intune does not return it, so it cannot be compared." -f $omaUri))
                        continue
                    }
                    # PATCH replaces the whole omaSettings list: on update, keep the target's own encrypted entry.
                    $targetSetting = @($current | Where-Object { (Get-IbrPropertyText -InputObject $_ -Path 'omaUri') -eq $omaUri }) | Select-Object -First 1
                    if ($null -ne $targetSetting) {
                        $kept.Add((Copy-IbrJsonValue $targetSetting))
                        $Context.Limitations.Add(("OMA-URI setting {0} is encrypted and its value was not exported: the target's current value was kept." -f $omaUri))
                        continue
                    }
                    $Context.Limitations.Add(("OMA-URI setting {0} is encrypted and its value was not exported: it was not restored." -f $omaUri))
                    continue
                }
                $kept.Add($setting)
            }
            $Object.omaSettings = $kept.ToArray()
        }
        $base = (Get-IbrGraphSettings).BaseUri
        foreach ($navigation in @(Get-IbrPathValue -InputObject $Envelope.ibr -Path 'navigationReferences[]' | ForEach-Object Value)) {
            $name = [string]$navigation.navigation
            $sourceIds = @(Get-IbrPathValue -InputObject $navigation -Path 'ids[]' | ForEach-Object { [string]$_.Value })
            if ($sourceIds.Count -eq 0) { continue }
            $targetIds = @($sourceIds | ForEach-Object { & $Context.MapId 'DeviceConfiguration' $_ })
            if (@($targetIds | Where-Object { -not $_ }).Count -gt 0) {
                $Context.Limitations.Add(("Certificate link {0} not restored: the certificate profile is not in the target." -f $name))
                continue
            }
            $uris = @($targetIds | ForEach-Object { "{0}/deviceManagement/deviceConfigurations('{1}')" -f $base, $_ })
            $value = if ($name -like '*s' -or $name -like '*ForServerValidation') { , $uris } else { $uris[0] }
            $Object | Add-Member -NotePropertyName ($name + '@odata.bind') -NotePropertyValue $value -Force
        }
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBmapL1Jc1YNoIm
# mvR9YWHpiyxOdE1rKtTk1eRJ18CYbqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIGWombcwVjfX0xEIwGud1n2UkqqX7GZAZUOQ7zcAmksTMA0GCSqG
# SIb3DQEBAQUABIIBgBfplH0zC00gG1p0DbWl7ntEWF497EjMfou1kZoYKs1loVh0
# 826HbsUISK5uQLUzVh63MZVVNgWyo64rdNP1oWZpk3v4mQVDQ+ppu8o1++AP9LrF
# /DBph1aZmCDFkRoDANm1BWlVBEQWYU1pw6n00XcCkUZK58uMZx2dubLg+R1xveSe
# 7GymDkDv0ixBmx4zyc06+YLA6NWz75epM++yUOhlS4er/ay+QDHss2etffOa+chP
# YX4Z6SgGwq7GvISGUN1kgIypKwzedtK5FRpx85OepQErBRl1gRXUIVatv3rwAFpM
# Gaqzffk0+e99QuRyPaZahnnw6vNIFm4ElZ6wxfeQgBgzBmSOWJOMRYRClUQKpZjb
# VYDy8SR+8TJ7ajHhPqjmyO00Ex9Tt+EkYXosR2Yai1SyQY/5sUwkvYShi/MowKD4
# OTAx8ZHfYT48/ULylGDSFC1kITQnXyXD4c971fhYgdysCGNAMN4uqG0MOJKz2rT6
# RsciB2yGcD3YTCeENaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MDRaMC8GCSqGSIb3DQEJBDEiBCDBhAthfSbJR7Sfbq7Hq9VY4wRLGv8vD0VUby3E
# /RcLMTANBgkqhkiG9w0BAQEFAASCAgCWkMmTFM8xLCDKFOUdlqxKYhMkMBRWYzCK
# +y++uemxUWyEKXMr6b6yxd522uw3VhgSxwAQjJusWpHjSpMr1O/5xmIjGTCfD+8v
# ze3A1ONvlhipYuZmWwvoHJBsDGgqs754Miij1hBvgmTaLLAVzcTD5qDEYBGpRIDP
# aQ5PHg6sDUz8YnbetrjZZtjPhmMFv0XewAZSrCuRooSwBYWfYDp6QEbb0wq0Y+E+
# OuZc1gZqzgP9QgAwIlL6g1zI2hCRcTYFN02Brh8xzccBz7Yjm9RsG5tsv4+zg0Pt
# WqQIsPH3aXTg/x29sIyJ+/jGWNOdwq7pdbMkW9F4ZYLQnuiIWExbbFC1F5ovPNDb
# Yg9jG8T0f90slEVX1JHbDSCqHh/N/8kZ1b6FWFHOXAUD8BvbjEux5F3fSXF8D2MW
# n0UGbmOfoBCbn8UbH1oLdQWVz304puB9o5wb4BFDcd88yg1MtuDZXvTiUQgkYKqo
# nxcsjjaPnTKvt2dPcOQ/tIkYSmOycxBaBN0vIe9pD8m2vn+xv1oYcF+YUQRxS4G8
# HVFkR7dl0OxdSHFenHRuOc2CoQo6FVp5s1fdN6SmMFwjDn9uN+96dIUcfbWSTSL/
# jib7HwqooznMVq4qzJkjH5smxC2EfueFwEYQMUDtbbmqZUT0GW+nx5VEQuWx12fj
# G0++gnokrg==
# SIG # End signature block
