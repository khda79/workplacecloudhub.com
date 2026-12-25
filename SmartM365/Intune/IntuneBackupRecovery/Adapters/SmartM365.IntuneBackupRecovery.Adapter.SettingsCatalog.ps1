<#
.SYNOPSIS
    Settings Catalog adapter (Settings Catalog, endpoint security, compliance, device preparation). Export reports secret setting values; restore drops settings whose secret value was not exported. A setting value that points to another object by its id blocks the restore to another tenant.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
function Find-IbrSecretSettingValue {
    param($Value, [string]$Path, [Collections.Generic.List[string]]$Found)
    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return }
    if ($Value -is [Collections.IList]) {
        $index = 0
        foreach ($element in $Value) { Find-IbrSecretSettingValue -Value $element -Path ('{0}[{1}]' -f $Path, $index) -Found $Found; $index++ }
        return
    }
    $odataType = $Value.PSObject.Properties['@odata.type']
    if ($null -ne $odataType -and [string]$odataType.Value -like '*SecretSettingValue') {
        $state = $Value.PSObject.Properties['valueState']
        $Found.Add(('{0} (valueState={1})' -f $Path, $(if ($state) { $state.Value } else { 'unknown' })))
        return
    }
    foreach ($property in $Value.PSObject.Properties) {
        $childPath = if ($Path) { '{0}.{1}' -f $Path, $property.Name } else { $property.Name }
        Find-IbrSecretSettingValue -Value $property.Value -Path $childPath -Found $Found
    }
}

function Find-IbrReferenceSetting {
    <#
    .SYNOPSIS
        Settings whose value is, or may be, the id of another Intune object (Linux compliance
        script, reusable settings group), children included: Reference values, and text values
        that are an id (sure = false), to compare with the setting definition. The tool does not
        map these ids.
    #>
    param($Value, [string]$DefinitionId = '')
    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return }
    if ($Value -is [Collections.IList]) { foreach ($element in $Value) { Find-IbrReferenceSetting -Value $element -DefinitionId $DefinitionId }; return }
    $own = $Value.PSObject.Properties['settingDefinitionId']
    if ($null -ne $own -and $own.Value) { $DefinitionId = [string]$own.Value }
    $odataType = $Value.PSObject.Properties['@odata.type']
    if ($null -ne $odataType -and [string]$odataType.Value -like '*ReferenceSettingValue') {
        if (Get-IbrPropertyText -InputObject $Value -Path 'value') { [pscustomobject]@{ definitionId = $DefinitionId; sure = $true } }
        return
    }
    if ($null -ne $odataType -and [string]$odataType.Value -like '*StringSettingValue') {
        if ((Get-IbrPropertyText -InputObject $Value -Path 'value') -match '^\{?[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}\}?$') { [pscustomobject]@{ definitionId = $DefinitionId; sure = $false } }
        return
    }
    foreach ($property in $Value.PSObject.Properties) { Find-IbrReferenceSetting -Value $property.Value -DefinitionId $DefinitionId }
}

function Find-IbrDevicePreparationId {
    <#
    .SYNOPSIS
        Setting definitions of a device preparation policy whose text values hold the id of an app, a
        script or a group: the id alone, or inside a JSON text. One output per id; the empty id is not one.
    #>
    param($Value, [string]$DefinitionId = '')
    if ($null -eq $Value -or $Value -is [string] -or $Value -is [ValueType]) { return }
    if ($Value -is [Collections.IList]) { foreach ($element in $Value) { Find-IbrDevicePreparationId -Value $element -DefinitionId $DefinitionId }; return }
    $own = $Value.PSObject.Properties['settingDefinitionId']
    if ($null -ne $own -and $own.Value) { $DefinitionId = [string]$own.Value }
    $odataType = $Value.PSObject.Properties['@odata.type']
    if ($null -ne $odataType -and [string]$odataType.Value -like '*StringSettingValue') {
        foreach ($match in [regex]::Matches((Get-IbrPropertyText -InputObject $Value -Path 'value'), '(?<![0-9a-fA-F])[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}(?![0-9a-fA-F])')) {
            if ($match.Value -ne '00000000-0000-0000-0000-000000000000') { $DefinitionId }
        }
        return
    }
    foreach ($property in $Value.PSObject.Properties) { Find-IbrDevicePreparationId -Value $property.Value -DefinitionId $DefinitionId }
}

function Test-IbrMissingSecretSetting {
    param($Setting)
    $found = [Collections.Generic.List[string]]::new()
    Find-IbrSecretSettingValue -Value $Setting -Path '' -Found $found
    if ($found.Count -eq 0) { return $false }
    foreach ($candidate in @(Get-IbrPathValue -InputObject $Setting -Path 'settingInstance.simpleSettingValue')) {
        $value = Get-IbrPropertyText -InputObject $candidate.Value -Path 'value'
        if (-not $value) { return $true }
    }
    return ($found.Count -gt 0)
}

# Microsoft returns this group only to a POST request, which a backup never sends (BackupOnly).
$script:IbrDevicePreparationKey = 'AutopilotDevicePreparationPolicy'
$script:IbrDeviceGroupMessage = 'The device group of this policy (enrollment time grouping) is not in the backup and is not restored: set it by hand in Intune.'

Register-IbrAdapter -Name 'SettingsCatalog' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        $found = [Collections.Generic.List[string]]::new()
        $settings = $Item.Body.PSObject.Properties['settings']
        if ($null -ne $settings) { Find-IbrSecretSettingValue -Value $settings.Value -Path 'settings' -Found $found }
        foreach ($entry in $found) { $Item.Meta.secretsNotExported.Add($entry) }
        if ([string]$Type.key -eq $script:IbrDevicePreparationKey) { Add-IbrExportWarning -Item $Item -Message $script:IbrDeviceGroupMessage }
        $expected = $Item.Body.PSObject.Properties['settingCount']
        if ($null -ne $expected -and $null -ne $expected.Value -and $null -ne $settings) {
            $read = @($settings.Value).Count
            if ([int]$expected.Value -ne $read) {
                Add-IbrExportWarning -Item $Item -Message ("settingCount is {0} but {1} settings were read." -f $expected.Value, $read)
            }
        }
    }
    PlanCheck     = {
        param($Envelope, $Type, $Context)
        if ([string]$Context.Action -notin @('Create', 'Update')) { return }
        $settings = $Envelope.object.PSObject.Properties['settings']
        $devicePreparation = @()
        if ([string]$Type.key -eq $script:IbrDevicePreparationKey) {
            [pscustomobject]@{ kind = 'Limitation'; message = $script:IbrDeviceGroupMessage }
            if ($null -ne $settings) { $devicePreparation = @(Find-IbrDevicePreparationId -Value $settings.Value | Group-Object) }
            foreach ($group in $devicePreparation) {
                if ([bool]$Context.SameTenant) { [pscustomobject]@{ kind = 'Limitation'; message = ('Setting {0} holds {1} id(s) of apps, scripts or groups, sent as saved: the tool does not check that these objects still exist.' -f $group.Name, $group.Count) } }
                else { [pscustomobject]@{ kind = 'Block'; message = ('Setting {0} holds the id of an app, a script or a group of the source tenant; the tool does not map it. Create this policy by hand in the target.' -f $group.Name) } }
            }
        }
        if ([bool]$Context.SameTenant -or $null -eq $settings) { return }
        $collection = if (@($Type.endpoints | ForEach-Object { [string]$_.path }) -contains '/deviceManagement/compliancePolicies') { 'complianceSettings' } else { 'configurationSettings' }
        foreach ($group in @(Find-IbrReferenceSetting -Value $settings.Value | Group-Object -Property definitionId)) {
            $definition = [string]$group.Name
            if ($definition -in @($devicePreparation | ForEach-Object Name)) { continue }
            if (@($group.Group | Where-Object sure).Count -eq 0) {
                # Microsoft describes these settings as text; only the definition says that the text names another object.
                try { $read = Invoke-IbrGraphRequest -Method GET -Uri ('/deviceManagement/{0}/{1}' -f $collection, [Uri]::EscapeDataString($definition)) -Api beta -Step 'Check setting reference' -MaxRetries 2 }
                catch { [pscustomobject]@{ kind = 'Block'; message = ('Setting {0} holds an id and its definition could not be read in the target, so the tool cannot tell whether it points to another object: {1}' -f $definition, $_.Exception.Message) }; continue }
                $referred = $read.PSObject.Properties['referredSettingInformationList']
                if ($null -eq $referred -or @($referred.Value | Where-Object { $_ }).Count -eq 0) { continue }
            }
            [pscustomobject]@{ kind = 'Block'; message = ('Setting {0} points to another object of the source tenant by its id (script or reusable settings); the tool does not map it. Create this policy by hand in the target.' -f $definition) }
        }
    }
    BeforeWrite   = {
        param($Object, $Envelope, $Type, $Context)
        $settings = $Object.PSObject.Properties['settings']
        if ($null -eq $settings -or $null -eq $settings.Value) { return }
        $kept = [Collections.Generic.List[object]]::new()
        $current = if ($Context.ContainsKey('CurrentObject') -and $null -ne $Context.CurrentObject) { @(Get-IbrPathValue -InputObject $Context.CurrentObject -Path 'settings[]' | ForEach-Object Value) } else { @() }
        foreach ($setting in @($settings.Value)) {
            if (Test-IbrMissingSecretSetting -Setting $setting) {
                $definition = Get-IbrPropertyText -InputObject $setting -Path 'settingInstance.settingDefinitionId'
                # A PUT replaces every setting: on update, keep the target's own secret (Graph returns it as an encrypted token).
                $targetSetting = @($current | Where-Object { (Get-IbrPropertyText -InputObject $_ -Path 'settingInstance.settingDefinitionId') -eq $definition }) | Select-Object -First 1
                if ($null -ne $targetSetting) {
                    $kept.Add((Copy-IbrJsonValue $targetSetting))
                    $Context.Limitations.Add(("Setting {0} holds a secret value that was not exported: the target's current value was kept." -f $definition))
                    continue
                }
                $Context.Limitations.Add(("Setting {0} holds a secret value that was not exported: it was not restored." -f $definition))
                continue
            }
            $kept.Add($setting)
        }
        $Object.settings = $kept.ToArray()
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAH1CXInsGLwO2p
# ZRmbMbZieQs0xL7tWfeYC8AnWo3qEqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIInAAx8CJXEbI7CG16S5+IuNRzkjZRbpcBkVzhN+sNhiMA0GCSqG
# SIb3DQEBAQUABIIBgBwsiXW4CnCD/FPVgpJ4c6xLQmt84ZQ5un0vqDZXnC6lx5vg
# K+vWB1M1QCXPuJN13R2ScGpehMcPED8cE6c3nOsyPi/jt2gAenccx2mXF7dqPaM3
# cMNlP49Q7tyvwNU3Oup94YwT9DcqPL206S293U/rTc8ikMFyDQQBYb27iQuYwGdG
# pZOT/VQev2bMNgugSjp5F4BvEIpR1PjvwcPdJYtMbB8aQTAWgNGB4/wsG3iWIoZP
# Y20xT708vP5QIjsuSp27zy91aY8iZRs07/3ZYawMRWvoZBveLYnh+u5x3Fea1Z9d
# P9dg8Qvo7zeAEtAI5xqj2/huMsa8yvg508e6dHWipDpt6tjYQ/m1tQ04eKHiGgbj
# XacoJS/6AWWsXzwIhDiF3fd4nCNMOctxEqoq8AbXMoyd7XFYokrjY9X52/cxygB3
# Tq7a87Vrq9umOXXzFOVJCltce8OiFSa7Q6NYPFWpDGiSJpAgqCbuOgfA8fwDTDuV
# uuUZWgC6WCxlxMxdIqGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjQwNzQ0
# MDRaMC8GCSqGSIb3DQEJBDEiBCALMWBM79IweSGh0yiE4tK0garhVxYZEx3CZr7c
# t0eFdjANBgkqhkiG9w0BAQEFAASCAgBhUNn4vhlMnGuDDHXk3i+gWh7H+DdcJWDz
# Z/8gPo8pIUCgImB79nYB/0gVnVcgB8c3En/oOaHfF8JJzfgPLT3fNeWD00YCEI+6
# vVpsphTpMWstxhbCsnD/lVzXJjNfrNGUa9B5LgZIq7QmlPzmhdAQqhJMurxWkn3s
# TLdkgLNtzlH7HGfib8vmQvHO1vz4rC99hoMvNWUDiFiRznOla613ngmymHE0odyd
# qKPy4CiuFMNulv2ydweZ5/6lRltYlWJsqbfFlb5CiNJg2E1iAaIsbxaQEdROgX1A
# Lhk2J86fjA83ZdIWiDxLLpHD1fndIBQwiWHW09pLTqEhPGXiuy+kxVpcqz56EcGr
# Nsxdv2Bb/tiKxucxMYhbo6fI3C0h+HTBX8mmlVPxNWLfJ9zYN1y0uVUuAnGtTujN
# B4+EsKMXoQrXhxyPhkgzJmctcvDAurczpf7j4Jy17fz3+Vmf1m5ewvts98EBFaP5
# 50M90LPZ4DjLeArf8jCAapL8AuwQkKSKiX1PP+NRE55aDzok505IdoEbOI4cPuF4
# FpmdItYziiu49KfDvZ95mMrcjzKLcv0HhsxfDPHMw1inUiP5jk/Nt72X+mJggIrh
# 3KW6zuqgWlIAzcSEtH4ERyTy488e2dlQR6wbNtRYxNQFU97QJEask33S8VxYRfId
# a3bgNoOOKg==
# SIG # End signature block
