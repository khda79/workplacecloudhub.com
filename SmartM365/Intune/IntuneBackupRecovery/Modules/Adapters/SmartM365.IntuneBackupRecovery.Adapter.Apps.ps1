<#
.SYNOPSIS
    Mobile apps adapter. Apps with content and store-synced apps are flagged (never created incomplete: an app with content only with its package, sent by the restore engine); restore links categories after the app is written and rebuilds relationships once every app exists.

.VERSION
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
    Dot-sourced by SmartM365.IntuneBackupRecovery.Adapters.psm1.
#>
function ConvertTo-IbrAppRelationship {
    # The properties of a relationship that a restore writes; the others are filled in by Intune.
    param([Parameter(Mandatory = $true)]$Relationship, [Parameter(Mandatory = $true)][string]$TargetId)
    $entry = [ordered]@{ '@odata.type' = (Get-IbrPropertyText -InputObject $Relationship -Path '@odata.type'); targetId = $TargetId }
    foreach ($name in @('dependencyType', 'supersedenceType')) {
        $value = Get-IbrPropertyText -InputObject $Relationship -Path $name
        if ($value) { $entry[$name] = $value }
    }
    return [pscustomobject]$entry
}

function Test-IbrAppCategoryWrite {
    # Types whose apps a restore can create: their categories are written after the app.
    param([Parameter(Mandatory = $true)][psobject]$Type)
    return ([string]$Type.key -eq 'AppWithoutContent' -or ([string]$Type.key -eq 'AppWithContent' -and 'Create' -in @($Type.restore.allowedActions)))
}

Register-IbrAdapter -Name 'Apps' -Hooks @{
    AfterItemRead = {
        param($Item, $Type, $Context)
        switch ([string]$Type.key) {
            'AppWithContent' { $Item.Meta.flags.Add('ContentNotExportable') }
            'AppStoreSynced' { $Item.Meta.flags.Add('StoreSynced') }
        }
    }
    PlanCheck     = {
        param($Envelope, $Type, $Context)
        if (@($Envelope.ibr.flags) -contains 'ContentNotExportable' -and -not $Context['Package']) {
            [pscustomobject]@{ kind = 'Limitation'; message = 'This restore does not use a saved package of the app: only assignments can be applied to an app that already exists in the target.' }
        }
    }
    PreviewWrites = {
        param($Object, $Root, $TargetId, $Type, $Context)
        if (-not (Test-IbrAppCategoryWrite -Type $Type)) { return }
        $wanted = @(Get-IbrPathValue -InputObject $Object -Path 'categories[].id' | ForEach-Object { [string]$_.Value } | Where-Object { $_ })
        $existing = @()
        if ($Context.Operation -eq 'Update') {
            $existing = @(Get-IbrGraphCollection -Uri ((Get-IbrItemUri -EndpointPath $Context.EndpointPath -Id $TargetId) + '/categories') -Api ([string]$Type.api) -Step ('Categories {0} {1}' -f $Type.key, $TargetId) | ForEach-Object { [string]$_.id })
        }
        foreach ($categoryId in $wanted) { if ($categoryId -notin $existing) { 'POST {0}/{1}/categories/$ref' -f $Root, $TargetId } }
    }
    AfterWrite    = {
        param($Body, $Envelope, $Type, $Context)
        if (-not (Test-IbrAppCategoryWrite -Type $Type)) { return }
        $source = if ($Context.ContainsKey('Object') -and $null -ne $Context.Object) { $Context.Object } else { $Envelope.object }
        $wanted = @(Get-IbrPathValue -InputObject $source -Path 'categories[].id' | ForEach-Object { [string]$_.Value } | Where-Object { $_ })
        if ($wanted.Count -eq 0) { return }
        $uri = Get-IbrItemUri -EndpointPath $Context.EndpointPath -Id $Context.TargetId
        $step = 'Categories {0} {1}' -f $Type.key, $Context.TargetId
        $existing = @()
        if ($Context.Operation -eq 'Update') { $existing = @(Get-IbrGraphCollection -Uri ($uri + '/categories') -Api ([string]$Type.api) -Step $step | ForEach-Object { [string]$_.id }) }
        $base = (Get-IbrGraphSettings).BaseUri
        foreach ($categoryId in $wanted) {
            if ($categoryId -in $existing) { continue }
            $reference = [pscustomobject]@{ '@odata.id' = ('{0}/deviceAppManagement/mobileAppCategories/{1}' -f $base, $categoryId) }
            [void](Invoke-IbrGraphRequest -Method POST -Uri ($uri + '/categories/$ref') -Api ([string]$Type.api) -Body $reference -Step $step)
        }
    }
    Deferred      = {
        # Returns the request to send (Suffix, Body, and Keys: the relationships of the backup, without those kept from the target), or nothing when the target already has the relationships of the backup.
        param($Envelope, $Type, $Context)
        $wanted = [ordered]@{}
        foreach ($relationship in @(Get-IbrPathValue -InputObject $Envelope.object -Path 'relationships[]' | ForEach-Object Value)) {
            $name = Get-IbrPropertyText -InputObject $relationship -Path 'targetDisplayName'
            if ((Get-IbrPropertyText -InputObject $relationship -Path 'targetType') -eq 'parent') {
                # The same link seen from the other app: sent from here, it could be written the wrong way round.
                if (-not (& $Context.IsWritten (Get-IbrPropertyText -InputObject $relationship -Path 'targetId'))) { $Context.Limitations.Add(('Relationship with app {0} not restored from this app: it belongs to the other app. Check it in Intune.' -f $name)) }
                continue
            }
            $sourceId = Get-IbrPropertyText -InputObject $relationship -Path 'targetId'
            $targetId = & $Context.MapId 'App' $sourceId
            if (-not $targetId -and (& $Context.IsPending 'App' $sourceId)) { $targetId = '<new id of {0}>' -f $sourceId }
            if (-not $targetId) {
                $Context.Limitations.Add(('Relationship to app {0} not restored: the app is not in the target.' -f $name))
                continue
            }
            $entry = ConvertTo-IbrAppRelationship -Relationship $relationship -TargetId $targetId
            $wanted[('{0}|{1}' -f $entry.'@odata.type', $targetId)] = $entry
        }
        if ($wanted.Count -eq 0) { return }
        $current = [ordered]@{}
        if ($Context.Operation -ne 'Create') {
            $uri = Get-IbrItemUri -EndpointPath $Context.EndpointPath -Id $Context.TargetId -Suffix 'relationships'
            foreach ($relationship in @(Get-IbrGraphCollection -Uri $uri -Api ([string]$Type.api) -Step ('Relationships {0} {1}' -f $Type.key, $Context.TargetId))) {
                if ($null -eq $relationship -or (Get-IbrPropertyText -InputObject $relationship -Path 'targetType') -eq 'parent') { continue }
                $entry = ConvertTo-IbrAppRelationship -Relationship $relationship -TargetId (Get-IbrPropertyText -InputObject $relationship -Path 'targetId')
                $current[('{0}|{1}' -f $entry.'@odata.type', $entry.targetId)] = $entry
            }
        }
        $write = [Collections.Generic.List[object]]::new()
        $changed = $false
        foreach ($key in $wanted.Keys) {
            $write.Add($wanted[$key])
            if (-not $current.Contains($key) -or (ConvertTo-IbrJson -InputObject $current[$key] -Compress) -ne (ConvertTo-IbrJson -InputObject $wanted[$key] -Compress)) { $changed = $true }
        }
        foreach ($key in $current.Keys) {
            if ($wanted.Contains($key)) { continue }
            # Kept in the request: the documentation does not say whether it replaces the whole set.
            $write.Add($current[$key])
            $Context.Limitations.Add(('Relationship to app {0} is not in the backup: kept in the target.' -f $current[$key].targetId))
        }
        if ($changed) { [pscustomobject]@{ Suffix = 'updateRelationships'; Body = [pscustomobject]@{ relationships = $write.ToArray() }; Keys = [string[]]@($wanted.Keys) } }
    }
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCP30B6BfYiFXzQ
# n5h7DTTNHApxD5FtNM9eNowQXvGxzqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIP7EYhymUlkzljRcMITzhe+iRJGmgrco6Oyyy4PTcsHOMA0GCSqG
# SIb3DQEBAQUABIIBgCiF7vlMGfhCT2eGdBLkmevHmm4hEkEgxhChWOOXksElMKdM
# 9qtkCYsIyf1vH4GhZtiI1VwiRjjVgurbHt5qzAFN2gGZwhFqM/GSvVz6JrNzTZNs
# UGRJJJr81SHjHV+0praJu32mgucZBQDrpuvPg0P00jdMCvdqIoBkiB1WoWL3ej3G
# Y/a59/mxvXvRCXjqpwNDmeWTkJb45B4PIQyFJwvcKDB3KKm0rK+xOs0TNoMo0JQo
# jk9ezzPZmZXjgBG6REJNx4Td0UUeRMVUOgt3bs3TfAY+aDaM1jCS76jnjwjfC9s2
# mxSeE8tCTR2SbHNja8ZYdxgUokXvYxIp8qJLGzN+7B7jBwLnrs5LfnckjgRDxCyM
# PydgABzdbTz/Bul3r285MLzvLoAH9TyKq3RlEzX2iJypoKzruG2SrRtv4GimdoOt
# TUTtu5wl7Q1W1qWeIireAdncZG2fSFpSQkjsrkE0QRvK6KbFBrCTUVPUEud7cQov
# Pos1Yavy4GrEvpoG7qGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MThaMC8GCSqGSIb3DQEJBDEiBCA4Nm73+GqUS0bn6nDq8WqJHTRbrYYZMm+Xo8O0
# x76mljANBgkqhkiG9w0BAQEFAASCAgBb9/g9wUu1gTRtam0yEt7FRKsbta0dD9Ni
# 3eZeYs+3US8rWPY6xy/Ty1GDW+3gc9doDU62QCdf6YOD6T55IAEWtxBwuw5B8tHQ
# pkqsy9yNBd9ECw461ymzKlYcy0Xcy4wQ1dj6tj7HjEGYGoWSDJgqlPmQQJL31pv7
# Cm7ySkftPGwqYlxXBIXytVGOWIoi8Gh+rJaAVcgmHve64BSyg2Hi9qDzacea/yZN
# d4DUmvUYE9xfX35wn+p9NcOTaMek9bc2U/BZ4YLLwMn+uid04MqpuGUdv+AihE1l
# ewuZwQSX7y6NrEXg1+JxIIx9weAbpg5pyrRu7Ebc3PyrdETWPVd2cGOJTn31Tryx
# ym+hcTY7J13DPbCeviNSoaC7JO9IT4qJHVXB9xmvNsvlgU9OOMXE8VZmwxTWFpRg
# ZI+kSinW7qupczZDg74a0Y5Uwvesls42LFk73WysNN+Ks6TCzWCEcdlre9plOKsN
# 2CNQGhX6q50qjyb8vTlbalnV5vneJVH1UTvswcfMmzK7eBWjMUK8diH7/VXY2ZiR
# ySxO1XfLxPLdBTzxCUfqYlv1Jb5bytxTWItGg8+UvlZ28fFWjaBCQ5NMepcwpQNC
# IeWp0M3BNpr0DEePUCgGx1r6X8jD1+y6OTZBSFipbMODXW7XvZXRijEuslWjlQIb
# Z21fGH1OgQ==
# SIG # End signature block
