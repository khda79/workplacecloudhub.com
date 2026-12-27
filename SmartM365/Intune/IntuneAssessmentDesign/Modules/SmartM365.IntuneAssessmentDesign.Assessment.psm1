#Requires -Version 7.5
<#
.SYNOPSIS
    Assessment of Smart Intune Assessment & Design: runs the rules, saves and opens the result.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Protection.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Facts.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Rules.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Recommend.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Decisions.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Questions.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Privacy.psm1') -Scope Local

function New-IadAssessment {
    <#
    .SYNOPSIS
        Applies every active rule to a collection. The result holds all the documents need: rules,
        configuration without secrets, coverage, findings and recommendations.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Collection, [Parameter(Mandatory = $true)]$RuleSet)
    $context = Get-IadFactContext -Collection $Collection -Facts $RuleSet.Facts
    $rank = 0
    $findings = @(foreach ($rule in $RuleSet.Rules) { $rank++; Write-IadProgress -Step Rules -Index $rank -Count $RuleSet.Rules.Count -Detail $rule.id; Invoke-IadRule -Rule $rule -Context $context })
    $tenantId = Get-IadPropertyText -InputObject $Collection.Manifest -Path 'tenant.id'
    Write-IadProgress -Step Recommendations
    $recommendations = New-IadRecommendation -Findings $findings -Rules $RuleSet.Rules -TenantId $tenantId -ManagedPlatform $context.Platforms -PlatformsKnown:$context.PlatformsKnown
    $catalog = Get-IadCatalog
    $coverage = foreach ($type in $catalog.types) {
        $state = $Collection.Types[$type.key]
        [ordered]@{ typeKey = $type.key; displayName = $type.displayName; state = $state.State; count = $state.Count; damaged = $state.Damaged; reason = $state.Reason; permission = ($type.readPermissions -join ', ') }
    }
    $assessment = [ordered]@{
        schemaVersion = (Get-IadToolInfo).AssessmentSchemaVersion; kind = 'IadAssessment'
        assessmentId = 'A-{0}-{1}' -f (Get-Date -Format 'yyyyMMddHHmmss'), [guid]::NewGuid().ToString('N').Substring(0, 6)
        createdAt = (Get-Date -Format 'yyyy-MM-ddTHH:mm:sszzz'); toolVersion = (Get-IadToolInfo).ToolVersion
        ruleSet = [ordered]@{ version = $RuleSet.Version; sha256 = $RuleSet.Sha256 }
        collection = [ordered]@{ id = $Collection.Manifest.collectionId; createdAt = $Collection.Manifest.createdAt; tenant = (Copy-IadJsonValue -Value $Collection.Manifest.tenant); fictitious = $Collection.Fictitious; importedFrom = (Get-IadPropertyText -InputObject $Collection.Manifest -Path 'importedFrom'); incomplete = $Collection.Incomplete; platforms = $context.Platforms; platformsKnown = $context.PlatformsKnown }
        coverage = @($coverage); problems = @($Collection.Problems); findings = $findings; recommendations = $recommendations
        questions = @(Get-IadObjectPropertyOrDefault $RuleSet 'Questions' @()); rules = @($RuleSet.Rules); configuration = @($context.Documents); conflicts = @($context.Conflicts)
    }
    # Same shape as an assessment read from a file.
    return (Copy-IadJsonValue -Value ([pscustomobject]$assessment))
}

function Save-IadAssessment {
    <#
    .SYNOPSIS
        Writes an assessment and its decisions, in two files of a folder or in an encrypted archive.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    if ($null -ne $Protection) {
        $files = [ordered]@{ 'assessment.json' = (ConvertTo-IadJson -InputObject $Assessment -Compress); 'decisions.json' = (ConvertTo-IadJson -InputObject $DecisionSet) }
        return (Protect-IadFileSet -Files $files -Protection $Protection -DestinationPath $Path -Metadata @{ kind = 'IadAssessment' }).Path
    }
    if (-not (Test-IadPlaintextAllowed -Tenant $Assessment.collection.tenant)) { throw (New-IadException -ExitCode 5 -Message 'A production assessment is encrypted, and so is an assessment of an unknown environment: give a password (-ArchivePassword), a certificate (-CertificateThumbprint), or accept the risks of files without encryption (-NoEncryption).') }
    $file = Join-Path $Path 'assessment.json'
    if (-not (Test-Path -LiteralPath $file)) { Save-IadJsonFile -Path $file -InputObject $Assessment }
    Save-IadJsonFile -Path (Join-Path $Path 'decisions.json') -InputObject $DecisionSet
    return $Path
}

function Read-IadAssessment {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    if (-not (Test-Path -LiteralPath $Path)) { throw (New-IadException -ExitCode 4 -Message "Assessment not found: $Path") }
    $full = (Resolve-Path -LiteralPath $Path).ProviderPath
    $encrypted = Test-Path -LiteralPath $full -PathType Leaf
    $content = if ($encrypted) { Open-IadArchiveContent -Path $full -Protection $Protection } else { Get-IadFolderContent -Path $full }
    try {
        try { $assessment = Read-IadContentJson -Content $content -RelativePath 'assessment.json'; $decisions = Read-IadContentJson -Content $content -RelativePath 'decisions.json' }
        catch { throw (New-IadException -ExitCode 4 -Message ('The assessment is missing or damaged: ' + $_.Exception.Message)) }
        foreach ($part in @($assessment, 'IadAssessment', (Get-IadToolInfo).AssessmentSchemaVersion), @($decisions, 'IadDecisions', (Get-IadToolInfo).DecisionSchemaVersion)) {
            if ((Get-IadPropertyText -InputObject $part[0] -Path 'kind') -cne $part[1]) { throw (New-IadException -ExitCode 4 -Message 'This is not an assessment of this tool.') }
            if ((Get-IadPropertyText -InputObject $part[0] -Path 'schemaVersion') -ne [string]$part[2]) { throw (New-IadException -ExitCode 4 -Message 'The format of the assessment is not supported by this version of the tool.') }
        }
        # The id is used in folder names.
        if ([string]$assessment.assessmentId -cnotmatch '^A-\d{14}-[0-9a-f]{6}$') { throw (New-IadException -ExitCode 4 -Message 'The id of the assessment is not valid.') }
        if ($decisions.assessmentId -cne $assessment.assessmentId) { throw (New-IadException -ExitCode 4 -Message 'The decisions belong to another assessment.') }
        # An assessment of an earlier version can hold a form of secret that is known only since.
        foreach ($document in @($assessment.configuration)) {
            foreach ($row in @($document.settings)) {
                if ($row.value -isnot [string]) { continue }
                if ([string](Get-IadObjectPropertyOrDefault $row 'key' '') -like '*CommandLine' -or @(Get-IadObjectPropertyOrDefault $row 'path' @()) -like '*CommandLine') { $row.value = Protect-IadCommandLine -Text $row.value }
                $row.value = Protect-IadText -Text $row.value
            }
        }
        # In a folder, the assessment file is never written again: the answers are applied when it is read.
        $assessment = Get-IadAnsweredAssessment -Assessment $assessment -DecisionSet $decisions
        return [pscustomobject]@{ Assessment = $assessment; Decisions = $decisions; Encrypted = $encrypted; Path = $full }
    }
    finally { Close-IadCollectionContent -Content $content }
}

Export-ModuleMember -Function 'New-IadAssessment', 'Save-IadAssessment', 'Read-IadAssessment'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBifXsg6W87eCGS
# 0+zAEgxPYzotFajRYLno2YHdi9r7QKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDCtWndo07SgV+ODEEyO0vVL+tCK+2euAq8jhGftwqAqMA0GCSqG
# SIb3DQEBAQUABIIBgDuUd1KFro3yQTdvg23EWwSTr36zIJWW+aeTatCB/kQ1eRRq
# t4I8wkSYRJvwTfr4c0Jg6XyORDf77iequvrHdnhO2AXSsKs9coG4DePe6Yg3Qm+U
# lGJV7MIbBzGaficVLoSGJ5X+M934RCV+cs4LEz1S6XyKY5Tpe7FdzqCtMW7K7610
# GpW5UkTesXdfbFTetARp3YZi8FfUdnlY7fprtylyi388ipXtziYp4GJD24Gkb/QA
# E4Dtsg5D4gAanegw5K0DG2gnRevIe9clUueVhyJ5gtS1tOOb6lOepRMAv+Jt0wgE
# PxL/LqwrnUP+GXpzfnCmcm04sSYbLmX0clwFFVLsoINy0rCzCFTJ++AcXW4oj/95
# paurXCKx5tdtvFTi5mV/eD6xSR4vDgh0c1fDaM0+oBlrbMEv6PtI1GpZyBTNqqpj
# Nxw3hcYHgrtrs0SKYb2N0sKh8JnksveRQMpAFLLY3u8HDWzKurnmIK/J2vR0tniv
# d4fxlhvb4FcHsPbPBKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTE5
# MzFaMC8GCSqGSIb3DQEJBDEiBCD0fwY5gJEEOkymuPHI973riTHm9G5va86Rpv5r
# 0n9y+TANBgkqhkiG9w0BAQEFAASCAgBpqc3JaaE18jboDh66iBS+bBAmg+eYoZla
# CWgzipzW1M3S04E8DMQBwx9iuxpkChNZCfk3TrkfzdqPn/7029YMVzYFqjzDzG5U
# 16kJVOBTg6d2wE8E8O7foP8VgLDo1Kfhxv4VZBuGjSAiAt+Z93/2BJbg2TX9cn5m
# tvb8AT5mJ3+AnYiWFbF+EMnMnxGiJTkYUmuOKPOBRnlGdjWFcZv7WW2W8NXXXTic
# dcXmOBHNG0ZBy2a3mKTgHFJXeUfCqcMA28xzNi3T0zZwD/3dQiPOHxhkMF7nICI8
# 3j9h7Mn6GZ8sgPpeQ1+3FWDTlOehjmMONMafEpRjyy4GziRRKExnC0GajWkTe89U
# qCJuQKIHOWKmi2IyJ4CLDfSwCnrhtfXtqKadUojvtG8CILWR/aKUtDSC1oc9HGZs
# 1WnBe8Ptu3Z1sMisToHZKL1XYbY1EeO3FMbCTT6+mh2BtQI+VTKNEhQ2Cfk4ILkU
# IHudCqlSKSIoWTS+0IkuOsHX1QA+WNqJ7zFn9IfsUmqS/CI78bid1x91EJ98kZ0A
# Oh5oKZax8o9yV/iUZCNomeKuVrT0uczrRYbcsXArFcKOqEO+185hZHFQfpdIP++T
# r9EO3l1eCawmhqYnOpm4mv2drjT+leaUJAs+L34ues/cRJzrVywfCyt0+SnJmyVr
# uYz9UppqNg==
# SIG # End signature block
