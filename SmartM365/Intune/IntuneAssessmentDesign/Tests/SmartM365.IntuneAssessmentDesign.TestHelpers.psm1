#Requires -Version 7.5
<#
.SYNOPSIS
    Helpers of the offline tests: fictitious collections, and the check of the source code.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
$script:Root = Split-Path $PSScriptRoot -Parent
foreach ($name in 'Core', 'Catalog', 'Protection', 'Privacy', 'Collect', 'Facts', 'Rules', 'Recommend', 'Decisions', 'Assessment', 'Document', 'Ooxml', 'Docx', 'Xlsx', 'Config', 'Graph', 'Tenant') { Import-Module (Join-Path $script:Root "Modules\SmartM365.IntuneAssessmentDesign.$name.psm1") -Global }

$script:SmallTypes = 'ScopeTag', 'AssignmentFilter', 'CompliancePolicy', 'EndpointSecurityPolicy', 'PowerShellScript'
function Get-TestFullSource { return (Read-IadJsonFile -Path (Join-Path $script:Root 'Demo\ContosoSource.json')) }
function Get-TestSource {
    # Five types with their 12 objects; the other types are not requested, so nothing is known about them.
    $source = Get-TestFullSource
    foreach ($type in $source.types) { if ($type.key -notin $script:SmallTypes) { $type.state = 'NotRequested'; $type.objects = @() } }
    $policies = $source.types | Where-Object key -EQ 'EndpointSecurityPolicy'
    $policies.objects = @($policies.objects | Where-Object name -NE 'WIN-FW-Regles')
    return $source
}
function Get-TestType { param($Source, [string]$Key) return ($Source.types | Where-Object key -EQ $Key) }

function New-TestCollection {
    # Writes a source and reads it back.
    param([Parameter(Mandatory = $true)]$Source, [Parameter(Mandatory = $true)][string]$Folder, $Protection)
    $path = Join-Path $Folder ([guid]::NewGuid().ToString('N') + $(if ($Protection) { '.iadenc' } else { '' }))
    [void](New-IadCollection -Source $Source -Path $path -Protection $Protection)
    return (Read-IadCollection -Path $path -Protection $Protection)
}
$script:RuleSet = $null
function New-TestAssessment {
    param([Parameter(Mandatory = $true)]$Source, [Parameter(Mandatory = $true)][string]$Folder)
    if ($null -eq $script:RuleSet) { $script:RuleSet = Get-IadRuleSet }
    return (New-IadAssessment -Collection (New-TestCollection -Source $Source -Folder $Folder) -RuleSet $script:RuleSet)
}
function Get-TestResult { param($Assessment, [string]$RuleId) return ($Assessment.findings | Where-Object ruleId -EQ $RuleId) }

function Set-TestEverythingElseEmpty {
    # Keeps the five types used by the first tests; the others are read and empty.
    param($Source)
    foreach ($type in $Source.types) { if ($type.key -notin $script:SmallTypes) { $type.state = 'Empty'; $type.objects = @() } }
}

function Test-WindowCode {
    # The three things that only the window may do: load WPF, own the sign-in window, open one page.
    param([Parameter(Mandatory = $true)][string]$Leaf, [Parameter(Mandatory = $true)]$Command)
    $text = $Command.Extent.Text
    $parent = $Command.Parent
    while ($null -ne $parent -and $parent -isnot [Management.Automation.Language.FunctionDefinitionAst]) { $parent = $parent.Parent }
    $function = if ($null -ne $parent) { $parent.Name } else { '' }
    if ($Leaf -ceq 'SmartM365.IntuneAssessmentDesign.Gui.Theme.ps1') { return $text -cmatch '^Add-Type -AssemblyName (PresentationFramework|PresentationCore|WindowsBase)(, (PresentationFramework|PresentationCore|WindowsBase))*$' }
    if ($Leaf -ceq 'SmartM365.IntuneAssessmentDesign.Gui.SignIn.ps1' -and $function -ceq 'Set-IadGuiSignInOwner' -and $text -cmatch '^Add-Type -TypeDefinition @\x27') {
        $imports = @([regex]::Matches($text, 'DllImport\("([^"]+)"[^\]]*\][^;]*?\b(\w+)\(') | ForEach-Object { $_.Groups[1].Value + '!' + $_.Groups[2].Value })
        $usings = @([regex]::Matches($text, 'using ([\w.]+);') | ForEach-Object { $_.Groups[1].Value })
        return [regex]::Matches($text, 'DllImport').Count -eq 5 -and ($imports -join ',') -ceq 'kernel32.dll!GetConsoleWindow,user32.dll!IsWindowVisible,user32.dll!GetClassNameW,user32.dll!GetValue,user32.dll!SetValue' -and ($usings -join ',') -ceq 'System,System.Runtime.InteropServices,System.Text' -and $text -cnotmatch 'System\.(Net|IO|Diagnostics)|Process'
    }
    if ($Leaf -ceq 'SmartM365-IntuneAssessmentDesign-GUI.ps1' -and $function -ceq 'Open-IadGuiPage') { return $text -ceq 'Start-Process -FilePath $Url' -and $parent.Extent.Text.Contains("if (-not `$Url.StartsWith('https://learn.microsoft.com/', [StringComparison]::Ordinal)) { throw") }
    return $false
}

function Find-ForbiddenCode {
    <#
    .SYNOPSIS
        Returns every trace of network or write code, or of a link to another tool, in scripts.
    #>
    param([Parameter(Mandatory = $true)][string[]]$Path)
    $commands = '^(Invoke-RestMethod|Invoke-WebRequest|irm|iwr|curl|curl\.exe|wget|Start-BitsTransfer|Test-NetConnection|Send-MailMessage|Invoke-Expression|iex|Add-Type|Start-Process|Invoke-Command|Install-Module|Install-PSResource|Save-Module)$|-(Mg|MgGraph|Ibr|AzureAD|Entra)\w*$|^(Restore|Undo)-|^(New|Update|Set|Remove)-IadTarget'
    foreach ($file in $Path) {
        # Shared start picture, copied without a change: known by its hash.
        if ((Split-Path $file -Leaf) -ceq 'SmartM365.GuiSplash.ps1') { if ((Get-FileHash -LiteralPath $file).Hash -ne '1197743471AFAD19AF2A79AF86BD77A878EFCC039E8ADF63A9C884A6DE0E173E') { 'SmartM365.GuiSplash.ps1 has changed' }; continue }
        $errors = $null
        $ast = [Management.Automation.Language.Parser]::ParseFile($file, [ref]$null, [ref]$errors)
        if ($errors) { "$file : not valid" }
        # The Graph module only: one request, GET written in the code, no body, no splatting.
        $graph = (Split-Path $file -Leaf) -eq 'SmartM365.IntuneAssessmentDesign.Graph.psm1'
        if ($graph) {
            $requests = @($ast.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -match 'Invoke-(Mg)?GraphRequest$' }, $true))
            if ($requests.Count -ne 1) { "Graph module: $($requests.Count) requests instead of 1" }
            foreach ($request in $requests) {
                $text = @($request.CommandElements | ForEach-Object { $_.Extent.Text })
                $index = [array]::IndexOf($text, '-Method')
                if ($index -lt 0 -or $text[$index + 1] -cne 'GET' -or @($text -match '^-(Body|InputFilePath|M|Me|Met|Meth|Metho|B|Bo|Bod)$').Count -gt 0 -or @($text -match '^(-\w+:|@\w)').Count -gt 0) { 'Graph module: the request is not a plain GET' }
            }
        }
        foreach ($node in $ast.FindAll({ $true }, $true)) {
            $text = ''
            if ($node -is [Management.Automation.Language.CommandAst]) { $name = $node.GetCommandName(); if ($name -and $name -match $commands -and -not ($graph -and $name -cin 'Invoke-MgGraphRequest', 'Connect-MgGraph', 'Disconnect-MgGraph', 'Get-MgContext', 'Get-MgGraphOption', 'Set-MgGraphOption') -and -not (Test-WindowCode -Leaf (Split-Path $file -Leaf) -Command $node)) { $text = $name } }
            elseif ($node -is [Management.Automation.Language.FunctionDefinitionAst]) { if ($node.Name -match $commands) { $text = $node.Name } }
            elseif ($node -is [Management.Automation.Language.TypeExpressionAst] -or $node -is [Management.Automation.Language.TypeConstraintAst]) { if ($node.TypeName.FullName -match '(^|\.)(Net\.|HttpClient|WebClient|TcpClient|Sockets)') { $text = $node.TypeName.FullName } }
            elseif ($node -is [Management.Automation.Language.StringConstantExpressionAst] -or $node -is [Management.Automation.Language.ExpandableStringExpressionAst]) { $own = $node.Parent -is [Management.Automation.Language.CommandAst] -and $node.Parent.CommandElements[0] -eq $node -and (Test-WindowCode -Leaf (Split-Path $file -Leaf) -Command $node.Parent); if ($node.Value -match $commands -and -not $graph -and -not $own) { $text = $node.Value } elseif ($node.Value -match 'graph\.microsoft\.(com|us)|login\.microsoftonline|IntuneBackupRecovery|Net\.WebClient|HttpClient|WinHttp|XMLHTTP' -and -not ($graph -and $node.Value -ceq 'graph.microsoft.com')) { $text = $node.Value } }
            if ($text) { '{0}:{1}: {2}' -f (Split-Path $file -Leaf), $node.Extent.StartLineNumber, $text }
        }
    }
}
Export-ModuleMember -Function *

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCD12+BtVggBQ78S
# KAqp6dsxcTZuUjnYdvRQ2jX4L5nB9qCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIEh+HyU6MOySvX/U/cgLB9hroQcxBqhBLBLBmIGLkXDEMA0GCSqG
# SIb3DQEBAQUABIIBgG9bP8uW1YfqvYwJgiuytXYc7nUCg4kkkXq0cKe0SSA+Nj9z
# tVcihWsbvOPrAELXpzSxfClOWZNqQsJy0edDUikN3auspBoGMviGn9H/n3bm4AUo
# 2WcTVKYacCwpc0wD35Bh3oxfiSlVnQ7ItoM4f06cSR7b9+Skyg7/WbU8V3N6cxyq
# Z7cAu6iNsJHo0tiNIJJQQp2Mrxj5rmxCMSc8g5X3sKRqEpmdEE7VhyZbk1uSI7Xc
# 7J1kfgt96KWC2GmtvYVOEa71HpQ+ZudjmAfhM4E5lXViZcAzOwgCs2hwYnp0IoEO
# sUArpguw+HnyzB2YeXw2jT0skXHUwMvdh/jnAOO2uBFcMMozl/1AV9RusR7dJpIh
# M2BKA+1ege/2Fv0t0m6N/mSjCnljCIsxoQbc2qNLcBwlYVsMV2j6GBbUdnzJ8KNd
# GG4z1STLYIRf6SncIqlX9GtdZkqp+pHqGw27NGsY1uXhtMgkDy61nLNfrn1ZtcJy
# xRICn6i8wDVvUr5+mKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYyMDM5
# NTNaMC8GCSqGSIb3DQEJBDEiBCCp5NnO7Li6CxFrZ8hYRrSQVk+6Uk20P6fnC8PJ
# Ek6avjANBgkqhkiG9w0BAQEFAASCAgAokThUiMASR4saFYRhxZP5TSPYuxQhOsB2
# GzOUYqAfJFU+vskNPRLOqetU5T81Y2WVbG63pv+Dg2a5nHTISMlhoGdQ5YKOG2sl
# lbI4+tfyFpE1sbJBBmGf9yq2CFyF8e46m/UTzBorQqt7Hi7cFAEUMorK7kv/pcWI
# zr1tbeftK4cqgj/QbZXUxRVC+v6Fmi+ZWeFGVSIuTHb0K2m17itnptj7/tVAqNgy
# nr3fF/yJcDuMXf+JE9qJ7izPNzgGVUqlCIRIMyWq5dPtQA+mPugZDren7PwSCMMU
# lDomGkkoUGKBWjauynZvsEHuEwJJ8JkywvB2VrjYiwPTKjy6JSzeEiJ/BMUOU97D
# PDgEm+UjFOah0ueVKHQz1JBgiGWwi0bYZXp17Cl6ZDwD6PfRYq9Ce5R3ihmUGdPu
# LjKcRlxSi73ZFBRUyqh9LacnFeTGyggTKRoFgvgD1lNI3OhVursxgorZ07ol5/y3
# 3O1GsIhGzV1oFSXeXD5H9ROatbG0eBWxDHE3OhlQ3CskuHcX+kxSJuEVK3CZMGHV
# L41wivW6PgTXZ2XAav9PJ2CgVls5aKOIXlXEGiJKiAkTaSAd/6pNAimfK6BTiLo6
# bYYAMe/TLz6bVKKnziVn+NjwPOJy0dBb/BTyOMgm95F87qnSLQCAWJ7oNufR1AEd
# Pw2IiinYBQ==
# SIG # End signature block
