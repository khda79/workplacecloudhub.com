#Requires -Version 7.5
<#
.SYNOPSIS
    Reads and checks the catalog, the rules, the fact map and the document labels.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

$script:IadCatalog = $null

function Get-IadCatalog {
    [CmdletBinding()]
    param()
    if ($null -eq $script:IadCatalog) {
        $catalog = Read-IadJsonFile -Path (Join-Path $PSScriptRoot '..\Catalog\SmartM365.IntuneAssessmentDesign.Catalog.json')
        $default = [ordered]@{ partition = $null; itemRead = $false; itemExpand = ''; itemSelect = ''; children = @(); assignments = ''; excludeWhen = @(); platform = ''; maskedProperties = @(); droppedProperties = @(); absentStatus = @(); showAll = $false; addition = $false; option = ''; delegatedOnly = $false }
        foreach ($type in $catalog.types) { foreach ($name in $default.Keys) { if ($null -eq $type.PSObject.Properties[$name]) { $type | Add-Member -NotePropertyName $name -NotePropertyValue $default[$name] } } }
        $script:IadCatalog = $catalog
    }
    return $script:IadCatalog
}

function Get-IadTypeSelection {
    <#
    .SYNOPSIS
        Keys of the types to read. The types of the Entra option are read only when they are named,
        or with IncludeEntra.
    #>
    [CmdletBinding()]
    param([AllowEmptyCollection()][AllowNull()][string[]]$TypeKey, [switch]$IncludeEntra)
    $types = (Get-IadCatalog).types
    foreach ($key in $TypeKey) { if ($key -notin $types.key) { throw (New-IadException -Message "Unknown type '$key': see -Action ListTypes.") } }
    return , [string[]]@($types | Where-Object { if ($_.option) { $_.key -in $TypeKey -or $IncludeEntra } else { -not $TypeKey -or $_.key -in $TypeKey } } | ForEach-Object key)
}

function Get-IadRuleSet {
    <#
    .SYNOPSIS
        Returns the rules and the fact map, checked, with the hash written in every assessment.
    #>
    [CmdletBinding()]
    param(
        [string]$RulesPath = (Join-Path $PSScriptRoot '..\Rules\SmartM365.IntuneAssessmentDesign.Rules.json'),
        [string]$FactMapPath = (Join-Path $PSScriptRoot '..\Rules\SmartM365.IntuneAssessmentDesign.FactMap.json')
    )
    $rules = Read-IadJsonFile -Path $RulesPath
    $map = Read-IadJsonFile -Path $FactMapPath
    $errors = @(Test-IadRuleSet -Rules $rules -FactMap $map)
    if ($errors.Count -gt 0) { throw (New-IadException -Message ("The rules are not valid:`n" + ($errors -join "`n"))) }
    return [pscustomobject]@{
        Version = [string]$rules.ruleSetVersion
        Sha256  = Get-IadTextSha256 -Text ((ConvertTo-IadJson -InputObject $rules -Compress) + (ConvertTo-IadJson -InputObject $map -Compress))
        Rules   = @($rules.rules | Where-Object status -EQ 'Active')
        Facts   = @($map.facts)
        Questions = @(Get-IadObjectPropertyOrDefault $rules 'questions' @())
    }
}

function Get-IadConditionLeaf {
    param([Parameter(Mandatory = $true)]$Condition)
    foreach ($name in 'all', 'any') { if ($Condition.PSObject.Properties[$name]) { foreach ($child in @($Condition.$name)) { Get-IadConditionLeaf -Condition $child }; return } }
    if ($Condition.PSObject.Properties['ifPresent']) { foreach ($name in 'then', 'else') { Get-IadConditionLeaf -Condition $Condition.$name }; return }
    $Condition
}

function Test-IadRuleSet {
    <#
    .SYNOPSIS
        Checks the structure of the rules and of the fact map. Returns the errors, one text each.
    #>
    [OutputType([string])]
    param([Parameter(Mandatory = $true)]$Rules, [Parameter(Mandatory = $true)]$FactMap)
    $catalog = Get-IadCatalog
    $readTypes = @($catalog.types.key)
    $facts = @{}
    foreach ($fact in @($FactMap.facts)) {
        if ($facts.ContainsKey($fact.id)) { "Fact $($fact.id): written twice" }
        $facts[$fact.id] = $fact
        if ($fact.kind -cnotin 'setting', 'policyPerPlatform', 'secretIndicator', 'object') { "Fact $($fact.id): unknown kind '$($fact.kind)'" }
        if ($fact.status -cnotin 'Provisional', 'Confirmed') { "Fact $($fact.id): unknown status '$($fact.status)'" }
        if ($fact.typeKey -notin $readTypes) { "Fact $($fact.id): type '$($fact.typeKey)' is not read" }
        foreach ($language in 'en', 'fr') { if ($fact.kind -ceq 'object' -and -not (Get-IadPropertyText -InputObject $fact -Path "label.$language")) { "Fact $($fact.id): label.$language is empty" } }
        foreach ($condition in @(Get-IadObjectPropertyOrDefault $fact 'where' @())) { if ($condition.op -cnotin 'in', 'notIn', 'like', 'set', 'atLeast', 'hasSetting') { "Fact $($fact.id): unknown condition '$($condition.op)'" } }
        foreach ($type in @(foreach ($name in 'alsoPossibleIn', 'alsoIn', 'doubtWhen') { Get-IadObjectPropertyOrDefault $fact $name @() })) { if ($type -notin $readTypes) { "Fact $($fact.id): unknown type '$type'" } }
        if (-not ([string]$fact.source).StartsWith('https://learn.microsoft.com/')) { "Fact $($fact.id): no Microsoft source" }
    }
    $ids = @{}
    foreach ($rule in @($Rules.rules)) {
        $id = [string]$rule.id
        if ($id -cnotmatch '^IAD-[A-Z]{2,4}-\d{3}$') { "Rule '$id': id not valid" }
        if ($ids.ContainsKey($id)) { "Rule ${id}: written twice" }
        $ids[$id] = $true
        if ([string]$rule.version -notmatch '^\d+\.\d+\.\d+$') { "Rule ${id}: version not valid" }
        if ($rule.status -cnotin 'Active', 'Deprecated') { "Rule ${id}: unknown status" }
        if ($rule.severity -cnotin 'Critical', 'High', 'Medium', 'Low') { "Rule ${id}: unknown severity" }
        if ($rule.origin -cnotin 'Microsoft', 'CIS', 'Field') { "Rule ${id}: unknown origin" }
        if ($rule.domain -cnotin @($catalog.types.chapter)) { "Rule ${id}: unknown domain '$($rule.domain)'" }
        foreach ($other in @($rule.remediation.dependsOn)) { if ($other -cnotin @($Rules.rules.id)) { "Rule ${id}: depends on an unknown rule '$other'" } }
        if ($rule.origin -ceq 'Microsoft' -and -not ([string]$rule.source.url).StartsWith('https://learn.microsoft.com/')) { "Rule ${id}: no Microsoft source" }
        foreach ($date in 'pageUpdated', 'checkedOn') { if ([string]$rule.source.$date -notmatch '^\d{4}-\d{2}-\d{2}$') { "Rule ${id}: source.$date is not a date" } }
        foreach ($type in @($rule.requires.data) + @(Get-IadObjectPropertyOrDefault $rule.requires 'optional' @())) { if ($type -notin $readTypes) { "Rule ${id}: type '$type' is not read" } }
        if ((Get-IadPropertyText -InputObject $rule -Path 'thresholdOrigin') -cnotin '', 'Field') { "Rule ${id}: unknown thresholdOrigin" }
        if ($null -ne $rule.appliesWhen) {
            foreach ($name in $rule.appliesWhen.PSObject.Properties.Name) { if ($name -cnotin 'platformPresent', 'typePresent', 'objectPresent', 'otherwise') { "Rule ${id}: unknown appliesWhen '$name'" } }
            $needed = Get-IadPropertyText -InputObject $rule -Path 'appliesWhen.objectPresent'
            if ($needed -and -not ($facts.ContainsKey($needed) -and $facts[$needed].kind -ceq 'object')) { "Rule ${id}: unknown fact '$needed'" }
            if ((Get-IadPropertyText -InputObject $rule -Path 'appliesWhen.otherwise') -cnotin '', 'ManualCheck') { "Rule ${id}: unknown appliesWhen.otherwise" }
            if ((Get-IadPropertyText -InputObject $rule -Path 'appliesWhen.otherwise') -and $null -eq $rule.manualCheck) { "Rule ${id}: manualCheck is needed" }
            $needed = Get-IadPropertyText -InputObject $rule -Path 'appliesWhen.typePresent'
            if ($needed -and $needed -notin $readTypes) { "Rule ${id}: type '$needed' is not read" }
        }
        if ($rule.remediation.effort -cnotin 'S', 'M', 'L') { "Rule ${id}: unknown effort" }
        if ($rule.remediation.userImpact -cnotin 'Low', 'Medium', 'High') { "Rule ${id}: unknown user impact" }
        foreach ($path in 'title', 'rationale', 'remediation.action', 'remediation.target', 'remediation.risk', 'remediation.pilot', 'remediation.rollback', 'remediation.steps') {
            foreach ($language in 'en', 'fr') { if (-not (Get-IadPropertyText -InputObject $rule -Path "$path.$language")) { "Rule ${id}: $path.$language is empty" } }
        }
        $needed = Get-IadPropertyText -InputObject $rule.condition -Path 'ifPresent'
        if ($needed -and -not ($facts.ContainsKey($needed) -and $facts[$needed].kind -ceq 'object')) { "Rule ${id}: unknown fact '$needed'" }
        foreach ($leaf in @(Get-IadConditionLeaf -Condition $rule.condition)) {
            $op = Get-IadPropertyText -InputObject $leaf -Path 'op'
            $factId = Get-IadPropertyText -InputObject $leaf -Path 'fact'
            if ($op -ceq 'ask') { foreach ($language in 'en', 'fr') { if (-not (Get-IadPropertyText -InputObject $rule -Path "manualCheck.$language")) { "Rule ${id}: manualCheck.$language is needed" } }; continue }
            if ($op -ceq 'noConflict') { continue }
            if (-not $facts.ContainsKey($factId)) { "Rule ${id}: unknown fact '$factId'"; continue }
            $fact = $facts[$factId]
            $expected = switch -CaseSensitive ($op) { 'equals' { 'setting' } 'in' { 'setting' } 'existsForEach' { 'policyPerPlatform' } 'none' { 'secretIndicator' } 'exists' { 'object' } 'absent' { 'object' } 'every' { 'object' } default { '' } }
            if (-not $expected) { "Rule ${id}: unknown operator '$op'"; continue }
            if ($fact.kind -cne $expected) { "Rule ${id}: operator '$op' cannot be used on fact '$factId'" }
            if ($fact.typeKey -notin @($rule.requires.data) + @(Get-IadObjectPropertyOrDefault $rule.requires 'optional' @())) { "Rule ${id}: requires.data must name '$($fact.typeKey)'" }
            if ($expected -eq 'setting') {
                $known = @($fact.values.PSObject.Properties.Value)
                foreach ($value in @(Get-IadObjectPropertyOrDefault -Object $leaf -Name 'value' -Default '')) { if ($value -cnotin $known) { "Rule ${id}: value '$value' does not exist for fact '$factId'" } }
            }
            if ((Get-IadPropertyText -InputObject $leaf -Path 'assignedTo') -cnotin '', 'Any', 'Broad', 'None') { "Rule ${id}: unknown assignedTo" }
            if ((Get-IadPropertyText -InputObject $leaf -Path 'onFail') -cnotin '', 'ManualCheck') { "Rule ${id}: unknown onFail" }
            if ($op -ceq 'none' -and $null -eq $rule.manualCheck) { "Rule ${id}: manualCheck is needed" }
        }
    }
    $asked = @{}
    foreach ($question in @(Get-IadObjectPropertyOrDefault $Rules 'questions' @())) {
        $id = [string]$question.id
        if ($id -cnotmatch '^[a-z][A-Za-z]*\.[a-z][A-Za-z]*$') { "Question '$id': id not valid" }
        foreach ($name in 'title', 'text', 'why') { foreach ($language in 'en', 'fr') { if (-not (Get-IadPropertyText -InputObject $question -Path "$name.$language")) { "Question ${id}: $name.$language is empty" } } }
        if ($null -ne $question.source -and -not ([string]$question.source.url).StartsWith('https://learn.microsoft.com/')) { "Question ${id}: no Microsoft source" }
        foreach ($name in @($question.rules)) { if (-not $ids.ContainsKey($name)) { "Question ${id}: unknown rule '$name'" }; if ($asked.ContainsKey($name)) { "Question ${id}: rule '$name' already has a question" }; $asked[$name] = $true }
        if (@($question.options | Where-Object effect -CEQ 'Open').Count -ne 1) { "Question ${id}: one answer must be 'I do not know'" }
        if (@($question.options.key | Select-Object -Unique).Count -ne @($question.options).Count) { "Question ${id}: an answer is written twice" }
        foreach ($option in @($question.options)) {
            if ($option.effect -cnotin 'Keep', 'Manual', 'NotApplicable', 'Open') { "Question ${id}: unknown effect '$($option.effect)'" }
            foreach ($language in 'en', 'fr') { if (-not (Get-IadPropertyText -InputObject $option -Path "label.$language")) { "Question ${id}: label.$language of an answer is empty" } }
            foreach ($name in @(Get-IadObjectPropertyOrDefault $option 'manualRules' @())) { if ($name -cnotin @($question.rules)) { "Question ${id}: rule '$name' is not in this question" } }
        }
    }
}

function Get-IadLabelSet {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][ValidateSet('en', 'fr')][string]$Language)
    $all = Read-IadJsonFile -Path (Join-Path $PSScriptRoot '..\Labels\SmartM365.IntuneAssessmentDesign.Labels.json')
    # Names of properties are looked up without case difference, under 'property.'.
    $labels = @{}
    foreach ($property in (Read-IadJsonFile -Path (Join-Path $PSScriptRoot '..\Labels\SmartM365.IntuneAssessmentDesign.PropertyNames.json')).names.PSObject.Properties) { $labels['property.' + $property.Name] = [string]$property.Value.$Language }
    foreach ($property in $all.labels.PSObject.Properties) { $labels[$property.Name] = [string]$property.Value.$Language }
    # What a chapter, a type or a unique object is, under 'about.chapter.', 'about.type.' and 'about.object.'.
    $about = Read-IadJsonFile -Path (Join-Path $PSScriptRoot '..\Labels\SmartM365.IntuneAssessmentDesign.Descriptions.json')
    foreach ($part in @('chapter', 'chapters'), @('type', 'types'), @('object', 'objects')) { foreach ($property in $about.($part[1]).PSObject.Properties) { $labels['about.' + $part[0] + '.' + $property.Name] = [string]$property.Value.$Language } }
    $labels['@language'] = $Language
    return $labels
}

$script:IadLicenses = $null

function Get-IadIntunePlan {
    <#
    .SYNOPSIS
        Product name and Intune service plans of a subscription. The service plans of the collection are
        used when it holds them, otherwise the ones that Microsoft publishes for this product. Known is
        false when neither says what the subscription contains.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$SkuPartNumber, [AllowNull()][AllowEmptyCollection()][string[]]$ServicePlanId)
    # Some published names hold spaces that Microsoft Graph does not give.
    $clean = { param($text) ($text -replace '[\s_]+', '').ToLowerInvariant() }
    if ($null -eq $script:IadLicenses) {
        $data = Read-IadJsonFile -Path (Join-Path $PSScriptRoot '..\Catalog\SmartM365.IntuneAssessmentDesign.Licenses.json')
        $products = @{}
        foreach ($name in $data.productsWithoutIntune) { $products[(& $clean $name)] = [pscustomobject]@{ name = $name; plans = @() } }
        foreach ($property in $data.products.PSObject.Properties) { $products[(& $clean $property.Name)] = $property.Value }
        $script:IadLicenses = [pscustomobject]@{ Plans = $data.plans; Products = $products }
    }
    $product = $script:IadLicenses.Products[(& $clean $SkuPartNumber)]
    $ids = if ($null -ne $ServicePlanId) { $ServicePlanId } elseif ($null -ne $product) { $product.plans } else { @() }
    return [pscustomobject]@{
        Name  = $(if ($null -ne $product) { $product.name } else { $SkuPartNumber })
        Known = ($null -ne $ServicePlanId -or $null -ne $product)
        Plans = @($script:IadLicenses.Plans.PSObject.Properties | Where-Object { $_.Name -in $ids } | ForEach-Object { [string]$_.Value })
    }
}

Export-ModuleMember -Function 'Get-IadCatalog', 'Get-IadTypeSelection', 'Get-IadRuleSet', 'Test-IadRuleSet', 'Get-IadLabelSet', 'Get-IadIntunePlan'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAdKZ54KcGTHwyc
# jaFqcRQeb2o1jIIORpvkOHWQc5plV6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIMIUSGlLaAtwHzUtJ7761JsxBhGO9J5cotMWSmPEZjyLMA0GCSqG
# SIb3DQEBAQUABIIBgIKRhwbDJVWvHxTA9zwSn2Kki/IXwl0LAF/aDdRCKvS/HMmQ
# nV+E8Z+sHxMQ0Wnt7k2IoL0N//MCPhsi8ajKMvrsXM2rjY8c3xVQPfHx/yBF4aiu
# xk1WvXflmtpiO6fGYIRANXi7za3UXi3DtU0dcRr7GwV9rln6bGuIpKkFS/EsSsaS
# gsz+uc6rpyy3g2fZCgEvi+1eYRwyHnGuSU0cv7IEMZF9+SBECDkFCajIQT2XsMEK
# O1bhDFSMTjTP+Jzjf72kojysNVTQOhLzbzS4Vv2ur7ZAKiTCweKLD9ve4kkXpBgL
# fCtzjmpMpVdCQeRoH8S5hKWCn8fr3gkn85oAxor4+RhxTnFlfmF4pJvLKBAcsTaA
# gTM4RHN9Fmd3ZoiBOBF1E6GGK+w4m5DRL+Hs8cduw4GaRb2DloejqlhnmvaQ4Oeo
# 0Rs3v3qQp2fn2Ux/q/wllt1dvkA7QCEmmeSlCajORJwtjhcdt6PfE9bpFuBI4Svq
# DCSYOqGoVXmByFW5r6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcyMDI3
# MjhaMC8GCSqGSIb3DQEJBDEiBCDsS6RJC5whsmRcUTDllf+QUn7SeXhBtqHHzwtA
# oRvoLDANBgkqhkiG9w0BAQEFAASCAgB0CJqBweDRrfxVwKYBHkYm653eA/HX4HcM
# MWFysk2cjuHINlIav5Da4b1OvVSDHeRPcQNIi3EZ1E3+0on7kHuMkdrStOknw2hI
# 4PkcH4Vg7TSJmvvuCLfSTnZ2QOplcqcXrblv5Z/T2QVaXJii4YvtPtnwLos9XhGt
# WoqHT8Lhgs80/OzLNJsvhpEHl5AtjPf794FKw7EXhhpbwvmCuv1kMNrGzRJE92qR
# YOUU1o8ltoTMcnJj4DUSo0pABy9v4/vWPLz5fxekHRKHSz77LcGMGaftgNxEtCBg
# QEQw+WgyYUEYDLrh23H0eVbnVBXigmrE93uP4Ib3KPU3Rjl/BIBy/JBYYsr0D/q7
# fXi9hsRLe2xW/Bu1PdcilX8ZTebdMvrByqdSjgRC+1FgAFDnPxC4Wt2XOgpk7TLc
# tDBYeljwvtpHN3gAvhHX26DmuT5xA3Sto6gR+1O9VuhbKTc3d3LTu7yYyvRLq9gL
# QDcIVefy2FTn/ygG61Bbq+RXNSLklg7wnVN0mh1+EVq6t7PW8GHZDKIt+S3yE+bx
# TNbPB3ihfYb4PdOsTyhzyZuCEAoyQqahUzw0ieGbWqAXlsNvu0Fpi7zklqdr3JfX
# iRd5OsKOwuKxje6v2ZY/8kUoSO0tL+5+9IJsYS3b01YBZhht9fL08X6DmK0zR4nU
# IMc76b4Yjg==
# SIG # End signature block
