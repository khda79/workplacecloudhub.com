#Requires -Version 7.5
<#
.SYNOPSIS
    Copy of an assessment without the names of the organization, for documents that are shared.

.DESCRIPTION
    A value is kept only when it is known to say nothing about the organization: yes or no, a number,
    a version, a date, an option published by Microsoft. Everything else gets an alias. The aliases are
    kept with the decisions of the assessment, never in a document. A name typed in a free text can
    stay: a person must read the documents before they are shared.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.Catalog.psm1') -Scope Local

# A property whose value can name the organization, even when it is one word.
$script:SensitiveProperty = '(?i)owner(?!Type)|developer|notes|information|manufacturer|description|comment|vendor|author|ssid|network|url|uris?$|server|host|address|domain|mail|identifier|name|path|publisher|contact|phone|organi[sz]ation|title|text|subject|message|template|prefix|namespace|command|key|value|token|statement|site|realm|user(?!Type)|proxy|contents?$'
$script:PublicValue = '^(True|False|[Ee]nabled|[Dd]isabled|notConfigured|userDefined|none|-?\d+([.,]\d+)*( ?(%|h|MB|GB))?|\d{4}-\d{2}-\d{2}(T[\d:.]+Z?)?|P(\d+[YMWD])*(T(\d+[HMS])+)?|[a-z]{2}-[A-Za-z]{2}|(#?microsoft\.graph\.)?(com\.(microsoft|apple)\.)[\w.]+|#microsoft\.graph\.\w+|Microsoft( Corporation)?|Windows 1[01], version \w+|\[masked\]|All|None|AllTrusted|Office365|MicrosoftAdminPortals|GuestsOrExternalUsers|AND|OR|MDM|MAM|)$'
# A number can also name something: an address, a phone number, a site.
$script:NumberIsName = '(?i)phone|contact|fax|server|host|address|identifier|ssid|realm|domain|site|(?<!version)name$'
$script:CommonWord = 'demo', 'test', 'group', 'groupe', 'company', 'corp', 'limited', 'france', 'intune', 'microsoft', 'tenant', 'windows', 'production', 'default'

function Test-IadNumberIsName {
    # Address, phone number, or number in a property that names something. A version stays.
    param([Parameter(Mandatory = $true)][string]$Value, [string]$Property = '')
    if ($Value -notmatch '^-?\d[\d.,]*$') { return $false }
    if ($Property -match '(?i)version|build|minimumOs|maximumOs') { return $false }
    return ($Property -match $script:NumberIsName -or $Value -match '^(\d{1,3}\.){3}\d{1,3}$' -or $Value -match '^\d{9,}$' -or $Value -match '^\d+(\.\d+){4,}$')
}

function Get-IadAlias {
    param($State, [Parameter(Mandatory = $true)][string]$Kind, [AllowEmptyString()][AllowNull()][string]$Value, [string]$Id = '')
    if (-not $Value) { return $Value }
    $key = $Kind + '|' + $(if ($Id) { $Id } else { $Value })
    if (-not $State.Aliases.Contains($key)) {
        $State.Count[$Kind] = 1 + [int]$State.Count[$Kind]
        $State.Aliases[$key] = [pscustomobject]@{ kind = $Kind; id = $Id; value = $Value; alias = '{0}-{1:000}' -f $Kind, $State.Count[$Kind] }
        $State.Changed = $true
    }
    return $State.Aliases[$key].alias
}

function Set-IadAnonymousTerm {
    # Names searched in the free texts, the longest first.
    param($State, [AllowEmptyCollection()][string[]]$Word)
    $terms = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $State.Aliases.Values) { if ($entry.kind -ne 'Text' -and $entry.value.Length -ge 4 -and $entry.value -notin $script:CommonWord) { [void]$terms.TryAdd($entry.value, $entry.alias) } }
    foreach ($item in $Word) { [void]$terms.TryAdd($item, (Get-IadAlias -State $State -Kind 'Term' -Value $item)) }
    $State.Terms = $terms
    $build = { param($list) $list = @($list | Sort-Object Length -Descending); if ($list.Count -gt 0) { [regex]::new('(?<![\p{L}\p{N}])(' + (($list | ForEach-Object { [regex]::Escape($_) }) -join '|') + ')(?![\p{L}\p{N}])', 'IgnoreCase, CultureInvariant') } else { $null } }
    $State.Search = & $build $terms.Keys
    # Only the words of the organization are searched in the published names of settings.
    $State.WordSearch = & $build $Word
}

function ConvertTo-IadAnonymousText {
    # Free text: addresses, accounts, ids and paths, then the known names.
    param($State, [AllowEmptyString()][AllowNull()][string]$Text)
    if (-not $Text) { return $Text }
    foreach ($pattern in '(?i)\bhttps?://(?!learn\.microsoft\.com/)[^\s"''<>]+', '(?i)[\w.+-]+@[\w-]+(\.[\w-]+)+', '\\\\[^\s\\]+\\[^\s"]+', '(?i)\b[0-9a-f]{8}-([0-9a-f]{4}-){3}[0-9a-f]{12}\b', '\b(\d{1,3}\.){3}\d{1,3}(/\d{1,2})?\b', '(?i)\b(?!([\w-]+\.)*(microsoft|windows|apple|google|office)\.com\b)([a-z0-9-]+\.)+(com|net|org|eu|fr|be|ch|lu|de|uk|io|local|lan|corp|example)\b') {
        $Text = [regex]::Replace($Text, $pattern, [Text.RegularExpressions.MatchEvaluator] { param($match) Get-IadAlias -State $State -Kind 'Text' -Value $match.Value })
    }
    if ($null -ne $State.Search) { $Text = $State.Search.Replace($Text, [Text.RegularExpressions.MatchEvaluator] { param($match) $State.Terms[$match.Value] }) }
    return $Text
}

function ConvertTo-IadAnonymousValue {
    param($State, [AllowEmptyString()][AllowNull()][string]$Value, [string]$Property = '', [bool]$GraphProperty = $false)
    if (-not $Value -or $State.Public.Contains($Value)) { return $Value }
    if ($State.Names.ContainsKey($Value)) { return $State.Names[$Value] }
    # An id is never an option, even when it starts with a letter.
    if ($Value -match '^\{?[0-9a-f]{8}-([0-9a-f]{4}-){3}[0-9a-f]{12}\}?$') { return (Get-IadAlias -State $State -Kind 'Text' -Value $Value) }
    # Each number of a list is checked: 192.0.2.10,192.0.2.11 is not one number.
    $isName = @($Value -split ',' | Where-Object { $_ -and (Test-IadNumberIsName -Value $_ -Property $Property) }).Count -gt 0
    if ($isName -and -not $Value.Contains(',')) { return (Get-IadAlias -State $State -Kind 'Text' -Value $Value) }
    if (-not $isName -and $Value -cmatch $script:PublicValue) { return $Value }
    foreach ($separator in '; ', ', ', ',') { if ($Value.Contains($separator)) { return (@($Value -split [regex]::Escape($separator) | ForEach-Object { ConvertTo-IadAnonymousValue -State $State -Value $_ -Property $Property -GraphProperty $GraphProperty }) -join $separator) } }
    # One word that starts in lower case is an option of Microsoft Graph, such as whenDeviceLocked.
    if ($GraphProperty -and $Value -cmatch '^[a-z][A-Za-z0-9-]*$' -and $Property -notmatch $script:SensitiveProperty) { return $Value }
    return (Get-IadAlias -State $State -Kind 'Text' -Value $Value)
}

function New-IadAnonymousCopy {
    <#
    .SYNOPSIS
        Returns an anonymous copy of an assessment and of its decisions, and the aliases.
    .PARAMETER Term
        Other words to replace: a brand, a site, a project.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet, [AllowEmptyCollection()][string[]]$Term = @())
    $state = [pscustomobject]@{ Aliases = [ordered]@{}; Count = @{}; Changed = $false; Terms = $null; Search = $null; WordSearch = $null; Names = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal); Public = [Collections.Generic.HashSet[string]]::new() }
    foreach ($entry in @(Get-IadObjectPropertyOrDefault $DecisionSet 'aliases' @())) {
        $state.Aliases[$entry.kind + '|' + $(if ($entry.id) { $entry.id } else { $entry.value })] = $entry
        $state.Count[$entry.kind] = [Math]::Max([int]$state.Count[$entry.kind], [int]($entry.alias -split '-')[-1])
    }
    $rules = $Assessment.rules
    $copy = Copy-IadJsonValue -Value ($Assessment | Select-Object -Property * -ExcludeProperty rules)
    $copy | Add-Member -NotePropertyName rules -NotePropertyValue $rules
    $copy | Add-Member -NotePropertyName anonymized -NotePropertyValue $true -Force
    $set = Copy-IadJsonValue -Value $DecisionSet

    # 1. Every name gets its alias first: one name can be used in another object.
    $tenant = [string]$copy.collection.tenant.displayName
    $words = @(@($tenant -split '[^\p{L}\p{N}]+' | Where-Object { $_.Length -ge 4 -and $_ -notin $script:CommonWord -and $_ -notmatch '^\d+$' }) + @($Term | Where-Object { $_ -and $_.Trim().Length -ge 2 } | ForEach-Object { $_.Trim() }) | Select-Object -Unique)
    $tenantAlias = Get-IadAlias -State $state -Kind 'Tenant' -Value $tenant
    $objects = @{}
    # Fixed names, the same in every tenant: licenses and settings that exist once.
    $fixed = [Collections.Generic.HashSet[string]]::new([string[]](@('Default', 'Microsoft Intune') + @((Get-IadCatalog).types | ForEach-Object { $_.endpoints } | ForEach-Object { Get-IadPropertyText -InputObject $_ -Path 'singleton.displayName' } | Where-Object { $_ })))
    foreach ($document in @($copy.configuration)) {
        $public = -not $document.name -or $fixed.Contains($document.name) -or $document.typeKey -ceq 'License'
        $alias = if ($public) { $document.name } else { Get-IadAlias -State $state -Kind $document.typeKey -Value $document.name -Id $document.id }
        $objects[$document.typeKey + '|' + $document.id] = $alias
        if (-not $public) { [void]$state.Names.TryAdd($document.name, $alias) }
        foreach ($item in @($document.assignments)) { if ($item.groupName) { [void]$state.Names.TryAdd($item.groupName, (Get-IadAlias -State $state -Kind 'Group' -Value $item.groupName)) } }
        foreach ($setting in @($document.settings)) { if ([bool](Get-IadObjectPropertyOrDefault $setting 'choice' $false)) { [void]$state.Public.Add($setting.value) } }
    }
    $answers = @(Get-IadObjectPropertyOrDefault $set 'answers' @())
    foreach ($entry in $answers) { if ($entry.product) { [void](Get-IadAlias -State $state -Kind 'Product' -Value $entry.product) } }
    foreach ($entry in @($set.decisions) + @($set.exceptions) + @($set.priorities) + $answers) { foreach ($name in 'author', 'owner') { $value = Get-IadPropertyText -InputObject $entry -Path $name; if ($value) { [void](Get-IadAlias -State $state -Kind 'Person' -Value $value) } } }
    Set-IadAnonymousTerm -State $state -Word $words
    $text = { param($value) ConvertTo-IadAnonymousText -State $state -Text $value }
    $label = { param($value) if ($value -is [string] -and $null -ne $state.WordSearch) { $state.WordSearch.Replace($value, [Text.RegularExpressions.MatchEvaluator] { param($match) $state.Terms[$match.Value] }) } else { $value } }
    $objectName = { param($typeKey, $id, $name) $key = "$typeKey|$id"; if ($objects.ContainsKey($key)) { $objects[$key] } elseif (-not $name -or $fixed.Contains($name) -or $typeKey -ceq 'License') { $name } elseif ($state.Names.ContainsKey($name)) { $state.Names[$name] } else { Get-IadAlias -State $state -Kind $(if ($typeKey) { $typeKey } else { 'Object' }) -Value $name } }
    # A value that a rule compared stays only when it is a word of the tool: a value of the fact map,
    # a platform, or a form of secret with its lines. Any other word can come from the tenant.
    $facts = @((Get-IadRuleSet).Facts)
    $known = [Collections.Generic.HashSet[string]]::new([string[]]@('Present', 'Windows', 'iOS/iPadOS', 'macOS', 'Android', 'Linux'))
    foreach ($fact in $facts) { foreach ($map in @($fact) + @(Get-IadObjectPropertyOrDefault $fact 'locations' @())) { $values = Get-IadObjectPropertyOrDefault $map 'values' $null; if ($values -is [psobject]) { foreach ($item in $values.PSObject.Properties) { if ($item.Value -is [string]) { [void]$known.Add($item.Value) } } } } }
    # The property of Microsoft Graph that a fact reads. A computed fact, or a fact with several
    # properties, has none: one word is then never taken for an option.
    $toolFact = [Collections.Generic.HashSet[string]]::new()
    $factProperty = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
    foreach ($fact in $facts) {
        $paths = @(@($fact) + @(Get-IadObjectPropertyOrDefault $fact 'locations' @()) | ForEach-Object { Get-IadPropertyText -InputObject $_ -Path 'path' } | Where-Object { $_ } | Select-Object -Unique)
        if ($paths.Count -eq 1 -and -not $paths[0].StartsWith('$')) { $factProperty[$fact.id] = ($paths[0] -replace '\[\]', '' -split '\.')[-1] }
        # The limits of an access policy are words of the tool only.
        elseif ($paths.Count -eq 1 -and $paths[0] -cin '$caDeviceLimits', '$caAppLimits') { [void]$toolFact.Add($fact.id) }
    }
    $factValue = { param($value, $factId) if ($toolFact.Contains([string]$factId)) { $value } elseif ($factId -and $factProperty.ContainsKey($factId)) { & $current $value $factProperty[$factId] $true } else { & $current $value $factId $false } }
    $current = {
        param($value, $property, $graphProperty)
        if (-not $value -or $known.Contains($value) -or $property -clike '*secretIndicator') { return $value }
        ConvertTo-IadAnonymousValue -State $state -Value $value -Property $property -GraphProperty $graphProperty
    }

    # 2. The tenant and the configuration.
    $copy.collection.tenant.displayName = $tenantAlias
    $copy.collection.tenant.id = ''
    Set-IadPlaintextAcceptance -Tenant $copy.collection.tenant -Acceptance $null
    foreach ($document in @($copy.configuration)) {
        $license = $document.typeKey -ceq 'License'
        $document.name = $objects[$document.typeKey + '|' + $document.id]
        # The id is only used to link the objects: the alias does the same work.
        $document.id = $document.name
        $document.description = ''
        $document.scopeTags = @(@($document.scopeTags) | ForEach-Object { & $objectName 'ScopeTag' '' $_ })
        foreach ($setting in @($document.settings)) {
            $path = @($setting.path | Where-Object { $_ -and $_[0] -ne '[' })
            if ($path.Count -gt 0 -and $path[-1] -cin 'roleMembers', 'roleScope') { $setting.label = Get-IadAlias -State $state -Kind 'RoleAssignment' -Value $setting.label }
            else { $setting.label = & $label $setting.label }
            if ($license -or $setting.factId -ceq 'noncompliance' -or [bool](Get-IadObjectPropertyOrDefault $setting 'choice' $false)) { continue }
            $setting.value = ConvertTo-IadAnonymousValue -State $state -Value $setting.value -Property $(if ($path.Count -gt 0) { $path[-1] } else { $setting.label }) -GraphProperty ($path.Count -gt 0)
        }
        foreach ($item in @($document.assignments)) {
            if ($item.groupName) { $item.groupName = $state.Names[$item.groupName] }
            if ($item.groupId) { $item.groupId = if ($item.groupName) { $item.groupName } else { Get-IadAlias -State $state -Kind 'Group' -Value $item.groupId } }
            if ($item.filterName) { $item.filterName = & $objectName 'AssignmentFilter' '' $item.filterName }
        }
        foreach ($content in @($document.contents)) { $content.sha256 = '-' }
    }

    # 3. Results, recommendations, conflicts. What an answer set aside is not in a
    #    document: only what is needed to count it stays.
    if ($copy.PSObject.Properties['withheld']) { $copy.withheld = @($copy.withheld | Select-Object recommendationId, ruleId, priority, evidenceHash, order) }
    foreach ($finding in @($copy.findings)) {
        if ($finding.PSObject.Properties['base']) { $finding.base = [pscustomobject]@{ result = $finding.base.result; reasons = @(); gaps = @() } }
        foreach ($reason in @($finding.reasons)) { $reason.args = @(@($reason.args) | ForEach-Object { if ($_ -is [string]) { & $text $_ } else { $_ } }) }
        foreach ($part in @($finding.evidence) + @($finding.gaps)) {
            if ($null -eq $part) { continue }
            $part.objectName = & $objectName $part.typeKey $part.objectId $part.objectName
            $part.objectId = ''
            $part.current = & $factValue $part.current $part.factId
            $part.label = & $label $part.label
        }
    }
    foreach ($item in @($copy.recommendations)) {
        $item.objectName = & $objectName $item.typeKey $item.objectId $item.objectName
        $item.objectId = if ($item.objectId) { $item.objectName } else { '' }
        foreach ($change in @($item.changes)) {
            if ($null -ne $change.PSObject.Properties['object']) { $change.object = & $objectName $item.typeKey '' $change.object }
            $change.current = & $factValue $change.current $change.factId
            $change.label = & $label $change.label
        }
    }
    foreach ($conflict in @($copy.conflicts)) {
        $path = @($conflict.path | Where-Object { $_ })
        $property = if ($path.Count -gt 0) { $path[-1] } else { $conflict.label }
        $conflict.label = & $label $conflict.label
        foreach ($item in @($conflict.objects)) { $item.name = & $objectName $item.typeKey '' $item.name; $item.value = & $current $item.value $property ($path.Count -gt 0) }
    }
    foreach ($problem in @($copy.problems)) { $problem.name = & $objectName $problem.typeKey '' $problem.name; $problem.detail = & $text $problem.detail }

    # 4. Decisions and answers.
    foreach ($entry in $answers) { if ($entry.product) { $entry.product = Get-IadAlias -State $state -Kind 'Product' -Value $entry.product } }
    foreach ($entry in @($set.decisions) + @($set.exceptions) + @($set.priorities) + $answers) {
        if ($null -eq $entry) { continue }
        foreach ($name in 'author', 'owner') { if (Get-IadPropertyText -InputObject $entry -Path $name) { $entry.$name = Get-IadAlias -State $state -Kind 'Person' -Value $entry.$name } }
        if (Get-IadPropertyText -InputObject $entry -Path 'reason') { $entry.reason = & $text $entry.reason }
        if (Get-IadPropertyText -InputObject $entry -Path 'objectName') { $entry.objectName = & $objectName '' '' $entry.objectName }
        if ($entry.PSObject.Properties['history']) { $entry.history = @() }
    }
    $aliases = @($state.Aliases.Values)
    if ($set.PSObject.Properties['aliases']) { $set.aliases = @() }
    return [pscustomobject]@{ Assessment = $copy; Decisions = $set; Aliases = $aliases; Changed = $state.Changed }
}

function Find-IadRemainingName {
    <#
    .SYNOPSIS
        Names that have an alias and are still in a text. A common word can be found by chance.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Alias, [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Text)
    $found = foreach ($value in @($Alias | ForEach-Object value | Select-Object -Unique)) {
        if ($value.Length -lt 4 -or $value -in $script:CommonWord) { continue }
        # A direct search is much faster than a pattern: a tenant can hold thousands of names.
        $index = $Text.IndexOf($value, [StringComparison]::OrdinalIgnoreCase)
        while ($index -ge 0) {
            $end = $index + $value.Length
            if (($index -eq 0 -or -not ([char]::IsLetterOrDigit($Text[$index - 1]) -or $Text[$index - 1] -eq '.')) -and ($end -ge $Text.Length -or -not [char]::IsLetterOrDigit($Text[$end]))) { $value; break }
            $index = $Text.IndexOf($value, $index + 1, [StringComparison]::OrdinalIgnoreCase)
        }
    }
    return , [string[]]@($found | Select-Object -Unique)
}

Export-ModuleMember -Function 'New-IadAnonymousCopy', 'Find-IadRemainingName'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCtzSunqZgeKVus
# 2xB6TUQD6cgslKED32RFBe9+1AuKoaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIGbHoJKQChMsy35uhapL0UeD14sO0DvjrflJhUpnGMsZMA0GCSqG
# SIb3DQEBAQUABIIBgBnHFULpk+afllikf6JX6Bu9EpeZ9H54Zk5oDrrksa8eM9rq
# ItlLaC3EFRwemBzKnKMwJD+8xiZq0m4cIKR1TZVAjw54UkjcfesD5cvvYddkAoqP
# M0vOMqNgHyY7G2cnxZsQ6hRTl/6Gxbe+xQ9KZY0kE2r9gXCuuBvgtAucr8KC/BQJ
# ZxOCIpLkqpnwTzVwwpdqmiJWq2cE6MXVKCQyUsXQywkO8Qo13PPoLMIqnnZyyIqR
# rSkGbB1k7N963eVtSRH8DJm5K08bDNDCNi61qRGW/B0OsGZAmnU3BD9cxOV6109+
# 39iNOnwInR7kHKtsm8mb+eRMrKeFPSZZL/lSu84ZIhHvXeeKhw47afEOVAvmy81d
# nnFeDL+PxHg7hLDdU3/dqG8LcGQJnLN3UHRVNf7LuYRrWL8JiuO+oKsIXIvfZ52F
# twLZEqRYniGXWj3hUP2JOTtiSSk6UpBDtvFXTTg3C2VDFXYK4zS/3Zwu9JVYUeBo
# oV7Sf3zr2yCiJ5bI2aGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTQ3
# MTVaMC8GCSqGSIb3DQEJBDEiBCB29YSbJlR/SAo9dYuXR5jouijx9dXchIfxM+Kf
# eclyyzANBgkqhkiG9w0BAQEFAASCAgCKv82Ow2LGHi5xs6tXGm96IrdWrIrW8wNX
# /EQIMDZx17nCtRS2juzifxIC7tfvzcygIZJBOPHV7igaBXa5JrTHkFK+dw0OeEh5
# ycpe12bM9u745qMXVTUbkvOXBY8xTpW5CCSzhm/jYc6HjpN2mElA4GQTcOZB6G0D
# ocXKMk6FxLYVtCo0Qm2+rS99twQNoFNco168BiKAMpqoYehSiqIPgD7wuxE8SDwv
# /58dJKl6hG0k6pTBz7W7d7WC7BaiDSUFHB3RinpuZMoQ/wKrolf0+vhh+fRAxaEq
# X1rwKrMMb+9/7tljfoW/WxMTMlfcBmgn7Mgn2PJKP4CvqsissDeqDKibf+rMZDTo
# fjB6+EHM3Rd9yjisExoJGXSjpk6HiAJKqor2jwFdHiSK7HpwY4PEAzX7IboLAcbm
# Yv/hdWvn34pESbqZwY995YWfim2UuQoXKqaL8CMnTnysRWPkV9M7fFv3Hwz1B6Tw
# /ct/6dRAPUCY9pfwL9088H90XHzkeERDz5D2qKy8Vt6vdS2GmAOY4J3Vs/rU5RBH
# FDXfH8jwBSj4GayhGG+nD83nLmzn9iilmQ5l6nRJ/jJbZNs3tEwXOOPaz3+28/PJ
# aUJTD5veDsazYUpYmOKkvKIaF+0dmQbsAiY68uquS+CvRl8iEMaYTfUMOP++soBd
# yUzMRqZbzg==
# SIG # End signature block
