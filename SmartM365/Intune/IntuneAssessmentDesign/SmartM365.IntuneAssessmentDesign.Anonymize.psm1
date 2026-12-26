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
    0.6.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.Catalog.psm1') -Scope Local

# A property whose value can name the organization, even when it is one word.
$script:SensitiveProperty = '(?i)ssid|network|url|uris?$|server|host|address|domain|mail|identifier|name|path|publisher|contact|phone|organi[sz]ation|title|text|subject|message|template|prefix|namespace|command|key|value|token|statement|site|realm|user(?!Type)|proxy|contents?$'
$script:PublicValue = '^(True|False|[Ee]nabled|[Dd]isabled|notConfigured|userDefined|none|-?\d+([.,]\d+)*( ?(%|h|MB|GB))?|\d{4}-\d{2}-\d{2}(T[\d:.]+Z?)?|P(\d+[YMWD])*(T(\d+[HMS])+)?|[a-z]{2}-[A-Za-z]{2}|(#?microsoft\.graph\.)?(com\.(microsoft|apple)\.)[\w.]+|#microsoft\.graph\.\w+|Microsoft( Corporation)?|Windows 1[01], version \w+|\[masked\]|All|None|AllTrusted|Office365|MicrosoftAdminPortals|GuestsOrExternalUsers|AND|OR|MDM|MAM|)$'
$script:CommonWord = 'demo', 'test', 'group', 'groupe', 'company', 'corp', 'limited', 'france', 'intune', 'microsoft', 'tenant', 'windows', 'production', 'default'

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
    if ($Value -cmatch $script:PublicValue) { return $Value }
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
    foreach ($entry in @($set.decisions) + @($set.exceptions) + @($set.priorities)) { foreach ($name in 'author', 'owner') { $value = Get-IadPropertyText -InputObject $entry -Path $name; if ($value) { [void](Get-IadAlias -State $state -Kind 'Person' -Value $value) } } }
    Set-IadAnonymousTerm -State $state -Word $words
    $text = { param($value) ConvertTo-IadAnonymousText -State $state -Text $value }
    $label = { param($value) if ($value -is [string] -and $null -ne $state.WordSearch) { $state.WordSearch.Replace($value, [Text.RegularExpressions.MatchEvaluator] { param($match) $state.Terms[$match.Value] }) } else { $value } }
    $objectName = { param($typeKey, $id, $name) $key = "$typeKey|$id"; if ($objects.ContainsKey($key)) { $objects[$key] } elseif (-not $name -or $fixed.Contains($name) -or $typeKey -ceq 'License') { $name } elseif ($state.Names.ContainsKey($name)) { $state.Names[$name] } else { Get-IadAlias -State $state -Kind $(if ($typeKey) { $typeKey } else { 'Object' }) -Value $name } }
    # A value that a rule compared: one word of the vocabulary of the tool, or a value of the tenant.
    $current = { param($value) if ($value -cmatch '^[A-Za-z]{1,30}( \(L[\d, L]+\))?$' -and -not $state.Names.ContainsKey($value) -and -not $state.Terms.ContainsKey($value)) { $value } else { ConvertTo-IadAnonymousValue -State $state -Value $value } }

    # 2. The tenant and the configuration.
    $copy.collection.tenant.displayName = $tenantAlias
    $copy.collection.tenant.id = ''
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

    # 3. Results, recommendations, conflicts.
    foreach ($finding in @($copy.findings)) {
        foreach ($reason in @($finding.reasons)) { $reason.args = @(@($reason.args) | ForEach-Object { if ($_ -is [string]) { & $text $_ } else { $_ } }) }
        foreach ($part in @($finding.evidence) + @($finding.gaps)) {
            if ($null -eq $part) { continue }
            $part.objectName = & $objectName $part.typeKey $part.objectId $part.objectName
            $part.objectId = ''
            $part.current = & $current $part.current
            $part.label = & $label $part.label
        }
    }
    foreach ($item in @($copy.recommendations)) {
        $item.objectName = & $objectName $item.typeKey $item.objectId $item.objectName
        $item.objectId = if ($item.objectId) { $item.objectName } else { '' }
        foreach ($change in @($item.changes)) {
            if ($null -ne $change.PSObject.Properties['object']) { $change.object = & $objectName $item.typeKey '' $change.object }
            $change.current = & $current $change.current
            $change.label = & $label $change.label
        }
    }
    foreach ($conflict in @($copy.conflicts)) {
        $conflict.label = & $label $conflict.label
        foreach ($item in @($conflict.objects)) { $item.name = & $objectName $item.typeKey '' $item.name; $item.value = & $current $item.value }
    }
    foreach ($problem in @($copy.problems)) { $problem.name = & $objectName $problem.typeKey '' $problem.name; $problem.detail = & $text $problem.detail }

    # 4. Decisions.
    foreach ($entry in @($set.decisions) + @($set.exceptions) + @($set.priorities)) {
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
