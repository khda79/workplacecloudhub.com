#Requires -Version 7.5
<#
.SYNOPSIS
    Document model of Smart Intune Assessment & Design: chapters, tables and Excel rows, without any file format.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Decisions.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Facts.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Recommend.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Ooxml.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Questions.psm1') -Scope Local

$script:IadChapters = 'Architecture', 'Governance', 'Enrollment', 'Compliance', 'Configuration', 'EndpointSecurity', 'Updates', 'Apps', 'AppProtection', 'Scripts', 'ConditionalAccess'

function Format-IadLabel {
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][hashtable]$Labels, [Parameter(Mandatory = $true)][string]$Key, [object[]]$Values = @())
    if (-not $Labels.ContainsKey($Key)) { throw (New-IadException -Message "Label missing: $Key") }
    if ($Values.Count -eq 0) { return $Labels[$Key] }
    return [string]::Format([Globalization.CultureInfo]::InvariantCulture, $Labels[$Key], $Values)
}

function Get-IadLocalText {
    # Text written in both languages, or a published name that is the same in both.
    [OutputType([string])]
    param([hashtable]$Labels, [AllowNull()]$Value)
    if ($null -ne $Value -and $Value -isnot [string] -and $Value.PSObject.Properties[$Labels['@language']]) { return [string]$Value.($Labels['@language']) }
    return [string]$Value
}

function Get-IadObjectLabel {
    # Object of a recommendation: its name, several objects, or an object to create.
    [OutputType([string])]
    param([hashtable]$Labels, $Recommendation)
    if ($Recommendation.objectName) { return $Recommendation.objectName }
    if (Get-IadObjectPropertyOrDefault $Recommendation 'grouped' $false) { return (Format-IadLabel $Labels 'severalObjects' @($Recommendation.changes).Count) }
    return $Labels.newObject
}

function Get-IadSourceText {
    # Date of the data, and the tool that read them when it was another one.
    param([Parameter(Mandatory = $true)][hashtable]$Labels, [Parameter(Mandatory = $true)]$Assessment)
    $date = Get-IadDateText $Assessment.collection.createdAt
    $from = Get-IadPropertyText -InputObject $Assessment -Path 'collection.importedFrom'
    if ($from) { return (Format-IadLabel $Labels 'importedFrom' $date, $from) }
    return $date
}

function Get-IadDateText {
    [OutputType([string])]
    param([AllowEmptyString()][AllowNull()][string]$Value)
    if ($Value -and $Value.Length -ge 10) { return $Value.Substring(0, 10) }
    return $Value
}

function New-IadBlockList { return , [Collections.Generic.List[object]]::new() }

function Add-IadHeading {
    param($State, [int]$Level, [string]$Text, [switch]$SamePage)
    $State.Numbers[$Level - 1]++
    for ($i = $Level; $i -lt 3; $i++) { $State.Numbers[$i] = 0 }
    $State.Blocks.Add([pscustomobject]@{ Kind = 'Heading'; Level = $Level; Text = ('{0} {1}' -f ($State.Numbers[0..($Level - 1)] -join '.'), $Text); NewPage = ($Level -eq 1 -and -not $SamePage) })
}

function Add-IadText { param($State, [AllowEmptyString()][string]$Text, [string]$Style = 'Normal') $State.Blocks.Add([pscustomobject]@{ Kind = 'Text'; Style = $Style; Text = $Text }) }

function Add-IadTable {
    # Widths are relative parts of the page width.
    param($State, [string[]]$Columns, [int[]]$Widths, [Parameter(Mandatory = $true)][AllowEmptyCollection()]$Rows)
    $State.Blocks.Add([pscustomobject]@{ Kind = 'Table'; Columns = $Columns; Widths = $Widths; Rows = @($Rows) })
}

function Get-IadRowLabel {
    <#
    .SYNOPSIS
        Name of a setting: published name, else the names of its properties. Resolved is false when a
        part was built from the technical name.
    #>
    param([Parameter(Mandatory = $true)][hashtable]$Labels, [Parameter(Mandatory = $true)]$Row)
    if ($Row.PSObject.Properties['factId'] -and $Row.factId -eq 'noncompliance') { return [pscustomobject]@{ Text = $Labels.noncompliance; Resolved = $true } }
    $resolved = $true
    $parts = [Collections.Generic.List[string]]::new()
    if ($Row.label) { $parts.Add($Row.label); $resolved = [bool]$Row.resolved }
    foreach ($name in @($Row.path)) {
        if (-not $name) { continue }
        if ($name[0] -eq '[') { if ($parts.Count -gt 0) { $parts[$parts.Count - 1] += ' ' + $name.Trim('[', ']') }; continue }
        if ($Labels.ContainsKey("property.$name")) { $parts.Add($Labels["property.$name"]) } else { $parts.Add((ConvertTo-IadReadableName -Name $name)); $resolved = $false }
    }
    return [pscustomobject]@{ Text = ($parts -join ' > '); Resolved = $resolved }
}

function Get-IadValueText {
    [OutputType([string])]
    param([hashtable]$Labels, [AllowEmptyString()][string]$Value)
    if ($Value -ceq 'True') { return $Labels.yes }
    if ($Value -ceq 'False') { return $Labels.no }
    return $Value.Replace('[masked]', $Labels.masked)
}

function Get-IadAssignmentRow {
    param([Parameter(Mandatory = $true)][hashtable]$Labels, $Item)
    $target = switch ($Item.kind) {
        'AllDevices' { $Labels.allDevices }
        'AllUsers' { $Labels.allUsers }
        'Unknown' { $Labels.unknownTarget }
        default { if (-not $Item.groupName) { Format-IadLabel $Labels 'unresolvedGroup' $Item.groupId } elseif ($Item.dynamic) { Format-IadLabel $Labels 'dynamicGroup' $Item.groupName } else { $Item.groupName } }
    }
    $filter = switch ($Item.filterMode) { 'include' { Format-IadLabel $Labels 'filterInclude' $Item.filterName } 'exclude' { Format-IadLabel $Labels 'filterExclude' $Item.filterName } default { '-' } }
    return [pscustomobject]@{ Cells = @($(if ($Item.kind -eq 'ExcludedGroup') { $Labels.excluded } else { $Labels.included }), $target, $filter) }
}

function Get-IadAssignmentText {
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][hashtable]$Labels, [AllowNull()]$Document)
    if ($null -eq $Document -or @($Document.assignments).Count -eq 0) { return $Labels.notAssigned }
    return (@($Document.assignments | ForEach-Object { $cells = (Get-IadAssignmentRow -Labels $Labels -Item $_).Cells; Format-IadLabel $Labels 'pair' $cells[0], ($cells[1] + $(if ($cells[2] -ne '-') { ' (' + $cells[2] + ')' } else { '' })) }) -join '; ')
}

function Get-IadReasonText {
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][hashtable]$Labels, [Parameter(Mandatory = $true)]$Finding)
    return ((@($Finding.reasons | ForEach-Object { $values = @($_.args | ForEach-Object { Get-IadLocalText -Labels $Labels -Value $_ }); if ($_.code -eq 'TypeNotRead') { $values = @($values[0], $Labels['state.' + $values[1]]) }; Format-IadLabel $Labels ('reason.' + $_.code) $values }) | Select-Object -Unique | ForEach-Object { $_.TrimEnd('.') }) -join '. ') + '.'
}

function Get-IadChangeRow {
    <#
    .SYNOPSIS
        Returns the setting, current value and target value of each change of a recommendation.
    #>
    param([Parameter(Mandatory = $true)][hashtable]$Labels, [string]$Language, $Recommendation, $Rule, [AllowNull()]$Document)
    $goal = $Rule.remediation.target.$Language
    $all = @($Recommendation.changes)
    # A cell of Excel holds 32767 characters: the names after the first 40 are counted.
    $limit = 40
    if ((Get-IadObjectPropertyOrDefault $Recommendation 'grouped' $false)) {
        foreach ($change in @($all | Select-Object -First $limit)) { [pscustomobject]@{ Setting = $change.object; Current = $(if ($change.current -and $change.current -ne 'Present') { $change.current } else { Get-IadLocalText -Labels $Labels -Value $change.label }); Target = $goal } }
        if ($all.Count -gt $limit) { [pscustomobject]@{ Setting = (Format-IadLabel $Labels 'moreObjects' ($all.Count - $limit)); Current = ''; Target = $goal } }
        return
    }
    foreach ($change in $all) {
        $label = Get-IadLocalText -Labels $Labels -Value $change.label
        $name = if ($change.subject) { '{0} ({1})' -f $Labels['chapter.Compliance'], $change.subject } else { $label }
        switch ($change.kind) {
            'Assignment' { [pscustomobject]@{ Setting = '{0} - {1}' -f $Labels.assignment, $name; Current = (Get-IadAssignmentText -Labels $Labels -Document $Document); Target = $(if ($change.target) { $Labels.everyone } else { $goal }) } }
            'Missing' { [pscustomobject]@{ Setting = $name; Current = $Labels.absent; Target = $(if ($change.subject -or -not $change.target) { $goal } else { $change.target }) } }
            'Manual' { [pscustomobject]@{ Setting = $Labels.manualLabel; Current = $change.current; Target = $Rule.remediation.target.$Language } }
            default { [pscustomobject]@{ Setting = $name; Current = $(if ($change.current -eq 'Present') { $Labels.present } elseif ($change.current) { Get-IadValueText $Labels $change.current } else { $Labels.notSet }); Target = $(if ($change.target) { Get-IadValueText $Labels $change.target } else { $goal }) } }
        }
    }
}

function Get-IadStateText {
    [OutputType([string])]
    param([hashtable]$Labels, $Coverage)
    $text = $Labels['state.' + $Coverage.state]
    if ($Coverage.damaged -gt 0) { return (Format-IadLabel $Labels 'stateDamaged' $text, $Coverage.damaged) }
    return $text
}

function Copy-IadRankedAssessment {
    # The same assessment, with the priorities chosen by a person and their order.
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet)
    $copy = $Assessment | Select-Object -Property *
    $copy.recommendations = @(Get-IadRankedRecommendation -Assessment $Assessment -DecisionSet $DecisionSet)
    return $copy
}

function Assert-IadTargetReady {
    <#
    .SYNOPSIS
        Refuses the target document while a P1 or P2 recommendation has no valid decision.
    #>
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet)
    $open = @($Assessment.recommendations | Where-Object { $_.priority -in 'P1', 'P2' -and (Get-IadDecisionState -Recommendation $_ -DecisionSet $DecisionSet) -in 'None', 'ToReview' })
    if ($open.Count -gt 0) { throw (New-IadException -Message ("The target document needs a decision for each P1 and P2 recommendation. Missing: {0}. Use -Draft for a draft." -f ($open.recommendationId -join ', '))) }
    $waiting = @(Get-IadUnansweredRecommendation -Assessment $Assessment | Where-Object { $_.priority -in 'P1', 'P2' -and (Get-IadDecisionState -Recommendation $_ -DecisionSet $DecisionSet) -in 'None', 'ToReview' })
    if ($waiting.Count -gt 0) { throw (New-IadException -Message ("The target document needs an answer to the questions about: {0}. See -Action ListQuestions, or use -Draft for a draft." -f (($waiting.ruleId | Select-Object -Unique) -join ', '))) }
}

function New-IadDesignDocument {
    <#
    .SYNOPSIS
        Builds the as-is or the target document. The as-is document holds no finding. The property
        Appendix holds a second document when the appendices are large.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet,
        [Parameter(Mandatory = $true)][ValidateSet('AsIs', 'Target')][string]$Kind,
        [Parameter(Mandatory = $true)][ValidateSet('en', 'fr')][string]$Language, [switch]$Draft,
        # Summary: one line for each object. Standard: the settings. Full: also ids and technical names.
        [ValidateSet('Summary', 'Standard', 'Full')][string]$Detail = 'Standard',
        # Above this number of lines, the appendices become a second document.
        [int]$AppendixLimit = 1000
    )
    $labels = Get-IadLabelSet -Language $Language
    $Assessment = Copy-IadRankedAssessment -Assessment $Assessment -DecisionSet $DecisionSet
    $isTarget = $Kind -eq 'Target'
    if ($isTarget -and -not $Draft) { Assert-IadTargetReady -Assessment $Assessment -DecisionSet $DecisionSet }
    $anonymized = [bool](Get-IadObjectPropertyOrDefault $Assessment 'anonymized' $false)
    $state = [pscustomobject]@{ Blocks = (New-IadBlockList); Numbers = @(0, 0, 0); Anonymized = $anonymized }
    $documents = @($Assessment.configuration)
    $byId = @{}
    $byType = @{}
    foreach ($document in $documents) {
        $byId[$document.typeKey + '|' + $document.id] = $document
        if (-not $byType.ContainsKey($document.typeKey)) { $byType[$document.typeKey] = [Collections.Generic.List[object]]::new() }
        $byType[$document.typeKey].Add($document)
    }
    $title = if ($isTarget) { $labels.targetTitle } else { $labels.asIsTitle }
    $tenant = [string]$Assessment.collection.tenant.displayName
    $marks = @(if ($isTarget -and $Draft) { $labels.draft }; if ($anonymized) { $labels.anonymized }; if ($Assessment.collection.fictitious) { $labels.fictitious })

    $state.Blocks.Add([pscustomobject]@{ Kind = 'Text'; Style = 'Title'; Text = $title })
    Add-IadText $state $labels.subject 'Subtitle'
    if ($marks.Count -gt 0) { Add-IadText $state ($marks -join ' - ') 'Mark' }
    Add-IadTable $state @($labels.item, $labels.value) @(3, 7) @(
        , @($labels.tenant, $tenant)
        , @($labels.environment, [string]$Assessment.collection.tenant.environment)
        , @($labels.collectionDate, (Get-IadSourceText $labels $Assessment))
        , @($labels.documentDate, (Get-Date -Format 'yyyy-MM-dd'))
        , @($labels.versionLabel, [string]$Assessment.toolVersion)
        , @($labels.detailLevel, $labels["detail.$Detail"])
        , @($labels.reviewer, $labels.todo)
        , @($labels.distribution, $labels.todo))
    Add-IadTable $state @($labels.revision, $labels.date, $labels.author, $labels.revisionText) @(2, 2, 3, 5) @(
        , @('1', (Get-Date -Format 'yyyy-MM-dd'), $labels.todo, $labels.firstRevision))
    Add-IadText $state $labels.warranty 'Note'
    $state.Blocks.Add([pscustomobject]@{ Kind = 'Contents'; Text = $labels.contents; Note = $labels.contentsNote })

    Add-IadHeading $state 1 $labels.summary
    Add-IadText $state $(if ($isTarget) { $labels.summaryTarget } else { $labels.summaryAsIs })
    # The types of the Entra option that were not asked are named once, not in every chapter.
    $skipped = @((Get-IadCatalog).types | Where-Object { $type = $_; $type.option -and @($Assessment.coverage | Where-Object { $_.typeKey -ceq $type.key -and $_.state -cnotin 'NotRequested', 'NotInSource', 'Missing' }).Count -eq 0 })
    Add-IadTable $state @($labels.item, $labels.value) @(3, 7) @(Get-IadSummaryRow -Labels $labels -Language $Language -Assessment $Assessment -ByType $byType -SkippedType @($skipped | ForEach-Object key))

    $recommendations = @(if ($isTarget) { $Assessment.recommendations })
    $accepted = @($recommendations | Where-Object { (Get-IadDecisionState -Recommendation $_ -DecisionSet $DecisionSet) -eq 'Accepted' })
    if ($isTarget) { Add-IadRoadmap -State $state -Labels $labels -Language $Language -Assessment $Assessment -DecisionSet $DecisionSet -Accepted $accepted }

    foreach ($chapter in $script:IadChapters) {
        if (@((Get-IadCatalog).types | Where-Object { $_.chapter -ceq $chapter -and $_.key -notin @($skipped | ForEach-Object key) }).Count -eq 0) { continue }
        Add-IadHeading $state 1 $labels["chapter.$chapter"]
        Add-IadText $state $labels["about.chapter.$chapter"]
        $empty = [Collections.Generic.List[string]]::new()
        foreach ($type in @((Get-IadCatalog).types | Where-Object chapter -EQ $chapter)) {
            if ($type.key -in @($skipped | ForEach-Object key)) { continue }
            $row = $Assessment.coverage | Where-Object typeKey -EQ $type.key
            # The unique object of a type, such as the tenant settings, comes before the others.
            $items = @(if ($byType.ContainsKey($type.key)) { $byType[$type.key] | Sort-Object @{ Expression = { -not (Get-IadSingletonId -Type $type -Name $_.name) } }, name })
            if ($items.Count -eq 0 -and $row.state -in 'Read', 'Empty' -and $row.damaged -eq 0) { $empty.Add($type.displayName.$Language); continue }
            Add-IadHeading $state 2 $type.displayName.$Language
            Add-IadText $state $labels['about.type.' + $type.key]
            if ($row.state -notin 'Read', 'Empty') { Add-IadText $state (Format-IadLabel $labels $(if ($items.Count -gt 0) { 'typePartial' } else { 'typeUnavailable' }) $labels['state.' + $row.state]) }
            elseif ($items.Count -eq 0) { Add-IadText $state $labels.nothingRead }
            if ($items.Count -gt 0 -and $type.key -ceq 'License') { Add-IadLicense -State $state -Labels $labels -Items $items; continue }
            if ($items.Count -gt 0 -and (Test-IadNameOnly -Type $type -Items $items)) { Add-IadNameTable -State $state -Labels $labels -Language $Language -Type $type -Items $items -Documents $documents; continue }
            if ($Detail -ceq 'Summary') {
                if ($items.Count -gt 0) {
                    Add-IadTable $state @($labels.object, $labels.platform, $labels.assignment) @(4, 2, 5) @(foreach ($document in $items) { , @($document.name, $(if ($document.platform) { $document.platform } else { '-' }), $(if ($document.assignable) { Get-IadAssignmentText -Labels $labels -Document $document } else { '-' })) })
                }
                continue
            }
            foreach ($document in $items) { Add-IadObject -State $state -Labels $labels -Document $document -Type $type -TypeName $type.displayName.$Language -Full:($Detail -ceq 'Full') }
        }
        if ($empty.Count -gt 0) { Add-IadText $state (Format-IadLabel $labels 'emptyTypes' ($empty -join ', ')) 'Note' }
        $changes = @($accepted | Where-Object domain -EQ $chapter)
        if ($changes.Count -gt 0) {
            Add-IadHeading $state 2 $labels.acceptedChanges
            foreach ($recommendation in $changes) { Add-IadAcceptedChange -State $state -Labels $labels -Language $Language -Assessment $Assessment -DecisionSet $DecisionSet -Recommendation $recommendation -Document $byId[$recommendation.typeKey + '|' + $recommendation.objectId] }
        }
    }

    Add-IadLimit -State $state -Labels $labels -Language $Language -Assessment $Assessment
    if ($skipped.Count -gt 0) { Add-IadText $state (Format-IadLabel $labels 'optionNotRead' (@($skipped | ForEach-Object { $_.displayName.$Language }) -join ', ')) }
    Add-IadToComplete -State $state -Labels $labels -Language $Language -ByType $byType -Detail $Detail
    $start = $state.Blocks.Count
    Add-IadHeading $state 1 $labels.appendices
    Add-IadText $state $labels['about.appendices']
    Add-IadScope -State $state -Labels $labels -Language $Language -Assessment $Assessment -DecisionSet $DecisionSet
    Add-IadHeading $state 2 $labels.assignmentMatrix
    Add-IadText $state $labels['about.assignmentMatrix']
    $matrix = @(foreach ($document in $documents) { foreach ($item in @($document.assignments)) { , (@($document.name) + (Get-IadAssignmentRow -Labels $labels -Item $item).Cells) } })
    if ($matrix.Count -gt 0) { Add-IadTable $state @($labels.object, $labels.assignment, $labels.target, $labels.filter) @(4, 2, 4, 3) $matrix } else { Add-IadText $state $labels.nothingRead }
    Add-IadHeading $state 2 $labels.groups
    Add-IadText $state $labels['about.groups']
    $groups = @(foreach ($item in @(Get-IadTargetUse -Documents $documents -Group)) { , @($(if ($item.Name) { $item.Name } else { Format-IadLabel $labels 'unresolvedGroup' $item.Id }), $labels[$(if ($item.Dynamic) { 'groupDynamic' } else { 'groupAssigned' })], [string]$item.Included, [string]$item.Excluded) })
    if ($groups.Count -gt 0) { Add-IadTable $state @($labels.target, $labels.type, $labels.usedIncluded, $labels.usedExcluded) @(6, 2, 2, 2) $groups } else { Add-IadText $state $labels.nothingRead }
    Add-IadHeading $state 2 $labels.filters
    Add-IadText $state $labels['about.filters']
    $filters = @(foreach ($item in @(Get-IadTargetUse -Documents $documents)) { , @($item.Name, [string]$item.Included, [string]$item.Excluded) })
    if ($filters.Count -gt 0) { Add-IadTable $state @($labels.filter, $labels.usedIncluded, $labels.usedExcluded) @(6, 3, 3) $filters } else { Add-IadText $state $labels.nothingRead }
    Add-IadHeading $state 2 $labels.unassigned
    Add-IadText $state $labels['about.unassigned']
    $unassigned = @($documents | Where-Object { $_.exposure -eq 0 -and $_.assignable })
    if ($unassigned.Count -gt 0) { Add-IadTable $state @($labels.object, $labels.type) @(5, 5) @(foreach ($document in $unassigned) { , @($document.name, ($Assessment.coverage | Where-Object typeKey -EQ $document.typeKey).displayName.$Language) }) } else { Add-IadText $state $labels.nothingRead }
    Add-IadHeading $state 2 $labels.conflicts
    $conflicts = @(Get-IadConflictRow -Labels $labels -Assessment $Assessment)
    if ($conflicts.Count -gt 0) { Add-IadText $state $labels.conflictsNote; Add-IadTable $state @($labels.setting, $labels.result, $labels.certainty, $labels.object) @(32, 15, 12, 41) $conflicts } else { Add-IadText $state $labels.noConflict }
    if ($isTarget) { Add-IadTargetAppendix -State $state -Labels $labels -Language $Language -Assessment $Assessment -DecisionSet $DecisionSet }
    Add-IadHeading $state 2 $labels.glossary
    Add-IadText $state $labels['about.glossary']
    Add-IadTable $state @($labels.term, $labels.value) @(2, 8) @(foreach ($term in @('LLD', 'ASR') + @(if ($isTarget) { 'P1' })) { , @($term, $labels["glossary.$term"]) })

    $blocks = $state.Blocks.ToArray()
    $appendix = $null
    $header = (@($title, $tenant) + $marks) -join ' - '
    $languageCode = if ($Language -eq 'fr') { 'fr-FR' } else { 'en-US' }
    $lines = 0
    for ($i = $start; $i -lt $blocks.Count; $i++) { if ($blocks[$i].Kind -ceq 'Table') { $lines += @($blocks[$i].Rows).Count } }
    if ($lines -gt $AppendixLimit) {
        $front = @([pscustomobject]@{ Kind = 'Text'; Style = 'Title'; Text = "$title - $($labels.appendices)" }, [pscustomobject]@{ Kind = 'Text'; Style = 'Subtitle'; Text = $tenant }) + @(if ($marks.Count -gt 0) { [pscustomobject]@{ Kind = 'Text'; Style = 'Mark'; Text = ($marks -join ' - ') } }) + @([pscustomobject]@{ Kind = 'Contents'; Text = $labels.contents; Note = $labels.contentsNote })
        $appendix = [pscustomobject]@{ Title = "$title - $($labels.appendices) - $tenant"; Header = $header; PageLabel = $labels.page; Todo = $labels.todo; Language = $languageCode; Blocks = @($front + $blocks[$start..($blocks.Count - 1)]); Appendix = $null }
        $blocks = @($blocks[0..$start]) + @([pscustomobject]@{ Kind = 'Text'; Style = 'Normal'; Text = $labels.appendixApart })
    }
    return [pscustomobject]@{ Title = "$title - $tenant"; Header = $header; PageLabel = $labels.page; Todo = $labels.todo; Language = $languageCode; Blocks = $blocks; Appendix = $appendix }
}

function Get-IadSingletonId {
    # Id in the catalog of an object that exists once in every tenant. Its name is the one of the tool, also in an anonymous copy.
    [OutputType([string])]
    param([Parameter(Mandatory = $true)]$Type, [AllowEmptyString()][string]$Name)
    foreach ($endpoint in @($Type.endpoints)) { if ($Name -and (Get-IadPropertyText -InputObject $endpoint -Path 'singleton.displayName') -ceq $Name) { return $endpoint.singleton.id } }
    return ''
}

function Get-IadSettingText {
    # Value of one property of an object, such as prepaidUnits.enabled. Empty when it is absent.
    [OutputType([string])]
    param([Parameter(Mandatory = $true)]$Document, [Parameter(Mandatory = $true)][string]$Path)
    foreach ($row in @($Document.settings)) { if ((@($row.path) -join '.') -ceq $Path) { return [string]$row.value } }
    return ''
}

function Get-IadConnectorText {
    # Facts of a connector: number, first expiry date, states.
    [OutputType([string])]
    param([hashtable]$Labels, [Parameter(Mandatory = $true)][object[]]$Items, [AllowNull()]$Reference)
    $dates = @($Items | ForEach-Object { foreach ($name in 'expirationDateTime', 'tokenExpirationDateTime') { ConvertTo-IadUtcDate -Value (Get-IadSettingText -Document $_ -Path $name) } } | Where-Object { $null -ne $_ } | Sort-Object)
    $parts = [Collections.Generic.List[string]]::new()
    if ($Items.Count -gt 1) { $parts.Add([string]$Items.Count) }
    if ($dates.Count -gt 0) {
        $passed = $null -ne $Reference -and $dates[0] -lt $Reference
        $parts.Add((Format-IadLabel $Labels $(if ($passed) { 'expiryPassed' } else { 'expiry' }) $dates[0].ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)))
    }
    $states = @($Items | ForEach-Object { foreach ($name in 'bindStatus', 'partnerState', 'remoteAssistanceState', 'state') { $value = Get-IadSettingText -Document $_ -Path $name; if ($value) { $key = 'connectorState.' + $value; if ($Labels.ContainsKey($key)) { $Labels[$key] } else { $value }; break } } } | Group-Object | ForEach-Object { if ($Items.Count -gt 1) { '{0} ({1})' -f $_.Name, $_.Count } else { $_.Name } })
    if ($states.Count -gt 0) { $parts.Add($states -join ', ') }
    if ($parts.Count -eq 0) { return $Labels.present }
    return ($parts -join ', ')
}

function Get-IadSummaryRow {
    <#
    .SYNOPSIS
        Facts of the tenant for the summary: objects, platforms, assignments, connectors, types not read.
    #>
    param([hashtable]$Labels, [string]$Language, $Assessment, [hashtable]$ByType, [AllowEmptyCollection()][string[]]$SkippedType)
    $types = @((Get-IadCatalog).types)
    $documents = @($Assessment.configuration)
    $pair = { param($name, $value) Format-IadLabel $Labels 'pair' $name, $value }
    $volumes = @(foreach ($chapter in $script:IadChapters) {
            $count = @($documents | Where-Object chapter -CEQ $chapter).Count
            if ($chapter -cne 'Architecture' -and $count -gt 0) { & $pair $Labels["chapter.$chapter"] $count }
        })
    , @($Labels.objects, $(if ($volumes.Count -gt 0) { $volumes -join "`n" } else { $Labels.nothingRead }))

    $names = @($Assessment.collection.platforms)
    $platforms = $names -join ', '
    $count = @{}
    foreach ($document in $documents) { foreach ($name in @([string]$document.platform -split ', ' | Where-Object { $_ -and $_ -ne '?' })) { $count[$name] = 1 + [int]$count[$name] } }
    $byPlatform = @($count.Keys | Sort-Object | ForEach-Object { & $pair $_ $count[$_] }) -join ', '
    $text = if (-not $platforms) { $Labels.none } elseif ($Assessment.collection.platformsKnown) { $platforms } else { Format-IadLabel $Labels 'platformsDeduced' $platforms }
    , @($Labels.managedPlatforms, ($text + $(if ($byPlatform) { "`n" + (Format-IadLabel $Labels 'objectsByPlatform' $byPlatform) } else { '' })))

    $assignable = @($documents | Where-Object { $_.assignable })
    $assigned = @($assignable | Where-Object { $_.exposure -gt 0 }).Count
    , @($Labels.assignments, (Format-IadLabel $Labels 'assignedCount' $assigned, $assignable.Count, ($assignable.Count - $assigned)))

    $reference = ConvertTo-IadUtcDate -Value $Assessment.collection.createdAt
    $connectors = @($types | Where-Object { $_.chapter -ceq 'Architecture' -and $_.key -cnotin 'TenantSetting', 'AutopilotSync', 'License' })
    $found = @(foreach ($type in $connectors) { if ($ByType.ContainsKey($type.key)) { & $pair $type.displayName.$Language (Get-IadConnectorText -Labels $Labels -Items $ByType[$type.key].ToArray() -Reference $reference) } })
    $absent = @(foreach ($type in $connectors) { $row = $Assessment.coverage | Where-Object typeKey -EQ $type.key; if (-not $ByType.ContainsKey($type.key) -and $row.state -in 'Read', 'Empty' -and $row.damaged -eq 0) { $type.displayName.$Language } })
    , @($Labels.connectors, (@($found + @(if ($absent.Count -gt 0) { & $pair $Labels.absentPlural ($absent -join ', ') }) + @(if ($found.Count + $absent.Count -eq 0) { $Labels.notReadShort })) -join "`n"))

    $missing = @($Assessment.coverage | Where-Object { ($_.state -notin 'Read', 'Empty' -or $_.damaged -gt 0) -and $_.typeKey -cnotin $SkippedType })
    , @($Labels.notReadTitle, $(if ($missing.Count -eq 0) { $Labels.allRead } else { @($missing | Group-Object { Get-IadStateText $Labels $_ } | ForEach-Object { & $pair $_.Name (@($_.Group | ForEach-Object { $_.displayName.$Language }) -join ', ') }) -join "`n" }))
}

function Test-IadNameOnly {
    # A type whose objects hold a name and nothing else: a table says it better than one title for each object.
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)]$Type, [Parameter(Mandatory = $true)][object[]]$Items)
    if ($Type.key -ceq 'ScopeTag') { return $true }
    if ($Type.assignments) { return $false }
    return @($Items | Where-Object { @($_.settings | Where-Object { $null -ne $_ }).Count -gt 0 -or @($_.contents | Where-Object { $null -ne $_ }).Count -gt 0 }).Count -eq 0
}

function Add-IadNameTable {
    param($State, [hashtable]$Labels, [string]$Language, $Type, [object[]]$Items, [object[]]$Documents)
    $isTag = $Type.key -ceq 'ScopeTag'
    $rows = @(foreach ($document in $Items) {
            $last = if ($isTag) {
                $uses = @((Get-IadCatalog).types | ForEach-Object { $key = $_.key; $number = @($Documents | Where-Object { $_.typeKey -ceq $key -and @($_.scopeTags) -ccontains $document.name }).Count; if ($number -gt 0) { '{0} ({1})' -f $_.displayName.$Language, $number } })
                if ($uses.Count -gt 0) { $uses -join ', ' } else { $Labels.noUse }
            }
            elseif (@($document.scopeTags).Count -gt 0) { $document.scopeTags -join ', ' } else { '-' }
            , @($document.name, $(if ($document.description) { $document.description } else { '-' }), $last)
        })
    Add-IadTable $State @($Labels.object, $Labels.descriptionTitle, $(if ($isTag) { $Labels.usedBy } else { $Labels.scopeTags })) @(3, 4, 5) $rows
    if ($isTag) { Add-IadText $State $Labels.scopeTagNote 'Note' }
}

function Add-IadLicense {
    <#
    .SYNOPSIS
        One table of the subscriptions that contain an Intune service plan. The others are counted, and
        the ones whose content is not known are named: nothing is hidden without a word.
    #>
    param($State, [hashtable]$Labels, [object[]]$Items)
    $rows = [Collections.Generic.List[object]]::new()
    $unknown = [Collections.Generic.List[string]]::new()
    $others = 0
    foreach ($document in $Items) {
        $plan = Get-IadIntunePlan -SkuPartNumber $document.name -ServicePlanId (Get-IadObjectPropertyOrDefault $document 'servicePlans' $null)
        if (-not $plan.Known) { $unknown.Add($document.name); continue }
        if ($plan.Plans.Count -eq 0) { $others++; continue }
        $values = @(foreach ($path in 'prepaidUnits.enabled', 'consumedUnits', 'capabilityStatus') { $value = Get-IadSettingText -Document $document -Path $path; if ($value) { $value } else { '-' } })
        $rows.Add(@($(if ($plan.Name -ceq $document.name) { $plan.Name } else { '{0} ({1})' -f $plan.Name, $document.name }), ($plan.Plans -join ', ')) + $values)
    }
    if ($rows.Count -gt 0) { Add-IadTable $State @($Labels.license, $Labels.intunePlans, $Labels.licensesOwned, $Labels.licensesUsed, $Labels.state) @(34, 30, 12, 12, 12) $rows.ToArray() } else { Add-IadText $State $Labels.noIntuneLicense }
    if ($others -gt 0) { Add-IadText $State (Format-IadLabel $Labels 'otherLicenses' $others) 'Note' }
    if ($unknown.Count -gt 0) { Add-IadText $State (Format-IadLabel $Labels 'unknownLicenses' ($unknown -join ', ')) 'Note' }
}

function Add-IadToComplete {
    # Everything a person must write about the objects, in one place.
    param($State, [hashtable]$Labels, [string]$Language, [hashtable]$ByType, [string]$Detail)
    $rows = @(foreach ($type in (Get-IadCatalog).types) {
            if (-not $type.assignments -or -not $ByType.ContainsKey($type.key)) { continue }
            if ($Detail -ceq 'Summary') { , @($Labels.everyObject, $type.displayName.$Language, $Labels.todo); continue }
            foreach ($document in @($ByType[$type.key] | Sort-Object name)) { , @($document.name, $type.displayName.$Language, $Labels.todo) }
        })
    if ($rows.Count -eq 0) { return }
    Add-IadHeading $State 1 $Labels.toComplete
    Add-IadText $State $Labels.toCompleteNote
    Add-IadTable $State @($Labels.object, $Labels.type, $Labels.designIntent) @(4, 3, 4) $rows
}

function Add-IadScope {
    # First appendices: where the data come from, what was read, the answers given in the tool.
    param($State, [hashtable]$Labels, [string]$Language, $Assessment, $DecisionSet)
    Add-IadHeading $State 2 $Labels.scope
    Add-IadText $State $Labels.scopeNote
    $platforms = @($Assessment.collection.platforms) -join ', '
    Add-IadTable $State @($Labels.item, $Labels.value) @(3, 7) @(
        , @($Labels.collectionId, $Assessment.collection.id)
        , @($Labels.assessmentId, $Assessment.assessmentId)
        , @($Labels.ruleSet, $Assessment.ruleSet.version)
        , @($Labels.managedPlatforms, $(if ($Assessment.collection.platformsKnown) { $platforms } else { Format-IadLabel $Labels 'platformsDeduced' $platforms })))
    Add-IadHeading $State 2 $Labels.typeState
    Add-IadText $State $Labels['about.typeState']
    Add-IadTable $State @($Labels.type, $Labels.state, $Labels.objects) @(6, 4, 2) @(foreach ($row in $Assessment.coverage) { , @($row.displayName.$Language, (Get-IadStateText $Labels $row), [string]$row.count) })
    $answers = @(Get-IadAnswerRow -Labels $Labels -Assessment $Assessment -DecisionSet $DecisionSet)
    if ($answers.Count -gt 0) { Add-IadHeading $State 2 $Labels.answers; Add-IadText $State $Labels.answersNote; Add-IadTable $State @($Labels.question, $Labels.answer, $Labels.product, $Labels.author, $Labels.date) @(27, 35, 15, 12, 11) $answers }
}

function Get-IadTargetUse {
    # Groups or filters used by the assignments, with the number of objects.
    param([AllowEmptyCollection()][object[]]$Documents, [switch]$Group)
    $found = @{}
    foreach ($document in $Documents) {
        foreach ($item in @($document.assignments)) {
            $name = if ($Group) { $item.groupName } else { $item.filterName }
            $id = if ($Group) { $item.groupId } else { $item.filterName }
            if (-not $id) { continue }
            if (-not $found.ContainsKey($id)) { $found[$id] = [pscustomobject]@{ Name = $name; Id = $id; Dynamic = [bool]$item.dynamic; Included = 0; Excluded = 0 } }
            if ($(if ($Group) { $item.kind -ceq 'ExcludedGroup' } else { $item.filterMode -eq 'exclude' })) { $found[$id].Excluded++ } else { $found[$id].Included++ }
        }
    }
    return @($found.Values | Sort-Object Name, Id)
}

function Get-IadConflictRow {
    param([hashtable]$Labels, $Assessment)
    foreach ($conflict in @($Assessment.conflicts | Sort-Object kind, @{ Expression = 'certain'; Descending = $true })) {
        , @((Get-IadRowLabel -Labels $Labels -Row $conflict).Text, $Labels['conflict.' + $conflict.kind], $(if ($conflict.certain) { $Labels.certain } else { $Labels.possible }), (@($conflict.objects | ForEach-Object { Format-IadLabel $Labels 'pair' $_.name, (Get-IadValueText $Labels $_.value) }) -join "`n"))
    }
}

function Add-IadObject {
    param($State, [hashtable]$Labels, $Document, $Type, [string]$TypeName, [switch]$Full)
    Add-IadHeading $State 3 $Document.name
    Add-IadText $State (Format-IadLabel $Labels 'typeLine' $TypeName, $(if ($Document.platform) { $Document.platform } else { '-' }), $(if (@($Document.scopeTags).Count -gt 0) { $Document.scopeTags -join ', ' } else { '-' })) 'Meta'
    if ($Full) { Add-IadText $State ('Id: ' + $Document.id) 'Meta' }
    # What the tool can say: the role of an object that is the same in every tenant. The purpose of an
    # object of the organization comes from its own description, never from its name.
    $singleton = Get-IadSingletonId -Type $Type -Name $Document.name
    $about = 'about.object.' + $(if ($singleton) { $singleton } else { $Type.key })
    if ($Labels.ContainsKey($about)) { Add-IadText $State $Labels[$about] }
    if ($Document.description) { Add-IadText $State (Format-IadLabel $Labels 'description' $Document.description) }
    elseif (-not $Labels.ContainsKey($about) -and -not $State.Anonymized -and $Type.chapter -cne 'Architecture' -and -not $Type.option) { Add-IadText $State (Format-IadLabel $Labels 'description' $Labels.noDescription) }
    $rows = [Collections.Generic.List[object]]::new()
    # Graph can give one setting under its old and its new name: the same line is written once.
    $written = [Collections.Generic.HashSet[string]]::new()
    foreach ($setting in @($Document.settings)) {
        $name = Get-IadRowLabel -Labels $Labels -Row $setting
        $cells = @(($name.Text + $(if (-not $name.Resolved) { ' *' })), (Get-IadValueText $Labels $setting.value))
        if ($written.Add($cells -join "`n")) { if ($Full) { $technical = ([string](Get-IadObjectPropertyOrDefault $setting 'key' '') -split '\|')[-1]; $cells += $(if ($technical) { $technical } else { @($setting.path) -join '.' }) }; $rows.Add($cells) }
    }
    foreach ($content in @($Document.contents)) {
        $name = Get-IadRowLabel -Labels $Labels -Row ([pscustomobject]@{ label = ''; path = @(($content.path -split '\.' | Select-Object -Last 1)); resolved = $false })
        $rows.Add(@($name.Text, (Format-IadLabel $Labels 'contentLine' $Labels.scriptMasked, $content.size, $content.sha256)))
    }
    if ($rows.Count -gt 0) { if ($Full) { Add-IadTable $State @($Labels.setting, $Labels.value, $Labels.technicalName) @(4, 3, 4) $rows.ToArray() } else { Add-IadTable $State @($Labels.setting, $Labels.value) @(6, 4) $rows.ToArray() } }
    if (-not $Document.assignable) { return }
    if (@($Document.assignments).Count -gt 0) { Add-IadTable $State @($Labels.assignment, $Labels.target, $Labels.filter) @(2, 5, 3) @(foreach ($item in $Document.assignments) { , (Get-IadAssignmentRow -Labels $Labels -Item $item).Cells }) }
    else { Add-IadText $State (Format-IadLabel $Labels 'pair' $Labels.assignment, $Labels.notAssigned) }
}

function Add-IadRoadmap {
    param($State, [hashtable]$Labels, [string]$Language, $Assessment, $DecisionSet, [AllowEmptyCollection()][object[]]$Accepted)
    Add-IadHeading $State 1 $Labels.decisions -SamePage
    Add-IadText $State $Labels.decisionsNote
    $states = @($Assessment.recommendations | ForEach-Object { Get-IadDecisionState -Recommendation $_ -DecisionSet $DecisionSet })
    Add-IadTable $State @($Labels.decision, $Labels.count) @(7, 3) @(foreach ($name in 'Accepted', 'Rejected', 'Deferred', 'None', 'ToReview', 'Excepted') { , @($Labels["decision.$name"], [string]@($states | Where-Object { $_ -eq $name }).Count) })
    Add-IadHeading $State 2 $Labels.score
    Add-IadText $State $Labels.scoreNote
    Add-IadTable $State @($Labels.domain, $Labels.score, $Labels.scoreOpen, $Labels.scoreRules) @(3, 2, 2, 6) @(Get-IadScoreRow -Labels $Labels -Assessment $Assessment -DecisionSet $DecisionSet)
    Add-IadHeading $State 2 $Labels.roadmap
    if ($Accepted.Count -eq 0) { Add-IadText $State $Labels.noAccepted; return }
    Add-IadTable $State @($Labels.order, $Labels.priority, $Labels.recommendation, $Labels.object, $Labels.effort, $Labels.dueDate) @(8, 11, 33, 24, 9, 15) @(foreach ($recommendation in $Accepted) {
            $rule = $Assessment.rules | Where-Object id -EQ $recommendation.ruleId
            $due = (Get-IadDecision -Recommendation $recommendation -DecisionSet $DecisionSet).dueDate
            , @([string]$recommendation.order, $recommendation.priority, $rule.remediation.action.$Language, (Get-IadObjectLabel $Labels $recommendation), $recommendation.effort, $(if ($due) { $due } else { $Labels.todo }))
        })
    Add-IadText $State $Labels.effortNote 'Note'
}

function Add-IadAcceptedChange {
    param($State, [hashtable]$Labels, [string]$Language, $Assessment, $DecisionSet, $Recommendation, [AllowNull()]$Document)
    $rule = $Assessment.rules | Where-Object id -EQ $Recommendation.ruleId
    $decision = Get-IadDecision -Recommendation $Recommendation -DecisionSet $DecisionSet
    Add-IadHeading $State 3 (Get-IadObjectLabel $Labels $Recommendation)
    Add-IadText $State $rule.remediation.action.$Language 'Meta'
    Add-IadTable $State @($Labels.setting, $Labels.current, $Labels.targetValue, $Labels.priority, $Labels.justification) @(24, 24, 24, 11, 17) @(foreach ($row in @(Get-IadChangeRow -Labels $Labels -Language $Language -Recommendation $Recommendation -Rule $rule -Document $Document)) { , @($row.Setting, $row.Current, $row.Target, $Recommendation.priority, $rule.id) })
    Add-IadText $State $rule.rationale.$Language
    Add-IadText $State (Format-IadLabel $Labels 'decisionLine' $Labels['decision.Accepted'], (Get-IadDateText $decision.decidedAt), $decision.author, $(if ($decision.owner) { $decision.owner } else { $Labels.todo }), $(if ($decision.dueDate) { $decision.dueDate } else { $Labels.todo }))
    if ($decision.reason) { Add-IadText $State (Format-IadLabel $Labels 'reasonLine' $decision.reason) }
    if ($null -ne $Recommendation.priorityChoice) { Add-IadText $State (Get-IadPriorityText -Labels $Labels -Recommendation $Recommendation) }
    Add-IadText $State (Format-IadLabel $Labels 'portalLine' $rule.remediation.portalPath)
    Add-IadText $State $Labels.stepsTitle 'Meta'
    $number = 0
    foreach ($step in @($rule.remediation.steps.$Language)) { $number++; Add-IadText $State ('{0}. {1}' -f $number, $step) 'Step' }
    foreach ($name in 'risk', 'pilot', 'rollback') { Add-IadText $State (Format-IadLabel $Labels ($name + 'Line') $rule.remediation.$name.$Language) }
}

function Get-IadPriorityText {
    # Who changed the calculated priority, and why. Empty when nobody did.
    [OutputType([string])]
    param([hashtable]$Labels, $Recommendation)
    if ($null -eq $Recommendation.priorityChoice) { return '' }
    return (Format-IadLabel $Labels 'priorityLine' $Recommendation.priority, $Recommendation.calculatedPriority, $Recommendation.priorityChoice.author, $Recommendation.priorityChoice.reason)
}

function Add-IadLimit {
    param($State, [hashtable]$Labels, [string]$Language, $Assessment)
    Add-IadHeading $State 1 $Labels.limits
    Add-IadText $State $Labels.limitsIntro
    $missing = @($Assessment.coverage | Where-Object { $_.state -notin 'Read', 'Empty' -or $_.damaged -gt 0 })
    Add-IadHeading $State 2 $Labels.notReadTitle
    if ($missing.Count -gt 0) { Add-IadText $State $Labels['about.notRead'] }
    if ($missing.Count -gt 0) { Add-IadTable $State @($Labels.type, $Labels.state) @(6, 4) @(foreach ($row in $missing) { , @($row.displayName.$Language, (Get-IadStateText $Labels $row)) }) } else { Add-IadText $State $Labels.allRead }
    Add-IadHeading $State 2 $Labels.problems
    Add-IadText $State $Labels['about.problems']
    $problems = @($Assessment.problems)
    if ($problems.Count -gt 0) { Add-IadTable $State @($Labels.problem, $Labels.type, $Labels.object, $Labels.detail) @(3, 3, 3, 3) @(foreach ($row in $problems) { , @($Labels['problem.' + $row.code], $row.typeKey, $row.name, $row.detail) }) } else { Add-IadText $State $Labels.noProblem }
    Add-IadHeading $State 2 $Labels.labels
    $settings = @($Assessment.configuration | ForEach-Object { $_.settings } | Where-Object { $null -ne $_ -and $_.factId -ne 'noncompliance' })
    $resolved = @($settings | Where-Object { (Get-IadRowLabel -Labels $Labels -Row $_).Resolved }).Count
    Add-IadText $State (Format-IadLabel $Labels 'labelsNote' $resolved, $settings.Count, $(if ($settings.Count -gt 0) { [Math]::Floor(100 * $resolved / $settings.Count) } else { 0 }))
}

function Add-IadTargetAppendix {
    param($State, [hashtable]$Labels, [string]$Language, $Assessment, $DecisionSet)
    Add-IadHeading $State 2 $Labels.notAccepted
    Add-IadText $State $Labels['about.notAccepted']
    $rows = @(foreach ($recommendation in $Assessment.recommendations) {
            $name = Get-IadDecisionState -Recommendation $recommendation -DecisionSet $DecisionSet
            if ($name -eq 'Accepted') { continue }
            $decision = Get-IadDecision -Recommendation $recommendation -DecisionSet $DecisionSet
            , @($recommendation.priority, ($Assessment.rules | Where-Object id -EQ $recommendation.ruleId).remediation.action.$Language, (Get-IadObjectLabel $Labels $recommendation), $Labels["decision.$name"], $(if ($null -ne $decision) { $decision.reason } else { '' }))
        })
    if ($rows.Count -gt 0) { Add-IadTable $State @($Labels.priority, $Labels.recommendation, $Labels.object, $Labels.decision, $Labels.reason) @(11, 32, 24, 15, 18) $rows } else { Add-IadText $State $Labels.nothingRead }
    Add-IadHeading $State 2 $Labels.exceptions
    Add-IadText $State $Labels['about.exceptions']
    $exceptions = @(Get-IadExceptionRow -Labels $Labels -DecisionSet $DecisionSet)
    if ($exceptions.Count -gt 0) { Add-IadTable $State @($Labels.rule, $Labels.object, $Labels.reason, $Labels.author, $Labels.expiresOn, $Labels.state) @(13, 24, 28, 12, 12, 11) $exceptions } else { Add-IadText $State $Labels.noException }
    Add-IadHeading $State 2 $Labels.ruleSources
    Add-IadText $State $Labels['about.ruleSources']
    Add-IadTable $State @($Labels.rule, $Labels.result, $Labels.reason, $Labels.source, $Labels.checkedOn) @(13, 14, 33, 27, 13) @(foreach ($rule in $Assessment.rules) {
            $finding = $Assessment.findings | Where-Object ruleId -EQ $rule.id
            , @(('{0} {1}' -f $rule.id, $rule.version), $Labels['result.' + $finding.result], ((Get-IadReasonText -Labels $Labels -Finding $finding) + $(if (Get-IadPropertyText -InputObject $rule -Path 'thresholdOrigin') { ' ' + $Labels.thresholdField } else { '' })), $rule.source.url, (Get-IadSourceDate -Labels $Labels -Rule $rule))
        })
}

function Get-IadExceptionRow {
    param([hashtable]$Labels, $DecisionSet)
    $today = Get-Date -Format 'yyyy-MM-dd'
    foreach ($entry in @(Get-IadObjectPropertyOrDefault $DecisionSet 'exceptions' @())) {
        , @($entry.ruleId, $(if ($entry.objectName) { $entry.objectName } elseif ($entry.recommendationId) { $entry.recommendationId } else { $Labels.everyObject }), $entry.reason, $entry.author, $entry.expiresOn, $(if ([string]::CompareOrdinal($entry.expiresOn, $today) -ge 0) { $Labels.valid } else { $Labels.expired }))
    }
}

function Get-IadAnswerRow {
    param([hashtable]$Labels, $Assessment, $DecisionSet)
    foreach ($item in @(Get-IadQuestion -Assessment $Assessment -DecisionSet $DecisionSet)) {
        if ($null -eq $item.Option) { , @((Get-IadLocalText $Labels $item.Question.text), $Labels.notAnswered, '', '', ''); continue }
        , @((Get-IadLocalText $Labels $item.Question.text), (Get-IadLocalText $Labels $item.Option.label), $item.Answer.product, $item.Answer.author, (Get-IadDateText $item.Answer.answeredAt))
    }
}

function Get-IadScoreRow {
    # The rules that do not come from Microsoft have their own line: they never change the score.
    param([hashtable]$Labels, $Assessment, $DecisionSet)
    $format = {
        param($name, $row)
        , @($name, $(if ($null -eq $row.score) { $Labels.scoreMissing } else { "$($row.score) %" }), "$($row.notEvaluatedPercent) %", (Format-IadLabel $Labels 'scoreCount' $row.evaluated, $row.notEvaluated, $row.notApplicable, $row.excepted, $row.manual))
    }
    foreach ($row in @(Get-IadScore -Assessment $Assessment -DecisionSet $DecisionSet)) { & $format $(if ($row.domain) { $Labels['chapter.' + $row.domain] } else { $Labels.scoreAll }) $row }
    if (@($Assessment.rules | Where-Object origin -CEQ 'Field').Count -gt 0) { & $format $Labels.scoreField @(Get-IadScore -Assessment $Assessment -DecisionSet $DecisionSet -Origin 'Field')[0] }
}

function Get-IadSourceDate {
    [OutputType([string])]
    param([hashtable]$Labels, $Rule)
    $checked = [datetime]::ParseExact($Rule.source.checkedOn, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
    if (((Get-Date) - $checked).TotalDays -gt 180) { return (Format-IadLabel $Labels 'sourceOld' $Rule.source.checkedOn) }
    return $Rule.source.checkedOn
}

function New-IadChangeWorkbook {
    <#
    .SYNOPSIS
        Builds the sheets of the Excel file: changes, coverage, exceptions, answers, about.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][ValidateSet('en', 'fr')][string]$Language)
    $labels = Get-IadLabelSet -Language $Language
    $Assessment = Copy-IadRankedAssessment -Assessment $Assessment -DecisionSet $DecisionSet
    $byId = @{}
    foreach ($document in @($Assessment.configuration)) { $byId[$document.typeKey + '|' + $document.id] = $document }
    $rows = @(foreach ($recommendation in @($Assessment.recommendations)) {
            $rule = $Assessment.rules | Where-Object id -EQ $recommendation.ruleId
            $finding = $Assessment.findings | Where-Object ruleId -EQ $recommendation.ruleId
            $document = $byId[$recommendation.typeKey + '|' + $recommendation.objectId]
            $changes = @(Get-IadChangeRow -Labels $labels -Language $Language -Recommendation $recommendation -Rule $rule -Document $document)
            $decision = Get-IadDecision -Recommendation $recommendation -DecisionSet $DecisionSet
            , @(
                $recommendation.order.ToString("000"), $recommendation.recommendationId, $recommendation.priority, $(if ($recommendation.quickWin) { $labels.quickWin } else { $labels.project }),
                $labels['chapter.' + $recommendation.domain], ($recommendation.platforms -join ', '), $rule.remediation.action.$Language, $labels['result.' + $recommendation.result], (Get-IadReasonText -Labels $labels -Finding $finding),
                (Get-IadObjectLabel $labels $recommendation),
                (@($changes | ForEach-Object { Format-IadLabel $labels 'pair' $_.Setting, $_.Current }) -join "`n"), (@($changes | ForEach-Object { Format-IadLabel $labels 'pair' $_.Setting, $_.Target }) -join "`n"),
                $(if ($null -ne $document) { Get-IadAssignmentText -Labels $labels -Document $document } else { '' }), $recommendation.effort, $rule.remediation.risk.$Language, $labels['level.' + $recommendation.userImpact],
                $(if (@($rule.remediation.dependsOn).Count -gt 0) { $rule.remediation.dependsOn -join ', ' } else { $labels.none }),
                $labels['decision.' + (Get-IadDecisionState -Recommendation $recommendation -DecisionSet $DecisionSet)],
                $(if ($null -ne $decision) { $decision.reason } else { '' }), $(if ($null -ne $decision) { $decision.owner } else { '' }), $(if ($null -ne $decision) { $decision.dueDate } else { '' }), $rule.origin, $rule.source.url, $recommendation.calculatedPriority, (Get-IadPriorityText -Labels $labels -Recommendation $recommendation))
        })
    $columns = $labels.order, 'Id', $labels.priority, $labels.type, $labels.domain, $labels.platform, $labels.recommendation, $labels.result, $labels.finding, $labels.object, $labels.current, $labels.targetValue, $labels.assignment, $labels.effort, $labels.risk, $labels.userImpact, $labels.dependencies, $labels.decision, $labels.reason, $labels.owner, $labels.dueDate, $labels.origin, $labels.source, $labels.calculatedPriority, $labels.priorityReason
    $about = @(
        , @($labels.tenant, [string]$Assessment.collection.tenant.displayName)
        , @($labels.collectionDate, (Get-IadSourceText $labels $Assessment))
        , @($labels.assessmentId, $Assessment.assessmentId)
        , @($labels.versionLabel, $Assessment.toolVersion)
        , @($labels.ruleSet, $Assessment.ruleSet.version)
        , @($labels.fictitious, [string]$Assessment.collection.fictitious)
        , @($labels.effort, $labels.effortNote)
        , @($labels.changesTitle, $labels.warranty)
        , @((Get-IadCopyright), (Get-IadSite).Url))
    $exceptions = @(Get-IadExceptionRow -Labels $labels -DecisionSet $DecisionSet)
    return @(
        [pscustomobject]@{ Name = $labels['xl.changes']; Note = $labels['xl.note']; Columns = $columns; Widths = @(8, 17, 10, 14, 24, 14, 38, 18, 48, 30, 48, 48, 40, 8, 44, 12, 16, 22, 30, 20, 13, 12, 60, 14, 50); Rows = $rows; Highlight = 2
            Lists = @{ 2 = @('P1', 'P2', 'P3', 'P4'); 17 = @('Accepted', 'Rejected', 'Deferred', 'None', 'ToReview', 'Excepted' | ForEach-Object { $labels["decision.$_"] }) }
        }
        [pscustomobject]@{ Name = $labels['xl.coverage']; Note = $labels.limitsIntro; Columns = @($labels.type, $labels.state, $labels.objects, $labels.permission); Widths = @(60, 34, 10, 46); Lists = @{}; Highlight = -1
            Rows = @(foreach ($row in $Assessment.coverage) { , @($row.displayName.$Language, (Get-IadStateText $labels $row), [string]$row.count, $row.permission) })
        }
        [pscustomobject]@{ Name = $labels['xl.conflicts']; Note = $labels.conflictsNote; Columns = @($labels.setting, $labels.result, $labels.certainty, $labels.object); Widths = @(60, 20, 14, 80); Lists = @{}; Highlight = -1; Rows = @(Get-IadConflictRow -Labels $labels -Assessment $Assessment) }
        [pscustomobject]@{ Name = $labels['xl.score']; Note = $labels.scoreNote; Columns = @($labels.domain, $labels.score, $labels.scoreOpen, $labels.scoreRules); Widths = @(44, 22, 18, 70); Lists = @{}; Highlight = -1; Rows = @(Get-IadScoreRow -Labels $labels -Assessment $Assessment -DecisionSet $DecisionSet) }
        [pscustomobject]@{ Name = $labels['xl.exceptions']; Note = $(if ($exceptions.Count -gt 0) { $labels.exceptionsNote } else { $labels.noException }); Columns = @($labels.rule, $labels.object, $labels.reason, $labels.author, $labels.expiresOn, $labels.state); Widths = @(16, 40, 50, 20, 14, 12); Lists = @{}; Highlight = -1; Rows = $exceptions }
        [pscustomobject]@{ Name = $labels['xl.answers']; Note = $labels.answersNote; Columns = @($labels.question, $labels.answer, $labels.product, $labels.author, $labels.date); Widths = @(60, 70, 30, 24, 14); Lists = @{}; Highlight = -1; Rows = @(Get-IadAnswerRow -Labels $labels -Assessment $Assessment -DecisionSet $DecisionSet) }
        [pscustomobject]@{ Name = $labels['xl.about']; Note = $labels['xl.note']; Columns = @($labels.field, $labels.value); Widths = @(32, 110); Lists = @{}; Highlight = -1; Rows = $about; LinkUrl = (Get-IadSite).Url }
    )
}

function Get-IadChapter { return $script:IadChapters }

Export-ModuleMember -Function 'New-IadDesignDocument', 'New-IadChangeWorkbook', 'Get-IadReasonText', 'Get-IadRowLabel', 'Get-IadValueText', 'Get-IadChapter', 'Get-IadChangeRow', 'Get-IadObjectLabel', 'Get-IadLocalText', 'Get-IadScoreRow', 'Get-IadAssignmentRow'

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDGuItDMBtrPMLy
# T/qjIm032yj43ifztRhV8EVjEz8I8aCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIARqNJCd1nxuslE/1OqL8jyOHPJbusnUz0E3S8dLtyMxMA0GCSqG
# SIb3DQEBAQUABIIBgIc4VGa9MmdBL8WeDjoY7VQffWhNlgZt/k0RtKemfJD5Ep1n
# z7h5vVKprHixsDXAlFVC4uIexr65BBPlOBdazeTEr2GUeGTghGA/mdbwXXStofsm
# whTjEcA0is8EJkFCq1ayVEfXgI8RzVWub7bKZZnIsG7KNDJNoByZpRjyUDVv6FKm
# +eQ9m5eQLZovANbhEEsPxDcj5xyq8FsdluhIxY1NJOycxRbG0lYLctu72kg5JdbQ
# 4nE+TEsO6zX7wjvVfLkJiqB3ihHuYooO+AXrQtHSnmqEB1w3xIfkkvRqae4dmLRC
# lQUd9swzx8S2evaElDzWOVp6D4lHMmEVR31nMhS4+g7E8jgo52XgoCFKeZsI7prg
# us7fDbjNyKzLEKiUuFNL5uk34+mwLhF/sMpuboQfqa95GiovcXbQvw3yqAvlLg+R
# cxjqlr+8PkXjwk0HCA+5tvnappsMTEItzfSkaCmvcHjhaKTDL2WveSWJxSsEd9u+
# eCg39nJUUFAAWVU/M6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwOTQ3
# MTVaMC8GCSqGSIb3DQEJBDEiBCDoMWYKjzyZYC+8TRNfI174MpbzdfVOpXI+Izjh
# kxFh9jANBgkqhkiG9w0BAQEFAASCAgCl+u6+/1fJ41tmjeCpJVeounaaGZMF8CvF
# 5N/Fy8HzRXYfkOYWcmtMCcVX0gxIywpddcTM81hNnReu+B/Ed0ljmamFhKofi9oX
# J34MCgHg1e6sY8NoK1C9uSZaDKZaiuJkcA9mAGgk0oJSdKjvRhorD6tPLcEVqa4P
# nSI0H0ThLUlEbcmUeklp5I85SWttw4X3hjLTdIz7vKHJlbsuSkZ85OPZy7fkBZWf
# wsLazk1lYfYXBHZ9b/KULELTt6Mm8vIdi/3Owr2o+NETcg0GhDubaqstrPTlc/eq
# O5EhBlgVBvI2keCSZn1N+5rn95RwDcC1yb2Tus7QQSdDmpKfyWppqIzMI4gRXuKs
# 97r8AIy4AEAGTnuMoUXuzkPn9W8z++WBjetmTLz4rPMW0AQI8Ld8XQGrwvZi23Ui
# 9xYtnbuBTDEYkp8bUxrWxYXgrILXkoxF6FAOHAUiDW3wkE7XXpaoi1wT2hThInDy
# uQV/JC2bLnyWHOgwp7rPYrBLC3r6ciNjtDL1v6OFwC4/Jlv/Wsxwpaw/mhuCpQAH
# SlcrF9XOyt/fqldl/JribLNByAS0lbwb9iMaQEfy1NmgSiKRjlFJ5h6YZHUHPli4
# nutxjvvTEYc6+L4QTc6qRQabdxWTXXYtgN3E5HrKB4Ngvca2Z/QfpUpy15EE6U4P
# LWR14ewIuw==
# SIG # End signature block
