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
    $state = [pscustomobject]@{ Blocks = (New-IadBlockList); Numbers = @(0, 0, 0) }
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
    $marks = @(if ($isTarget -and $Draft) { $labels.draft }; if ([bool](Get-IadObjectPropertyOrDefault $Assessment 'anonymized' $false)) { $labels.anonymized }; if ($Assessment.collection.fictitious) { $labels.fictitious })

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
    $read = @($Assessment.coverage | Where-Object { $_.count -gt 0 -or $_.state -notin 'Read', 'Empty' })
    Add-IadTable $state @($labels.type, $labels.objects, $labels.state) @(5, 2, 3) @(foreach ($row in $read) { , @($row.displayName.$Language, [string]$row.count, (Get-IadStateText $labels $row)) })

    Add-IadHeading $state 1 $labels.scope -SamePage
    Add-IadText $state $labels.scopeNote
    $platforms = @($Assessment.collection.platforms) -join ', '
    Add-IadTable $state @($labels.item, $labels.value) @(3, 7) @(
        , @($labels.collectionId, $Assessment.collection.id)
        , @($labels.assessmentId, $Assessment.assessmentId)
        , @($labels.ruleSet, $Assessment.ruleSet.version)
        , @($labels.managedPlatforms, $(if ($Assessment.collection.platformsKnown) { $platforms } else { Format-IadLabel $labels 'platformsDeduced' $platforms })))

    $recommendations = @(if ($isTarget) { $Assessment.recommendations })
    $accepted = @($recommendations | Where-Object { (Get-IadDecisionState -Recommendation $_ -DecisionSet $DecisionSet) -eq 'Accepted' })
    if ($isTarget) { Add-IadRoadmap -State $state -Labels $labels -Language $Language -Assessment $Assessment -DecisionSet $DecisionSet -Accepted $accepted }

    # The types of the Entra option that were not asked are named once, not in every chapter.
    $skipped = @((Get-IadCatalog).types | Where-Object { $type = $_; $type.option -and @($Assessment.coverage | Where-Object { $_.typeKey -ceq $type.key -and $_.state -cnotin 'NotRequested', 'NotInSource', 'Missing' }).Count -eq 0 })
    foreach ($chapter in $script:IadChapters) {
        if (@((Get-IadCatalog).types | Where-Object { $_.chapter -ceq $chapter -and $_.key -notin @($skipped | ForEach-Object key) }).Count -eq 0) { continue }
        Add-IadHeading $state 1 $labels["chapter.$chapter"]
        $empty = [Collections.Generic.List[string]]::new()
        foreach ($type in @((Get-IadCatalog).types | Where-Object chapter -EQ $chapter)) {
            if ($type.key -in @($skipped | ForEach-Object key)) { continue }
            $row = $Assessment.coverage | Where-Object typeKey -EQ $type.key
            $items = @(if ($byType.ContainsKey($type.key)) { $byType[$type.key] | Sort-Object name })
            if ($items.Count -eq 0 -and $row.state -in 'Read', 'Empty' -and $row.damaged -eq 0) { $empty.Add($type.displayName.$Language); continue }
            Add-IadHeading $state 2 $type.displayName.$Language
            if ($row.state -notin 'Read', 'Empty') { Add-IadText $state (Format-IadLabel $labels $(if ($items.Count -gt 0) { 'typePartial' } else { 'typeUnavailable' }) $labels['state.' + $row.state]) }
            elseif ($items.Count -eq 0) { Add-IadText $state $labels.nothingRead }
            if ($Detail -ceq 'Summary') {
                if ($items.Count -gt 0) {
                    Add-IadTable $state @($labels.object, $labels.platform, $labels.assignment) @(4, 2, 5) @(foreach ($document in $items) { , @($document.name, $(if ($document.platform) { $document.platform } else { '-' }), $(if ($document.assignable) { Get-IadAssignmentText -Labels $labels -Document $document } else { '-' })) })
                    if ($type.assignments) { Add-IadText $state ($labels.designIntent + $labels.todo) }
                }
                continue
            }
            foreach ($document in $items) { Add-IadObject -State $state -Labels $labels -Document $document -TypeName $type.displayName.$Language -Full:($Detail -ceq 'Full') }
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
    $start = $state.Blocks.Count
    Add-IadHeading $state 1 $labels.appendices
    Add-IadHeading $state 2 $labels.assignmentMatrix
    $matrix = @(foreach ($document in $documents) { foreach ($item in @($document.assignments)) { , (@($document.name) + (Get-IadAssignmentRow -Labels $labels -Item $item).Cells) } })
    if ($matrix.Count -gt 0) { Add-IadTable $state @($labels.object, $labels.assignment, $labels.target, $labels.filter) @(4, 2, 4, 3) $matrix } else { Add-IadText $state $labels.nothingRead }
    Add-IadHeading $state 2 $labels.groups
    $groups = @(foreach ($item in @(Get-IadTargetUse -Documents $documents -Group)) { , @($(if ($item.Name) { $item.Name } else { Format-IadLabel $labels 'unresolvedGroup' $item.Id }), $labels[$(if ($item.Dynamic) { 'groupDynamic' } else { 'groupAssigned' })], [string]$item.Included, [string]$item.Excluded) })
    if ($groups.Count -gt 0) { Add-IadTable $state @($labels.target, $labels.type, $labels.usedIncluded, $labels.usedExcluded) @(6, 2, 2, 2) $groups } else { Add-IadText $state $labels.nothingRead }
    Add-IadHeading $state 2 $labels.filters
    $filters = @(foreach ($item in @(Get-IadTargetUse -Documents $documents)) { , @($item.Name, [string]$item.Included, [string]$item.Excluded) })
    if ($filters.Count -gt 0) { Add-IadTable $state @($labels.filter, $labels.usedIncluded, $labels.usedExcluded) @(6, 3, 3) $filters } else { Add-IadText $state $labels.nothingRead }
    Add-IadHeading $state 2 $labels.unassigned
    $unassigned = @($documents | Where-Object { $_.exposure -eq 0 -and $_.assignable })
    if ($unassigned.Count -gt 0) { Add-IadTable $state @($labels.object, $labels.type) @(5, 5) @(foreach ($document in $unassigned) { , @($document.name, ($Assessment.coverage | Where-Object typeKey -EQ $document.typeKey).displayName.$Language) }) } else { Add-IadText $state $labels.nothingRead }
    Add-IadHeading $state 2 $labels.conflicts
    $conflicts = @(Get-IadConflictRow -Labels $labels -Assessment $Assessment)
    if ($conflicts.Count -gt 0) { Add-IadText $state $labels.conflictsNote; Add-IadTable $state @($labels.setting, $labels.result, $labels.certainty, $labels.object) @(32, 15, 12, 41) $conflicts } else { Add-IadText $state $labels.noConflict }
    if ($isTarget) { Add-IadTargetAppendix -State $state -Labels $labels -Language $Language -Assessment $Assessment -DecisionSet $DecisionSet }
    Add-IadHeading $state 2 $labels.glossary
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
    param($State, [hashtable]$Labels, $Document, [string]$TypeName, [switch]$Full)
    Add-IadHeading $State 3 $Document.name
    if ($Document.typeKey -eq 'ScopeTag') { if ($Document.description) { Add-IadText $State (Format-IadLabel $Labels 'description' $Document.description) }; return }
    Add-IadText $State (Format-IadLabel $Labels 'typeLine' $TypeName, $(if ($Document.platform) { $Document.platform } else { '-' }), $(if (@($Document.scopeTags).Count -gt 0) { $Document.scopeTags -join ', ' } else { '-' })) 'Meta'
    if ($Full) { Add-IadText $State ('Id: ' + $Document.id) 'Meta' }
    if ($Document.description) { Add-IadText $State (Format-IadLabel $Labels 'description' $Document.description) }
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
    Add-IadText $State ($Labels.designIntent + $Labels.todo)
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
    Add-IadHeading $State 2 $Labels.typeState
    Add-IadTable $State @($Labels.type, $Labels.state) @(6, 4) @(foreach ($row in $Assessment.coverage) { , @($row.displayName.$Language, (Get-IadStateText $Labels $row)) })
    Add-IadHeading $State 2 $Labels.problems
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
    $rows = @(foreach ($recommendation in $Assessment.recommendations) {
            $name = Get-IadDecisionState -Recommendation $recommendation -DecisionSet $DecisionSet
            if ($name -eq 'Accepted') { continue }
            $decision = Get-IadDecision -Recommendation $recommendation -DecisionSet $DecisionSet
            , @($recommendation.priority, ($Assessment.rules | Where-Object id -EQ $recommendation.ruleId).remediation.action.$Language, (Get-IadObjectLabel $Labels $recommendation), $Labels["decision.$name"], $(if ($null -ne $decision) { $decision.reason } else { '' }))
        })
    if ($rows.Count -gt 0) { Add-IadTable $State @($Labels.priority, $Labels.recommendation, $Labels.object, $Labels.decision, $Labels.reason) @(11, 32, 24, 15, 18) $rows } else { Add-IadText $State $Labels.nothingRead }
    Add-IadHeading $State 2 $Labels.exceptions
    $exceptions = @(Get-IadExceptionRow -Labels $Labels -DecisionSet $DecisionSet)
    if ($exceptions.Count -gt 0) { Add-IadTable $State @($Labels.rule, $Labels.object, $Labels.reason, $Labels.author, $Labels.expiresOn, $Labels.state) @(13, 24, 28, 12, 12, 11) $exceptions } else { Add-IadText $State $Labels.noException }
    Add-IadHeading $State 2 $Labels.ruleSources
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
        Builds the sheets of the Excel file: changes, coverage, exceptions, about.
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
        , @($labels.changesTitle, $labels.warranty))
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
        [pscustomobject]@{ Name = $labels['xl.about']; Note = $labels['xl.note']; Columns = @($labels.field, $labels.value); Widths = @(28, 110); Lists = @{}; Highlight = -1; Rows = $about }
    )
}

function Get-IadChapter { return $script:IadChapters }

Export-ModuleMember -Function 'New-IadDesignDocument', 'New-IadChangeWorkbook', 'Get-IadReasonText', 'Get-IadRowLabel', 'Get-IadValueText', 'Get-IadChapter', 'Get-IadChangeRow', 'Get-IadObjectLabel', 'Get-IadLocalText', 'Get-IadScoreRow', 'Get-IadAssignmentRow'
