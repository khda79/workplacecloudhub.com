#Requires -Version 7.5
<#
.SYNOPSIS
    Document model of Smart Intune Assessment & Design: chapters, tables and Excel rows, without any file format.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Decisions.psm1') -Scope Local

$script:IadChapters = 'Governance', 'Compliance', 'EndpointSecurity', 'Scripts'

function Format-IadLabel {
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][hashtable]$Labels, [Parameter(Mandatory = $true)][string]$Key, [object[]]$Values = @())
    if (-not $Labels.ContainsKey($Key)) { throw (New-IadException -Message "Label missing: $Key") }
    if ($Values.Count -eq 0) { return $Labels[$Key] }
    return [string]::Format([Globalization.CultureInfo]::InvariantCulture, $Labels[$Key], $Values)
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
    return ((@($Finding.reasons | ForEach-Object { $values = @($_.args); if ($_.code -eq 'TypeNotRead') { $values = @($values[0], $Labels['state.' + $values[1]]) }; Format-IadLabel $Labels ('reason.' + $_.code) $values }) | Select-Object -Unique) -join '. ') + '.'
}

function Get-IadChangeRow {
    <#
    .SYNOPSIS
        Returns the setting, current value and target value of each change of a recommendation.
    #>
    param([Parameter(Mandatory = $true)][hashtable]$Labels, [string]$Language, $Recommendation, $Rule, [AllowNull()]$Document)
    foreach ($change in @($Recommendation.changes)) {
        $name = if ($change.subject) { '{0} ({1})' -f $Labels['chapter.Compliance'], $change.subject } else { $change.label }
        switch ($change.kind) {
            'Assignment' { [pscustomobject]@{ Setting = '{0} - {1}' -f $Labels.assignment, $name; Current = (Get-IadAssignmentText -Labels $Labels -Document $Document); Target = $Labels.everyone } }
            'Missing' { [pscustomobject]@{ Setting = $name; Current = $Labels.absent; Target = $(if ($change.subject) { $Rule.remediation.target.$Language } else { $change.target }) } }
            'Manual' { [pscustomobject]@{ Setting = $Labels.manualLabel; Current = $change.current; Target = $Rule.remediation.target.$Language } }
            default { [pscustomobject]@{ Setting = $name; Current = $change.current; Target = $change.target } }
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
        Builds the as-is or the target document. The as-is document holds no finding.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet,
        [Parameter(Mandatory = $true)][ValidateSet('AsIs', 'Target')][string]$Kind,
        [Parameter(Mandatory = $true)][ValidateSet('en', 'fr')][string]$Language, [switch]$Draft
    )
    $labels = Get-IadLabelSet -Language $Language
    $isTarget = $Kind -eq 'Target'
    if ($isTarget -and -not $Draft) { Assert-IadTargetReady -Assessment $Assessment -DecisionSet $DecisionSet }
    $state = [pscustomobject]@{ Blocks = (New-IadBlockList); Numbers = @(0, 0, 0) }
    $documents = @($Assessment.configuration)
    $byId = @{}
    foreach ($document in $documents) { $byId[$document.typeKey + '|' + $document.id] = $document }
    $title = if ($isTarget) { $labels.targetTitle } else { $labels.asIsTitle }
    $tenant = [string]$Assessment.collection.tenant.displayName
    $marks = @(if ($isTarget -and $Draft) { $labels.draft }; if ($Assessment.collection.fictitious) { $labels.fictitious })

    $state.Blocks.Add([pscustomobject]@{ Kind = 'Text'; Style = 'Title'; Text = $title })
    Add-IadText $state $labels.subject 'Subtitle'
    if ($marks.Count -gt 0) { Add-IadText $state ($marks -join ' - ') 'Mark' }
    Add-IadTable $state @($labels.item, $labels.value) @(3, 7) @(
        , @($labels.tenant, $tenant)
        , @($labels.environment, [string]$Assessment.collection.tenant.environment)
        , @($labels.collectionDate, (Get-IadDateText $Assessment.collection.createdAt))
        , @($labels.documentDate, (Get-Date -Format 'yyyy-MM-dd'))
        , @($labels.versionLabel, [string]$Assessment.toolVersion)
        , @($labels.author, $labels.todo)
        , @($labels.reviewer, $labels.todo)
        , @($labels.distribution, $labels.todo))
    Add-IadText $state $labels.warranty 'Note'
    $state.Blocks.Add([pscustomobject]@{ Kind = 'Contents'; Text = $labels.contents; Note = $labels.contentsNote })

    Add-IadHeading $state 1 $labels.summary
    Add-IadText $state $(if ($isTarget) { $labels.summaryTarget } else { $labels.summaryAsIs })
    $read = @($Assessment.coverage | Where-Object permission)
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

    foreach ($chapter in $script:IadChapters) {
        Add-IadHeading $state 1 $labels["chapter.$chapter"]
        foreach ($type in @((Get-IadCatalog).types | Where-Object chapter -EQ $chapter)) {
            $row = $Assessment.coverage | Where-Object typeKey -EQ $type.key
            $items = @($documents | Where-Object typeKey -EQ $type.key | Sort-Object name)
            Add-IadHeading $state 2 $type.displayName.$Language
            if ($row.state -notin 'Read', 'Empty') { Add-IadText $state (Format-IadLabel $labels 'typeUnavailable' $labels['state.' + $row.state]) }
            elseif ($items.Count -eq 0) { Add-IadText $state $labels.nothingRead }
            foreach ($document in $items) { Add-IadObject -State $state -Labels $labels -Document $document -TypeName $type.displayName.$Language }
        }
        $changes = @($accepted | Where-Object domain -EQ $chapter)
        if ($changes.Count -gt 0) {
            Add-IadHeading $state 2 $labels.acceptedChanges
            foreach ($recommendation in $changes) { Add-IadAcceptedChange -State $state -Labels $labels -Language $Language -Assessment $Assessment -DecisionSet $DecisionSet -Recommendation $recommendation -Document $byId[$recommendation.typeKey + '|' + $recommendation.objectId] }
        }
    }

    Add-IadLimit -State $state -Labels $labels -Language $Language -Assessment $Assessment
    Add-IadHeading $state 1 $labels.appendices
    Add-IadHeading $state 2 $labels.assignmentMatrix
    $matrix = @(foreach ($document in $documents) { foreach ($item in @($document.assignments)) { , (@($document.name) + (Get-IadAssignmentRow -Labels $labels -Item $item).Cells) } })
    if ($matrix.Count -gt 0) { Add-IadTable $state @($labels.object, $labels.assignment, $labels.target, $labels.filter) @(4, 2, 4, 3) $matrix } else { Add-IadText $state $labels.nothingRead }
    Add-IadHeading $state 2 $labels.unassigned
    $unassigned = @($documents | Where-Object { $_.exposure -eq 0 -and $_.typeKey -notin 'ScopeTag', 'AssignmentFilter' })
    if ($unassigned.Count -gt 0) { Add-IadTable $state @($labels.object, $labels.type) @(5, 5) @(foreach ($document in $unassigned) { , @($document.name, ($Assessment.coverage | Where-Object typeKey -EQ $document.typeKey).displayName.$Language) }) } else { Add-IadText $state $labels.nothingRead }
    if ($isTarget) { Add-IadTargetAppendix -State $state -Labels $labels -Language $Language -Assessment $Assessment -DecisionSet $DecisionSet }
    Add-IadHeading $state 2 $labels.glossary
    Add-IadTable $state @($labels.term, $labels.value) @(2, 8) @(foreach ($term in @('LLD', 'ASR') + @(if ($isTarget) { 'P1' })) { , @($term, $labels["glossary.$term"]) })

    return [pscustomobject]@{ Title = "$title - $tenant"; Header = ((@($title, $tenant) + $marks) -join ' - '); PageLabel = $labels.page; Todo = $labels.todo; Language = $(if ($Language -eq 'fr') { 'fr-FR' } else { 'en-US' }); Blocks = $state.Blocks.ToArray() }
}

function Add-IadObject {
    param($State, [hashtable]$Labels, $Document, [string]$TypeName)
    Add-IadHeading $State 3 $Document.name
    if ($Document.typeKey -eq 'ScopeTag') { if ($Document.description) { Add-IadText $State (Format-IadLabel $Labels 'description' $Document.description) }; return }
    Add-IadText $State (Format-IadLabel $Labels 'typeLine' $TypeName, $(if ($Document.platform) { $Document.platform } else { '-' }), $(if (@($Document.scopeTags).Count -gt 0) { $Document.scopeTags -join ', ' } else { '-' })) 'Meta'
    if ($Document.description) { Add-IadText $State (Format-IadLabel $Labels 'description' $Document.description) }
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($setting in @($Document.settings)) { $rows.Add(@($(if ($setting.factId -eq 'noncompliance') { $Labels.noncompliance } elseif ($setting.resolved) { $setting.label } else { $setting.label + ' *' }), $(if ($setting.value -ceq 'True') { $Labels.yes } else { $setting.value.Replace('[masked]', $Labels.masked) }))) }
    if ($null -ne $Document.content) {
        $rows.Add(@($Labels.scriptSize, [string]$Document.content.size)); $rows.Add(@($Labels.scriptHash, $Document.content.sha256)); $rows.Add(@($Labels.scriptContent, $Labels.scriptMasked))
    }
    if ($rows.Count -gt 0) { Add-IadTable $State @($Labels.setting, $Labels.value) @(6, 4) $rows.ToArray() }
    if ($Document.typeKey -eq 'AssignmentFilter') { return }
    if (@($Document.assignments).Count -gt 0) { Add-IadTable $State @($Labels.assignment, $Labels.target, $Labels.filter) @(2, 5, 3) @(foreach ($item in $Document.assignments) { , (Get-IadAssignmentRow -Labels $Labels -Item $item).Cells }) }
    else { Add-IadText $State (Format-IadLabel $Labels 'pair' $Labels.assignment, $Labels.notAssigned) }
    Add-IadText $State ($Labels.designIntent + $Labels.todo)
}

function Add-IadRoadmap {
    param($State, [hashtable]$Labels, [string]$Language, $Assessment, $DecisionSet, [AllowEmptyCollection()][object[]]$Accepted)
    Add-IadHeading $State 1 $Labels.decisions -SamePage
    Add-IadText $State $Labels.decisionsNote
    $states = @($Assessment.recommendations | ForEach-Object { Get-IadDecisionState -Recommendation $_ -DecisionSet $DecisionSet })
    Add-IadTable $State @($Labels.decision, $Labels.count) @(7, 3) @(foreach ($name in 'Accepted', 'Rejected', 'Deferred', 'None', 'ToReview') { , @($Labels["decision.$name"], [string]@($states | Where-Object { $_ -eq $name }).Count) })
    Add-IadHeading $State 2 $Labels.roadmap
    if ($Accepted.Count -eq 0) { Add-IadText $State $Labels.noAccepted; return }
    Add-IadTable $State @($Labels.order, $Labels.priority, $Labels.recommendation, $Labels.object, $Labels.effort, $Labels.dueDate) @(8, 11, 33, 24, 9, 15) @(foreach ($recommendation in $Accepted) {
            $rule = $Assessment.rules | Where-Object id -EQ $recommendation.ruleId
            $due = (Get-IadDecision -Recommendation $recommendation -DecisionSet $DecisionSet).dueDate
            , @([string]$recommendation.order, $recommendation.priority, $rule.remediation.action.$Language, $(if ($recommendation.objectName) { $recommendation.objectName } else { $Labels.newObject }), $recommendation.effort, $(if ($due) { $due } else { $Labels.todo }))
        })
    Add-IadText $State $Labels.effortNote 'Note'
}

function Add-IadAcceptedChange {
    param($State, [hashtable]$Labels, [string]$Language, $Assessment, $DecisionSet, $Recommendation, [AllowNull()]$Document)
    $rule = $Assessment.rules | Where-Object id -EQ $Recommendation.ruleId
    $decision = Get-IadDecision -Recommendation $Recommendation -DecisionSet $DecisionSet
    Add-IadHeading $State 3 $(if ($Recommendation.objectName) { $Recommendation.objectName } else { $Labels.newObject })
    Add-IadText $State $rule.remediation.action.$Language 'Meta'
    Add-IadTable $State @($Labels.setting, $Labels.current, $Labels.targetValue, $Labels.priority, $Labels.justification) @(24, 24, 24, 11, 17) @(foreach ($row in @(Get-IadChangeRow -Labels $Labels -Language $Language -Recommendation $Recommendation -Rule $rule -Document $Document)) { , @($row.Setting, $row.Current, $row.Target, $Recommendation.priority, $rule.id) })
    Add-IadText $State $rule.rationale.$Language
    Add-IadText $State (Format-IadLabel $Labels 'decisionLine' $Labels['decision.Accepted'], (Get-IadDateText $decision.decidedAt), $decision.author, $(if ($decision.owner) { $decision.owner } else { $Labels.todo }), $(if ($decision.dueDate) { $decision.dueDate } else { $Labels.todo }))
    if ($decision.reason) { Add-IadText $State (Format-IadLabel $Labels 'reasonLine' $decision.reason) }
    Add-IadText $State (Format-IadLabel $Labels 'portalLine' $rule.remediation.portalPath)
    Add-IadText $State $Labels.stepsTitle 'Meta'
    $number = 0
    foreach ($step in @($rule.remediation.steps.$Language)) { $number++; Add-IadText $State ('{0}. {1}' -f $number, $step) 'Step' }
    foreach ($name in 'risk', 'pilot', 'rollback') { Add-IadText $State (Format-IadLabel $Labels ($name + 'Line') $rule.remediation.$name.$Language) }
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
    $resolved = @($settings | Where-Object resolved).Count
    Add-IadText $State (Format-IadLabel $Labels 'labelsNote' $resolved, $settings.Count, $(if ($settings.Count -gt 0) { [Math]::Floor(100 * $resolved / $settings.Count) } else { 0 }))
}

function Add-IadTargetAppendix {
    param($State, [hashtable]$Labels, [string]$Language, $Assessment, $DecisionSet)
    Add-IadHeading $State 2 $Labels.notAccepted
    $rows = @(foreach ($recommendation in $Assessment.recommendations) {
            $name = Get-IadDecisionState -Recommendation $recommendation -DecisionSet $DecisionSet
            if ($name -eq 'Accepted') { continue }
            $decision = Get-IadDecision -Recommendation $recommendation -DecisionSet $DecisionSet
            , @($recommendation.priority, ($Assessment.rules | Where-Object id -EQ $recommendation.ruleId).remediation.action.$Language, $(if ($recommendation.objectName) { $recommendation.objectName } else { $Labels.newObject }), $Labels["decision.$name"], $(if ($null -ne $decision) { $decision.reason } else { '' }))
        })
    if ($rows.Count -gt 0) { Add-IadTable $State @($Labels.priority, $Labels.recommendation, $Labels.object, $Labels.decision, $Labels.reason) @(11, 32, 24, 15, 18) $rows } else { Add-IadText $State $Labels.nothingRead }
    Add-IadHeading $State 2 $Labels.exceptions
    Add-IadText $State $Labels.noException
    Add-IadHeading $State 2 $Labels.ruleSources
    Add-IadTable $State @($Labels.rule, $Labels.result, $Labels.reason, $Labels.source, $Labels.checkedOn) @(13, 14, 33, 27, 13) @(foreach ($rule in $Assessment.rules) {
            $finding = $Assessment.findings | Where-Object ruleId -EQ $rule.id
            , @(('{0} {1}' -f $rule.id, $rule.version), $Labels['result.' + $finding.result], (Get-IadReasonText -Labels $Labels -Finding $finding), $rule.source.url, (Get-IadSourceDate -Labels $Labels -Rule $rule))
        })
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
                $(if ($recommendation.objectName) { $recommendation.objectName } else { $labels.newObject }),
                (@($changes | ForEach-Object { Format-IadLabel $labels 'pair' $_.Setting, $_.Current }) -join "`n"), (@($changes | ForEach-Object { Format-IadLabel $labels 'pair' $_.Setting, $_.Target }) -join "`n"),
                $(if ($null -ne $document) { Get-IadAssignmentText -Labels $labels -Document $document } else { '' }), $recommendation.effort, $rule.remediation.risk.$Language, $labels['level.' + $recommendation.userImpact],
                $(if (@($rule.remediation.dependsOn).Count -gt 0) { $rule.remediation.dependsOn -join ', ' } else { $labels.none }),
                $labels['decision.' + (Get-IadDecisionState -Recommendation $recommendation -DecisionSet $DecisionSet)],
                $(if ($null -ne $decision) { $decision.reason } else { '' }), $(if ($null -ne $decision) { $decision.owner } else { '' }), $(if ($null -ne $decision) { $decision.dueDate } else { '' }), $rule.origin, $rule.source.url)
        })
    $columns = $labels.order, 'Id', $labels.priority, $labels.type, $labels.domain, $labels.platform, $labels.recommendation, $labels.result, $labels.finding, $labels.object, $labels.current, $labels.targetValue, $labels.assignment, $labels.effort, $labels.risk, $labels.userImpact, $labels.dependencies, $labels.decision, $labels.reason, $labels.owner, $labels.dueDate, $labels.origin, $labels.source
    $about = @(
        , @($labels.tenant, [string]$Assessment.collection.tenant.displayName)
        , @($labels.collectionDate, (Get-IadDateText $Assessment.collection.createdAt))
        , @($labels.assessmentId, $Assessment.assessmentId)
        , @($labels.versionLabel, $Assessment.toolVersion)
        , @($labels.ruleSet, $Assessment.ruleSet.version)
        , @($labels.fictitious, [string]$Assessment.collection.fictitious)
        , @($labels.effort, $labels.effortNote)
        , @($labels.changesTitle, $labels.warranty))
    return @(
        [pscustomobject]@{ Name = $labels['xl.changes']; Note = $labels['xl.note']; Columns = $columns; Widths = @(8, 17, 10, 14, 24, 14, 38, 18, 48, 30, 48, 48, 40, 8, 44, 12, 16, 22, 30, 20, 13, 12, 60); Rows = $rows; Highlight = 2
            Lists = @{ 2 = @('P1', 'P2', 'P3', 'P4'); 17 = @('Accepted', 'Rejected', 'Deferred', 'None', 'ToReview' | ForEach-Object { $labels["decision.$_"] }) }
        }
        [pscustomobject]@{ Name = $labels['xl.coverage']; Note = $labels.limitsIntro; Columns = @($labels.type, $labels.state, $labels.objects, $labels.permission); Widths = @(60, 34, 10, 46); Lists = @{}; Highlight = -1
            Rows = @(foreach ($row in $Assessment.coverage) { , @($row.displayName.$Language, (Get-IadStateText $labels $row), [string]$row.count, $row.permission) })
        }
        [pscustomobject]@{ Name = $labels['xl.exceptions']; Note = $labels.noException; Columns = @($labels.rule, $labels.object, $labels.reason, $labels.author, $labels.dueDate); Widths = @(16, 40, 50, 20, 14); Lists = @{}; Highlight = -1; Rows = @() }
        [pscustomobject]@{ Name = $labels['xl.about']; Note = $labels['xl.note']; Columns = @($labels.field, $labels.value); Widths = @(28, 110); Lists = @{}; Highlight = -1; Rows = $about }
    )
}

Export-ModuleMember -Function 'New-IadDesignDocument', 'New-IadChangeWorkbook', 'Get-IadReasonText'
