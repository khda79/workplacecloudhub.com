#Requires -Version 7.5
<#
.SYNOPSIS
    Lines shown by the window of Smart Intune Assessment & Design, built from an assessment.

.DESCRIPTION
    Dot-sourced by the window and by the tests. No control, no file written, no network. The texts come
    from the same functions as the documents.

.VERSION
    0.5.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

$script:IadGuiResults = [ordered]@{ NonCompliant = 'Not compliant'; Partial = 'Partial'; ManualCheck = 'Check by hand'; NotEvaluated = 'Not evaluated'; Compliant = 'Compliant'; NotApplicable = 'Not applicable' }
$script:IadGuiDecisions = [ordered]@{ None = 'No decision'; ToReview = 'To review'; Accepted = 'Accepted'; Rejected = 'Rejected'; Deferred = 'Deferred'; Excepted = 'Exception' }

function Get-IadGuiStoredItem {
    <#
    .SYNOPSIS
        Collections and assessments of a data folder, newest first. Nothing encrypted is opened.
    #>
    param([Parameter(Mandatory = $true)][string]$DataRoot)
    $items = foreach ($kind in 'Collection', 'Assessment') {
        $folder = Join-Path $DataRoot ($kind + 's')
        if (-not (Test-Path -LiteralPath $folder -PathType Container)) { continue }
        foreach ($entry in Get-ChildItem -LiteralPath $folder) {
            $encrypted = -not $entry.PSIsContainer
            if ($encrypted -and $entry.Extension -ne '.iadenc') { continue }
            $tenant = if ($encrypted) { '(encrypted)' } else { '' }
            if (-not $encrypted) {
                $file = Join-Path $entry.FullName $(if ($kind -eq 'Collection') { 'manifest.json' } else { 'assessment.json' })
                if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { continue }
                # The tenant is at the start of the file: a large assessment is not read for one name.
                $reader = [IO.StreamReader]::new($file)
                try { $buffer = [char[]]::new(8192); $text = [string]::new($buffer, 0, $reader.ReadBlock($buffer, 0, $buffer.Length)) } finally { $reader.Dispose() }
                $found = [regex]::Match($text, '"tenant"\s*:\s*\{[^{}]*?"displayName"\s*:\s*("(?:[^"\\]|\\.)*")')
                if ($found.Success) { $tenant = $found.Groups[1].Value | ConvertFrom-Json }
            }
            [pscustomobject]@{ Kind = $kind; Tenant = $tenant; Date = $entry.LastWriteTime.ToString('yyyy-MM-dd HH:mm'); Encrypted = $encrypted; Name = $entry.Name; Path = $entry.FullName }
        }
    }
    return , @($items | Sort-Object Date, Kind, Name -Descending)
}

function Get-IadGuiCoverageRow {
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $chapters = @{}
    foreach ($type in (Get-IadCatalog).types) { $chapters[$type.key] = $type.chapter }
    foreach ($row in @($Assessment.coverage)) {
        [pscustomobject]@{
            Area = $Labels['chapter.' + $chapters[$row.typeKey]]; Type = $row.displayName.en; Objects = [int]$row.count
            State = $Labels['state.' + $row.state]; Problem = ($row.state -notin 'Read', 'Empty' -or $row.damaged -gt 0)
            Detail = (@($(if ($row.damaged -gt 0) { '{0} damaged object(s)' -f $row.damaged }; $row.reason) | Where-Object { $_ }) -join '; '); Permission = $row.permission; TypeKey = $row.typeKey
        }
    }
}

function Get-IadGuiProblemRow {
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $names = @{}
    foreach ($row in @($Assessment.coverage)) { $names[$row.typeKey] = $row.displayName.en }
    foreach ($row in @($Assessment.problems)) { [pscustomobject]@{ Problem = $Labels['problem.' + $row.code]; Type = $(if ($names.ContainsKey($row.typeKey)) { $names[$row.typeKey] } else { $row.typeKey }); Object = $row.name; Detail = $row.detail } }
}

function Get-IadGuiObjectRow {
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $names = @{}
    foreach ($row in @($Assessment.coverage)) { $names[$row.typeKey] = $row.displayName.en }
    foreach ($document in @($Assessment.configuration)) {
        [pscustomobject]@{
            Name = $document.name; Type = $names[$document.typeKey]; Platform = $document.platform; TypeKey = $document.typeKey; Chapter = $document.chapter
            Assigned = $(if (-not $document.assignable) { '-' } elseif (@($document.assignments).Count -eq 0) { $Labels.notAssigned } else { [string]@($document.assignments).Count }); Document = $document
        }
    }
}

function Get-IadGuiSettingRow {
    param([Parameter(Mandatory = $true)]$Document, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $written = [Collections.Generic.HashSet[string]]::new()
    foreach ($setting in @($Document.settings)) {
        $name = Get-IadRowLabel -Labels $Labels -Row $setting
        $value = Get-IadValueText -Labels $Labels -Value $setting.value
        if ($written.Add($name.Text + "`n" + $value)) { [pscustomobject]@{ Setting = $name.Text + $(if (-not $name.Resolved) { ' *' }); Value = $value } }
    }
    foreach ($content in @($Document.contents)) { [pscustomobject]@{ Setting = $content.path; Value = '{0}, {1} characters, SHA-256 {2}' -f $Labels.scriptMasked, $content.size, $content.sha256 } }
}

function Get-IadGuiAssignmentRow {
    param([Parameter(Mandatory = $true)]$Document, [Parameter(Mandatory = $true)][hashtable]$Labels)
    foreach ($item in @($Document.assignments)) { $cells = (Get-IadAssignmentRow -Labels $Labels -Item $item).Cells; [pscustomobject]@{ Assignment = $cells[0]; Target = $cells[1]; Filter = $cells[2] } }
}

function Get-IadGuiFindingRow {
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $rules = @{}
    foreach ($rule in @($Assessment.rules)) { $rules[$rule.id] = $rule }
    foreach ($finding in @($Assessment.findings)) {
        $rule = $rules[$finding.ruleId]
        [pscustomobject]@{
            Rule = $finding.ruleId; Title = $rule.title.en; Severity = $finding.severity; SeverityOrder = @('Critical', 'High', 'Medium', 'Low').IndexOf([string]$finding.severity); Domain = $Labels['chapter.' + $finding.domain]
            Result = $script:IadGuiResults[$finding.result]; ResultKey = $finding.result; Origin = $rule.origin
            Exception = [bool]$(if ($null -ne (Get-IadException -DecisionSet $DecisionSet -RuleId $finding.ruleId)) { 1 }); Finding = $finding; Definition = $rule
        }
    }
}

function Get-IadGuiRecommendationRow {
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $rules = @{}
    foreach ($rule in @($Assessment.rules)) { $rules[$rule.id] = $rule }
    foreach ($item in @(Get-IadRankedRecommendation -Assessment $Assessment -DecisionSet $DecisionSet)) {
        $rule = $rules[$item.ruleId]
        $state = Get-IadDecisionState -Recommendation $item -DecisionSet $DecisionSet
        [pscustomobject]@{
            Order = [int]$item.order; Priority = $item.priority; PriorityText = $item.priority + $(if ($item.priority -cne $item.calculatedPriority) { ' (' + $item.calculatedPriority + ')' }); Action = $rule.remediation.action.en
            Object = (Get-IadObjectLabel -Labels $Labels -Recommendation $item); Domain = $Labels['chapter.' + $item.domain]; Kind = $(if ($item.quickWin) { 'Quick win' } else { 'Project' })
            Effort = $item.effort; Impact = $Labels['level.' + $item.userImpact]; Decision = $script:IadGuiDecisions[$state]; DecisionKey = $state; Id = $item.recommendationId; Rule = $item.ruleId; Recommendation = $item; Definition = $rule
        }
    }
}

function Get-IadGuiScoreRow {
    param([Parameter(Mandatory = $true)]$Assessment, [Parameter(Mandatory = $true)]$DecisionSet, [Parameter(Mandatory = $true)][hashtable]$Labels)
    foreach ($cells in @(Get-IadScoreRow -Labels $Labels -Assessment $Assessment -DecisionSet $DecisionSet)) { [pscustomobject]@{ Area = $cells[0]; Score = $cells[1]; NotEvaluated = $cells[2]; Rules = $cells[3] } }
}

function Get-IadGuiExceptionRow {
    param([Parameter(Mandatory = $true)]$DecisionSet)
    $today = Get-Date -Format 'yyyy-MM-dd'
    foreach ($entry in @(Get-IadObjectPropertyOrDefault $DecisionSet 'exceptions' @())) {
        [pscustomobject]@{ Rule = $entry.ruleId; Object = $(if ($entry.objectName) { $entry.objectName } elseif ($entry.recommendationId) { $entry.recommendationId } else { 'Whole rule' }); Until = $entry.expiresOn; State = $(if ([string]::CompareOrdinal($entry.expiresOn, $today) -ge 0) { 'Valid' } else { 'Ended' }); Reason = $entry.reason; Author = $entry.author; RecommendationId = $entry.recommendationId }
    }
}

function Get-IadGuiFindingText {
    <#
    .SYNOPSIS
        Detail of a finding: list of titles, each with its lines.
    #>
    param([Parameter(Mandatory = $true)]$Row, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $rule = $Row.Definition
    [pscustomobject]@{ Title = 'Result'; Lines = @('{0}. {1}' -f $Row.Result, (Get-IadReasonText -Labels $Labels -Finding $Row.Finding)) }
    if ($Row.ResultKey -ceq 'ManualCheck' -and $null -ne $rule.manualCheck) { [pscustomobject]@{ Title = 'What to check'; Lines = @($rule.manualCheck.en) } }
    $evidence = @(foreach ($item in @($Row.Finding.evidence)) {
            $label = Get-IadLocalText -Labels $Labels -Value (Get-IadObjectPropertyOrDefault $item 'label' '')
            (@((Get-IadPropertyText -InputObject $item -Path 'objectName'), $label, (Get-IadValueText -Labels $Labels -Value (Get-IadPropertyText -InputObject $item -Path 'value'))) | Where-Object { $_ }) -join ' - '
        })
    if ($evidence.Count -gt 0) { [pscustomobject]@{ Title = 'Evidence'; Lines = @($evidence | Select-Object -Unique -First 60) + @(if ($evidence.Count -gt 60) { '...' }) } }
    [pscustomobject]@{ Title = 'Why'; Lines = @($rule.rationale.en) }
    [pscustomobject]@{ Title = 'Source'; Lines = @($(if ($rule.origin -ceq 'Microsoft') { 'Microsoft documentation' } else { 'Field practice, not a Microsoft recommendation: it does not count in the Microsoft score' }), $rule.source.url, ('Checked on {0}. Rule version {1}.' -f $rule.source.checkedOn, $rule.version)) }
}

function Get-IadGuiRecommendationText {
    param([Parameter(Mandatory = $true)]$Row, [Parameter(Mandatory = $true)]$DecisionSet, [AllowNull()]$Document, [Parameter(Mandatory = $true)][hashtable]$Labels)
    $rule = $Row.Definition
    $item = $Row.Recommendation
    [pscustomobject]@{ Title = 'Object'; Lines = @($Row.Object) }
    [pscustomobject]@{ Title = 'Change'; Lines = @(Get-IadChangeRow -Labels $Labels -Language en -Recommendation $item -Rule $rule -Document $Document | ForEach-Object { '{0}: {1}  ->  {2}' -f $_.Setting, $_.Current, $_.Target }) }
    [pscustomobject]@{ Title = 'Priority'; Lines = @(('{0}: risk {1} of 4, exposure {2} of 3, urgency {3} of 3' -f $item.calculatedPriority, $item.calculation.risk, $item.calculation.exposure, $item.calculation.urgency)) + @(if ($null -ne $item.priorityChoice) { '{0} chosen by {1}: {2}' -f $item.priority, $item.priorityChoice.author, $item.priorityChoice.reason }) }
    [pscustomobject]@{ Title = 'Why'; Lines = @($rule.rationale.en) }
    $number = 0
    [pscustomobject]@{ Title = 'Steps'; Lines = @($rule.remediation.portalPath) + @(foreach ($step in @($rule.remediation.steps.en)) { $number++; '{0}. {1}' -f $number, $step }) }
    [pscustomobject]@{ Title = 'Risk'; Lines = @($rule.remediation.risk.en) }
    [pscustomobject]@{ Title = 'Pilot'; Lines = @($rule.remediation.pilot.en) }
    [pscustomobject]@{ Title = 'Way back'; Lines = @($rule.remediation.rollback.en) }
    if (@($rule.remediation.dependsOn).Count -gt 0) { [pscustomobject]@{ Title = 'Do first'; Lines = @($rule.remediation.dependsOn -join ', ') } }
    $entry = Get-IadDecision -Recommendation $item -DecisionSet $DecisionSet
    if ($null -ne $entry) {
        [pscustomobject]@{ Title = 'Decision'; Lines = @('{0} by {1} on {2}' -f $entry.decision, $entry.author, ([string]$entry.decidedAt).Substring(0, 10)) + @($(if ($entry.reason) { 'Reason: ' + $entry.reason }; if ($entry.owner) { 'Owner: ' + $entry.owner }; if ($entry.dueDate) { 'Due: ' + $entry.dueDate }; if ($Row.DecisionKey -ceq 'ToReview') { 'The configuration has changed since this decision: decide again.' }) | Where-Object { $_ }) }
    }
    [pscustomobject]@{ Title = 'Source'; Lines = @($rule.source.url) }
}

function Select-IadGuiRow {
    <#
    .SYNOPSIS
        Keeps the lines that hold every word of the search in one of the given properties.
    #>
    param([AllowNull()][AllowEmptyCollection()][object[]]$Row, [AllowEmptyString()][string]$Search = '', [Parameter(Mandatory = $true)][string[]]$Property)
    $words = @($Search -split '\s+' | Where-Object { $_ })
    foreach ($item in @($Row)) {
        if ($null -eq $item) { continue }
        $text = if ($words.Count -gt 0) { @(foreach ($name in $Property) { [string]$item.$name }) -join "`n" } else { '' }
        $keep = $true
        foreach ($word in $words) { if ($text.IndexOf($word, [StringComparison]::CurrentCultureIgnoreCase) -lt 0) { $keep = $false; break } }
        if ($keep) { $item }
    }
}
