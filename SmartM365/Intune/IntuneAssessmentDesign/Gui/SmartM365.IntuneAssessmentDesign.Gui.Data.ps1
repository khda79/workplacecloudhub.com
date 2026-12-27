#Requires -Version 7.5
<#
.SYNOPSIS
    Lines shown by the window of Smart Intune Assessment & Design, built from an assessment.

.DESCRIPTION
    Dot-sourced by the window and by the tests. No control, no file written, no network. The texts come
    from the same functions as the documents.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

$script:IadGuiResults = [ordered]@{ NonCompliant = 'Not compliant'; Partial = 'Partial'; ManualCheck = 'Check by hand'; NotEvaluated = 'Not evaluated'; Compliant = 'Compliant'; NotApplicable = 'Not applicable' }
$script:IadGuiDecisions = [ordered]@{ None = 'No decision'; ToReview = 'To review'; Accepted = 'Accepted'; Rejected = 'Rejected'; Deferred = 'Deferred'; Excepted = 'Exception' }

# Steps of a long operation, and their share of the time: reading a tenant is by far the longest.
$script:IadGuiSteps = @{
    Convert = @('Convert the backup', 3); SignIn = @('Sign in', 2); Types = @('Read the Intune types', 60); Names = @('Read the names of groups and settings', 5)
    SaveCollection = @('Save the collection', 3); OpenCollection = @('Open and check the collection', 3); Settings = @('Read the settings', 6); Rules = @('Apply the rules', 6)
    Recommendations = @('Prepare the recommendations', 2); SaveAssessment = @('Save the assessment', 3)
}

function Get-IadGuiProgressView {
    <#
    .SYNOPSIS
        What the progress window shows: one line for each step, the steps left, the percentage.
    #>
    param([Parameter(Mandatory = $true)][string[]]$Plan, [AllowEmptyString()][string]$Step = '', [int]$Index = 0, [int]$Count = 0, [AllowEmptyString()][string]$Detail = '')
    $position = [Math]::Max(0, [array]::IndexOf($Plan, $Step))
    $left = $Plan.Count - $position - 1
    $total = 0; $done = 0.0; $rank = 0
    $lines = foreach ($name in $Plan) {
        $share = $script:IadGuiSteps[$name][1]; $total += $share
        $state = if ($rank -lt $position) { 'Done' } elseif ($rank -eq $position) { 'Now' } else { 'Next' }
        if ($state -eq 'Done') { $done += $share } elseif ($state -eq 'Now' -and $Count -gt 0) { $done += $share * ($Index - 1) / $Count }
        $rank++
        [pscustomobject]@{ State = $state; Mark = $(switch ($state) { 'Done' { [string][char]0x2713 } 'Now' { [string][char]0x25B6 } default { [string][char]0x2022 } }); Text = $script:IadGuiSteps[$name][0]; Name = ('{0}: {1}' -f $script:IadGuiSteps[$name][0], $(switch ($state) { 'Done' { 'done' } 'Now' { 'in progress' } default { 'to do' } })) }
    }
    return [pscustomobject]@{
        Lines = @($lines); Left = $left; Percent = [int][Math]::Floor(100 * $done / $total)
        Summary = 'Step {0} of {1} - {2}' -f ($position + 1), $Plan.Count, $(if ($left -eq 0) { 'last step' } elseif ($left -eq 1) { '1 step left' } else { "$left steps left" })
        Detail = $(if ($Count -gt 0) { '{0} of {1}{2}' -f $Index, $Count, $(if ($Detail) { ' - ' + $Detail } else { '' }) } else { $Detail })
    }
}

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

function Get-IadGuiSavedPath {
    <#
    .SYNOPSIS
        Complete collections and assessments written since a moment: what a stopped operation leaves.
    #>
    param([Parameter(Mandatory = $true)][string]$DataRoot, [Parameter(Mandatory = $true)][datetime]$Since)
    foreach ($kind in @{ Name = 'Collections'; File = 'manifest.json' }, @{ Name = 'Assessments'; File = 'decisions.json' }) {
        $folder = Join-Path $DataRoot $kind.Name
        if (-not (Test-Path -LiteralPath $folder -PathType Container)) { continue }
        Get-ChildItem -LiteralPath $folder | Where-Object { $_.CreationTime -ge $Since -and $(if ($_.PSIsContainer) { Test-Path -LiteralPath (Join-Path $_.FullName $kind.File) } else { $_.Extension -eq '.iadenc' }) } | ForEach-Object FullName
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
            (@((Get-IadPropertyText -InputObject $item -Path 'objectName'), $label, (Get-IadValueText -Labels $Labels -Value (Get-IadPropertyText -InputObject $item -Path 'current'))) | Where-Object { $_ }) -join ' - '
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCVrDmSWPJTJmyJ
# TMCqxRQV8ff/RCS0QPvttZqWmpBsSKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIMm1S3Z3fx/K7CmUYHORXpiL5PlhPEUaUpiJXTAgPuBuMA0GCSqG
# SIb3DQEBAQUABIIBgJJuQ+KoW/KbwDQqQpEnyF2wjJWO48Y8qyXxwICFZgecGFOH
# MCbXWXeqwnUeZPyMLJ+5V7JOCObacZ3GtnkdjET/zysF9UPUQVSH/fSEPMCgPc7m
# zGGve9VlgobmIkUM6rQw39EX8cD8AJ6cgFVkOlo6IV78RpyFonhp+C8ZQGxNsPDS
# Xd4ESDcBpDJy12CgRHVvT0S0Q2qYe2jaw/Q50B8aLFkpC/t1ftPly3GSARhgjF2e
# EliIbFDqZ/KiyuLNqAOvf083nRRklH2m91WpLFHYNc9LChXix1YYCMyB/uMszcIY
# /QnCwUbXK+H6Qwf5XF9mobnwjIa8zIG0XElB9EFEzwSMd29CESCiTKl/DfiU6iCA
# ds070sacS4H8H3N7Lh813+bVlVb9qOD9QRQEP2W5mz1ZzL0d6OEF1O777BMO+lrf
# gFTxJX675Jedms1wqjGt5IzgVo2C0jJqM30R5qXx/L3ABTnapY2sAlX3C3mV2FVV
# dIzBs/upm0cLCOAWEaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcwODUx
# MjRaMC8GCSqGSIb3DQEJBDEiBCAUXUepu8sjIMF9/bacF36YNczWzAOFMYb1R58E
# DJLnejANBgkqhkiG9w0BAQEFAASCAgCdKf0dL79asE2EX0i+GnBNJQy1Zmdz7Qsi
# i0FUycHZ6Q2n+mqRydrE7m+TrXlFGXy1gAQKuduJV93X2j+uBv4tAJNZaRffbOxn
# H7iw1s79miXTjFVwGxxCgvoYmr41ZDvwReEhlJHBN/UZZYt2DOz6/eO8l18JiUfY
# OnEzNZ3qBPqVfKA0Hj+53rqAzENat4DgYm6HOXsCwa8WqiTpzOaxol12Pum4P4QY
# 4fO2S+df++5np8XMUGi+51FRhzbS+wftl0dcB4RjZlAOmgN8rvls6/4Kf8Gk57xV
# Eh6SH8BupfPa2NykG1HIQAyPbDAGrp02i3h0fWIzgSv+7purymCu1rMcNwQzL6tJ
# PZWIpiyt5NX7gjFJRF3FRPSlQ2+pA2kfPW/jA3o7noi0qO9X4a37pxaLJAhnmmVD
# 5IGjmm4VkdEmdvbjb0v4t/RK1KI7bW5Hw863NVMEOzBc/xdSSS7R2Gg7MVBV2enY
# QOQ3onQMp+whLRcpPdbx7oiqRm8TabOu7Eebo+ALyK0jtBmpMsjtpYKh0uk2NqVV
# R/XjCJrOteUtYGrdxhgJXcEHsE0izsOcYvm20nOHR3FQFSC1habcj0vkZBI1EIYn
# QkLbehOcNutA9wLJvF5GSj0YEwQaC1SEUG5OJEZrLZA1vuEw8ZUgmkP1jVc+4/Sl
# oF53ehTJqA==
# SIG # End signature block
