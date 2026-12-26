#Requires -Version 7.5
<#
.SYNOPSIS
    Helpers of the offline tests: fictitious collections, and the check of the source code.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
$script:Root = Split-Path $PSScriptRoot -Parent
foreach ($name in 'Core', 'Catalog', 'Protection', 'Privacy', 'Collect', 'Facts', 'Rules', 'Recommend', 'Decisions', 'Assessment', 'Document', 'Ooxml', 'Docx', 'Xlsx', 'Config', 'Graph', 'Tenant') { Import-Module (Join-Path $script:Root "SmartM365.IntuneAssessmentDesign.$name.psm1") -Global }

$script:SmallTypes = 'ScopeTag', 'AssignmentFilter', 'CompliancePolicy', 'EndpointSecurityPolicy', 'PowerShellScript'
function Get-TestFullSource { return (Read-IadJsonFile -Path (Join-Path $script:Root 'Tests\Fixtures\ContosoSource.json')) }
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

function Find-ForbiddenCode {
    <#
    .SYNOPSIS
        Returns every trace of network or write code, or of a link to another tool, in scripts.
    #>
    param([Parameter(Mandatory = $true)][string[]]$Path)
    $commands = '^(Invoke-RestMethod|Invoke-WebRequest|irm|iwr|curl|curl\.exe|wget|Start-BitsTransfer|Test-NetConnection|Send-MailMessage|Invoke-Expression|iex|Add-Type|Start-Process|Invoke-Command|Install-Module|Install-PSResource|Save-Module)$|-(Mg|MgGraph|Ibr|AzureAD|Entra)\w*$|^(Restore|Undo)-|^(New|Update|Set|Remove)-IadTarget'
    foreach ($file in $Path) {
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
            if ($node -is [Management.Automation.Language.CommandAst]) { $name = $node.GetCommandName(); if ($name -and $name -match $commands -and -not ($graph -and $name -cin 'Invoke-MgGraphRequest', 'Connect-MgGraph', 'Disconnect-MgGraph', 'Get-MgContext', 'Get-MgGraphOption', 'Set-MgGraphOption')) { $text = $name } }
            elseif ($node -is [Management.Automation.Language.FunctionDefinitionAst]) { if ($node.Name -match $commands) { $text = $node.Name } }
            elseif ($node -is [Management.Automation.Language.TypeExpressionAst] -or $node -is [Management.Automation.Language.TypeConstraintAst]) { if ($node.TypeName.FullName -match '(^|\.)(Net\.|HttpClient|WebClient|TcpClient|Sockets)') { $text = $node.TypeName.FullName } }
            elseif ($node -is [Management.Automation.Language.StringConstantExpressionAst] -or $node -is [Management.Automation.Language.ExpandableStringExpressionAst]) { if ($node.Value -match $commands -and -not $graph) { $text = $node.Value } elseif ($node.Value -match 'graph\.microsoft\.(com|us)|login\.microsoftonline|IntuneBackupRecovery|Net\.WebClient|HttpClient|WinHttp|XMLHTTP' -and -not ($graph -and $node.Value -ceq 'graph.microsoft.com')) { $text = $node.Value } }
            if ($text) { '{0}:{1}: {2}' -f (Split-Path $file -Leaf), $node.Extent.StartLineNumber, $text }
        }
    }
}
Export-ModuleMember -Function *
