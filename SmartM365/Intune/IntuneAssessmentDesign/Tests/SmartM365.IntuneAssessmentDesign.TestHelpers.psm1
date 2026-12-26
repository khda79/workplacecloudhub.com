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
