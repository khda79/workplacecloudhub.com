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
foreach ($name in 'Core', 'Catalog', 'Protection', 'Privacy', 'Collect', 'Facts', 'Rules', 'Recommend', 'Decisions', 'Assessment', 'Document', 'Ooxml', 'Docx', 'Xlsx') { Import-Module (Join-Path $script:Root "SmartM365.IntuneAssessmentDesign.$name.psm1") -Global }

function Get-TestSource { return (Read-IadJsonFile -Path (Join-Path $script:Root 'Tests\Fixtures\ContosoSource.json')) }
function Get-TestType { param($Source, [string]$Key) return ($Source.types | Where-Object key -EQ $Key) }

function New-TestCollection {
    # Writes a source and reads it back.
    param([Parameter(Mandatory = $true)]$Source, [Parameter(Mandatory = $true)][string]$Folder, $Protection)
    $path = Join-Path $Folder ([guid]::NewGuid().ToString('N') + $(if ($Protection) { '.iadenc' } else { '' }))
    [void](New-IadCollection -Source $Source -Path $path -Protection $Protection)
    return (Read-IadCollection -Path $path -Protection $Protection)
}
function New-TestAssessment { param([Parameter(Mandatory = $true)]$Source, [Parameter(Mandatory = $true)][string]$Folder) return (New-IadAssessment -Collection (New-TestCollection -Source $Source -Folder $Folder) -RuleSet (Get-IadRuleSet)) }
function Get-TestResult { param($Assessment, [string]$RuleId) return ($Assessment.findings | Where-Object ruleId -EQ $RuleId) }

function Set-TestEverythingElseEmpty {
    # Declares the types not handled yet as empty: only then can an absence be proved.
    param($Source)
    $Source.types = @($Source.types) + @((Get-IadCatalog).typesNotReadYet | ForEach-Object { [pscustomobject]@{ key = $_.key; state = 'Empty' } })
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
        foreach ($node in $ast.FindAll({ $true }, $true)) {
            $text = ''
            if ($node -is [Management.Automation.Language.CommandAst]) { $name = $node.GetCommandName(); if ($name -and $name -match $commands) { $text = $name } }
            elseif ($node -is [Management.Automation.Language.FunctionDefinitionAst]) { if ($node.Name -match $commands) { $text = $node.Name } }
            elseif ($node -is [Management.Automation.Language.TypeExpressionAst] -or $node -is [Management.Automation.Language.TypeConstraintAst]) { if ($node.TypeName.FullName -match '(^|\.)(Net\.|HttpClient|WebClient|TcpClient|Sockets)') { $text = $node.TypeName.FullName } }
            elseif ($node -is [Management.Automation.Language.StringConstantExpressionAst] -or $node -is [Management.Automation.Language.ExpandableStringExpressionAst]) { if ($node.Value -match 'graph\.microsoft\.(com|us)|login\.microsoftonline|IntuneBackupRecovery|Net\.WebClient|HttpClient|WinHttp|XMLHTTP') { $text = $node.Value } }
            if ($text) { '{0}:{1}: {2}' -f (Split-Path $file -Leaf), $node.Extent.StartLineNumber, $text }
        }
    }
}
Export-ModuleMember -Function *
