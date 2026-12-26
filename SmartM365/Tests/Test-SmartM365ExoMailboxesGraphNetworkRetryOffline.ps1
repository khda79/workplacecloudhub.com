<#
.SYNOPSIS
Offline tests for the Graph retries of the EXO mailboxes inventory during a network or DNS outage.
.DESCRIPTION
Runs Invoke-GraphSafe extracted from the collector with synthetic failures and no real wait. No connection is made.
.VERSION
1.0.0
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$collectorPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'SmartInventory/ExchangeInventory/Mailboxes/SmartM365-EXO-Mailboxes-Inventory.ps1'
$tokens = $null; $parseErrors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile($collectorPath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw 'Collector source failed parsing.' }
foreach ($name in 'Test-GraphNetworkFailure', 'Invoke-GraphSafe', 'Get-GraphUserDetails') {
    $node = $ast.Find({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
    if (-not $node) { throw "Function not found: $name" }
    . ([scriptblock]::Create($node.Extent.Text))
}

$script:checks = 0
function Assert-Check {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
    $script:checks++
}
function Start-Sleep { param([double]$Seconds) $script:sleeps.Add($Seconds) }
function WriteLog { param($Message, $Level) $script:logs.Add("$Level $Message") }
function Add-PerfSeconds { param($Key, $Seconds) }
function Log-GraphHttpError { param($ExceptionObj, $Context) }
function Invoke-Case {
    param([int]$Failures, [scriptblock]$Failure, [int]$Budget = 1800)
    $script:calls = 0; $script:failures = $Failures; $script:failure = $Failure
    $script:sleeps = [System.Collections.Generic.List[double]]::new(); $script:logs = [System.Collections.Generic.List[string]]::new()
    $script:GraphNetworkRetryBudgetSeconds = $Budget
    Invoke-GraphSafe -Context 'synthetic' -ScriptBlock {
        $script:calls++
        if ($script:calls -le $script:failures) { & $script:failure }
        'user'
    }
}
$dns = { throw [System.Net.Http.HttpRequestException]::new('An error occurred.', [System.Net.Sockets.SocketException]::new(11001)) }
$dnsText = { throw 'The requested name is valid, but no data of the requested type was found. (graph.example.test:443)' }

$r = Invoke-Case -Failures 0 -Failure $dns
Assert-Check ($r -eq 'user' -and $script:sleeps.Count -eq 0 -and $script:logs.Count -eq 0) 'A direct success must not wait or log.'

$r = Invoke-Case -Failures 7 -Failure $dns
Assert-Check ($r -eq 'user' -and ($script:sleeps -join ',') -eq '2,4,8,16,32,60,60') "A three-minute outage must be survived: $($script:sleeps -join ',')"
Assert-Check ($script:GraphNetworkRetryBudgetSeconds -eq 1648 -and $script:GraphSafeLastError -eq '') 'Only the extra waits must use the budget, and a recovered call must leave no error.'
Assert-Check (@($script:logs | Where-Object { $_ -like 'INFO Graph call recovered in synthetic after 7 failed*' }).Count -eq 1) 'The recovery must be logged.'

$r = Invoke-Case -Failures 5 -Failure $dnsText
Assert-Check ($r -eq 'user' -and $script:calls -eq 6) 'A DNS failure known only by its text must get the extra attempts.'

$r = Invoke-Case -Failures 99 -Failure $dns
Assert-Check ($null -eq $r -and $script:calls -eq 8 -and $script:GraphSafeLastError) 'A lasting outage must stop after eight attempts and keep its cause.'

$r = Invoke-Case -Failures 99 -Failure $dns -Budget 10
Assert-Check ($null -eq $r -and $script:calls -eq 5) 'An exhausted budget must fall back to the five standard attempts.'

$r = Invoke-Case -Failures 99 -Failure { throw 'Insufficient privileges to complete the operation.' }
Assert-Check ($null -eq $r -and $script:calls -eq 5 -and ($script:sleeps -join ',') -eq '2,4,8,16' -and $script:GraphNetworkRetryBudgetSeconds -eq 1800) 'Other errors must keep the previous retries.'

$r = Invoke-Case -Failures 99 -Failure { throw '429 TooManyRequests' }
Assert-Check ($null -eq $r -and $script:calls -eq 5 -and ($script:sleeps -join ',') -eq '60,120,120,120') 'Throttling must keep the previous back-off.'

function Get-MgUser { [CmdletBinding()] param($UserId, $Property) & $script:userRead }
$script:userRead = { throw 'No such host is known. (graph.example.test:443)' }
$script:GraphNetworkRetryBudgetSeconds = 0
Assert-Check ($null -eq (Get-GraphUserDetails -UserId 'user') -and $script:GraphSafeLastError -match 'No such host') 'An unread user must expose the cause to the mailbox loop.'

# Run the real reporting block of the mailbox loop.
$reportNode = $ast.Find({ param($n) $n -is [Management.Automation.Language.IfStatementAst] -and $n.Clauses[0].Item1.Extent.Text -like '-not $graphData -and $script:GraphSafeLastError*' }, $true)
if (-not $reportNode) { throw 'Unread user reporting block not found.' }
$report = [scriptblock]::Create($reportNode.Extent.Text)
$mb = [pscustomobject]@{ UserPrincipalName = 'user@example.test' }; $graphData = $null
$errors = @(); $graphUnreadUsers = [System.Collections.Generic.List[string]]::new()
. $report
Assert-Check ($graphUnreadUsers.Count -eq 1 -and $errors.Count -eq 1 -and $errors[0].Error -match 'No such host') 'An unread user must be listed with its cause.'
$script:GraphSafeLastError = "[Request_ResourceNotFound] : Resource 'x' does not exist"
. $report
Assert-Check ($graphUnreadUsers.Count -eq 1 -and $errors.Count -eq 1) 'A user absent from Entra ID must not be reported as unread.'
$script:GraphSafeLastError = ''
. $report
Assert-Check ($errors.Count -eq 1) 'A read without error must not be reported.'

"PASS: $script:checks Graph network retry checks; PowerShell $($PSVersionTable.PSVersion)."
