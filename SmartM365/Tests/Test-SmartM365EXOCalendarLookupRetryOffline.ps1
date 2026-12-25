<#
.SYNOPSIS
Offline tests for the Exchange Online calendar lookup: transient failures are retried and never reported as a missing calendar.
.DESCRIPTION
Runs the worker functions extracted from the collector with synthetic Exchange cmdlets. No connection is made.
.VERSION
1.0.0
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$collectorPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'SmartInventory/ExchangeInventory/CalendarPermissions/SmartM365-EXO-Mailboxes-CalPerm_Inventory.ps1'
$tokens = $null; $parseErrors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile($collectorPath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw 'Collector source failed parsing.' }
foreach ($name in 'Get-WorkerPermissionPropertyValue','ConvertTo-WorkerPermissionKeyComponent','New-WorkerCalendarPermissionRow',
    'ConvertTo-WorkerErrorText','New-WorkerCalendarStatusRow','Invoke-WorkerFolderPermissionQuery','Invoke-WorkerCalendarLookup') {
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
function Start-Sleep { param([int]$Seconds) $script:sleeps.Add($Seconds) }
function Get-EXOMailboxFolderStatistics {
    [CmdletBinding()] param($Identity, $FolderScope)
    $script:statsCalls++
    & $script:stats $script:statsCalls
}
function Get-MailboxFolderPermission {
    [CmdletBinding()] param($Identity)
    & $script:permission $Identity $script:statsCalls
}
function Invoke-Case {
    param([scriptblock]$Stats, [scriptblock]$Permission, [int]$Budget = 1800)
    $script:stats = $Stats; $script:permission = $Permission
    $script:statsCalls = 0; $script:sleeps = [System.Collections.Generic.List[int]]::new()
    $script:state = @{ RemainingSeconds = $Budget }
    Invoke-WorkerCalendarLookup -RetryState $script:state -Mailbox ([pscustomobject]@{
        PrimarySmtpAddress = 'user@example.test'; UserPrincipalName = 'user@example.test'; ExchangeGuid = [guid]::NewGuid() })
}
$grant = [pscustomobject]@{ User = 'Delegate'; AccessRights = @('Editor') }
$folder = [pscustomobject]@{ FolderType = 'Calendar'; FolderPath = '/Agenda'; ItemsInFolder = 3 }
$notFound = { throw "The operation couldn't be performed because the folder couldn't be found." }

$r = Invoke-Case -Stats { throw 'not expected' } -Permission { $grant }
Assert-Check ($r.Query.Found -and $r.Query.Rows.Count -eq 1 -and $script:statsCalls -eq 0 -and $script:sleeps.Count -eq 0) 'A direct hit must not query statistics or wait.'

$r = Invoke-Case -Stats { $folder } -Permission { param($id) if ($id -like '*:\Agenda') { $grant } else { & $notFound } }
Assert-Check ($r.Query.Found -and $r.Query.FolderName -eq 'Agenda' -and $script:sleeps.Count -eq 0 -and -not $r.RecoveredFrom) 'A localized calendar must be found without a retry.'

$r = Invoke-Case -Stats { param($n) if ($n -eq 1) { throw "Server`r`n side error" } else { $folder } } -Permission { param($id, $n) if ($id -like '*:\Agenda' -and $n -ge 2) { $grant } else { & $notFound } }
Assert-Check ($r.Query.Found -and $r.Attempts -eq 2 -and ($script:sleeps -join ',') -eq '10') 'A transient statistics failure must be retried.'
Assert-Check ($r.RecoveredFrom -eq 'folder list could not be read: Server side error') "The recovered cause must be kept: $($r.RecoveredFrom)"

$r = Invoke-Case -Stats { throw 'Server side error' } -Permission $notFound
Assert-Check (-not $r.Query.Found -and -not $r.ConfirmedMissing -and $r.Attempts -eq 3 -and ($script:sleeps -join ',') -eq '10,30') 'A persistent failure must not be a missing calendar.'
Assert-Check ($r.Reason -match 'Server side error' -and $script:state.RemainingSeconds -eq 1760) 'The failure cause or the wait budget is wrong.'

$r = Invoke-Case -Stats { $folder } -Permission { throw 'Access timeout' }
Assert-Check (-not $r.ConfirmedMissing -and $r.Reason -match "folder 'Agenda' could not be read: Access timeout") 'An existing calendar with unreadable permissions must be an error.'

$r = Invoke-Case -Stats { } -Permission $notFound
Assert-Check ($r.ConfirmedMissing -and $r.Attempts -eq 2 -and ($script:sleeps -join ',') -eq '10') 'An empty folder list seen twice must be a missing calendar.'

$r = Invoke-Case -Stats { param($n) if ($n -gt 1) { $folder } } -Permission { param($id, $n) if ($id -like '*:\Agenda' -and $n -ge 2) { $grant } else { & $notFound } }
Assert-Check ($r.Query.Found -and -not $r.ConfirmedMissing) 'A calendar returned at the second attempt must be kept.'

$r = Invoke-Case -Stats { throw 'Outage' } -Permission $notFound -Budget 5
Assert-Check ($r.Attempts -eq 1 -and $script:sleeps.Count -eq 0 -and -not $r.ConfirmedMissing) 'An exhausted wait budget must stop the retries.'

$source = Get-Content -LiteralPath $collectorPath -Raw
Assert-Check ($source -match '(?s)-not \$query\.Found -and -not \$lookup\.ConfirmedMissing\) \{\s*\$lookupError = ' -and $source -match 'Error = \$lookupError') 'Unconfirmed lookups must go to the error export.'
Assert-Check ($source -notmatch 'catch \{\}\s*\}\s*\}\s*return \[pscustomobject\]@\{ Found = \$false') 'The permission query must keep the Exchange error.'

"PASS: $script:checks calendar lookup checks; PowerShell $($PSVersionTable.PSVersion)."
