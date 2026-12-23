<#
.SYNOPSIS
    Offline checks of the network retries in the Windows PowerShell 5 Core module and of the Autopatch export wait.
    Graph is mocked: no network, authentication or tenant access.
.VERSION
1.0.0
#>
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$workRoot = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-Ps5Retry-{0}' -f [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $workRoot -Force | Out-Null
$global:SmartM365GlobalConfig = [pscustomobject]@{ ProfileKey = 'synthetic'; TenantKey = 'synthetic'; OrganizationKey = 'contoso'; MailTenantName = 'CONTOSO'; DataAllRootPath = $workRoot }
$global:LogTextFile = Join-Path $workRoot 'test.log'
Import-Module (Join-Path $root 'Modules\SmartM365.Core\Compatibility\WindowsPowerShell5\SmartM365-WindowsPowerShell5.psd1') -MinimumVersion '1.0.79' -Force
$module = Get-Module SmartM365-WindowsPowerShell5
$script:checks = 0
function Check([bool]$Condition, [string]$Message) { if (-not $Condition) { throw "FAILED: $Message" }; $script:checks++ }

try {
    & $module {
        $script:Answers = New-Object System.Collections.Queue
        $script:Calls = 0
        $script:Slept = @()
        $script:Logs = @()
        function script:Start-Sleep { param([int]$Seconds) $script:Slept += $Seconds }
        function script:WriteLog { param($Message, $Level) $script:Logs += [pscustomobject]@{ Message = $Message; Level = $Level } }
        function script:Next-Answer { $script:Calls++; $answer = $script:Answers.Dequeue(); if ($answer -is [Exception]) { throw $answer }; $answer }
        function script:Invoke-MgGraphRequest {
            [CmdletBinding()] param($Method, $Uri, $Body, $ContentType, $Headers, $OutputFilePath)
            $answer = Next-Answer
            if ($OutputFilePath) { [IO.File]::WriteAllText($OutputFilePath, [string]$answer) } else { $answer }
        }
        function script:Invoke-WebRequest { [CmdletBinding()] param($Method, $Uri, $Headers, $ContentType, $Body, $TimeoutSec, [switch]$UseBasicParsing) Next-Answer }
    }
    $run = {
        param($Answers, $Action, $Argument)
        & $module {
            param($Answers, $Action, $Argument)
            $script:Answers.Clear(); $script:Calls = 0; $script:Slept = @(); $script:Logs = @()
            foreach ($answer in $Answers) { $script:Answers.Enqueue($answer) }
            $value = $null; $failure = $null
            try {
                $value = switch ($Action) {
                    'rest' { Invoke-SmartM365GraphRestWithRetry -Method PUT -Uri 'https://graph.microsoft.test/v1.0/x' -Body 'x' -Operation 'Synthetic upload' }
                    'download' { Invoke-SmartM365GraphFileDownloadWithRetry -Uri 'https://graph.microsoft.test/v1.0/x/content' -OutputFilePath $Argument -Operation 'Synthetic download' }
                    'chunk' { Invoke-SmartM365SharePointLargeFileUpload -LocalFilePath $Argument -DriveId 'drive' -TargetPath 'folder/file.csv' }
                }
            } catch { $failure = $_.Exception }
            [pscustomobject]@{ Value = $value; Failure = $failure; Calls = $script:Calls; Slept = ($script:Slept -join ','); Logs = @($script:Logs) }
        } $Answers $Action $Argument
    }

    $nameFailure = New-Object Net.WebException ("The remote name could not be resolved: 'graph.microsoft.com'", [Net.WebExceptionStatus]::NameResolutionFailure)
    # Exact failure of 2026-12-20: Windows PowerShell hides the cause behind a generic HttpClient message.
    Add-Type -AssemblyName System.Net.Http
    $sending = New-Object Net.Http.HttpRequestException ('An error occurred while sending the request.', $nameFailure)
    $secretUrl = New-Object Net.Http.HttpRequestException ('No such host is known. PUT https://contoso.sharepoint.com/upload?tempauth=SECRET', $nameFailure)
    $trust = New-Object InvalidOperationException 'Synthetic permanent failure.'
    $forbidden = New-Object Exception 'Forbidden'
    $response = New-Object Net.Http.HttpResponseMessage ([Net.HttpStatusCode]::Forbidden)
    $forbidden | Add-Member -NotePropertyName Response -NotePropertyValue $response
    $ok = [pscustomobject]@{ id = 'item'; webUrl = 'https://contoso.sharepoint.test/item' }
    $target = Join-Path $workRoot 'download.bin'

    $r = & $run @($sending, $ok) 'rest'
    Check ($null -eq $r.Failure -and $r.Value.id -eq 'item' -and $r.Calls -eq 2 -and $r.Slept -eq '15') 'A connection failure was not retried by the Graph request.'
    Check (@($r.Logs | Where-Object { $_.Message -match 'attempt 1/4.*Reason=An error occurred while sending the request\. The remote name could not be resolved' }).Count -eq 1) 'The Graph retry warning does not name the root cause.'
    $r = & $run @($nameFailure, $nameFailure, $nameFailure, $nameFailure) 'rest'
    Check ($null -ne $r.Failure -and $r.Calls -eq 4 -and $r.Slept -eq '15,30,45') 'A lasting DNS failure did not stop after four attempts.'
    $r = & $run @($trust, $ok) 'rest'
    Check ($null -ne $r.Failure -and $r.Calls -eq 1) 'A permanent failure was retried by the Graph request.'
    $r = & $run @($forbidden, $ok) 'rest'
    Check ($null -ne $r.Failure -and $r.Calls -eq 1 -and $r.Failure.Data['StatusCode'] -eq 403) 'A 403 was retried by the Graph request.'
    $r = & $run @($secretUrl, $ok) 'rest'
    Check ($r.Calls -eq 2 -and (@($r.Logs.Message) -join ' ') -notmatch 'SECRET|/upload') 'A retry warning logged an upload-session URL.'

    $r = & $run @($sending, $nameFailure, 'content') 'download' $target
    Check ($null -eq $r.Failure -and $r.Calls -eq 3 -and $r.Slept -eq '15,30' -and [IO.File]::ReadAllText($target) -eq 'content') 'The manifest download was not retried to success.'
    $r = & $run @($sending, $sending, $sending, $sending) 'download' $target
    Check ($null -ne $r.Failure -and $r.Calls -eq 4) 'A lasting download failure did not stop after four attempts.'
    $r = & $run @($forbidden, 'content') 'download' $target
    Check ($null -ne $r.Failure -and $r.Calls -eq 1) 'A 403 download was retried.'

    $source = Join-Path $workRoot 'source.csv'; [IO.File]::WriteAllText($source, 'a,b')
    $session = [pscustomobject]@{ uploadUrl = 'https://contoso.sharepoint.test/upload?tempauth=SECRET' }
    $stored = [pscustomobject]@{ StatusCode = 201; Content = '{"id":"item"}' }
    $r = & $run @($session, $nameFailure, $stored) 'chunk' $source
    Check ($null -eq $r.Failure -and $r.Calls -eq 3 -and $r.Slept -eq '10' -and (@($r.Logs.Message) -join ' ') -match 'chunk upload transient failure.*Reason=\S') 'A chunk upload did not survive a DNS failure.'

    $modulePath = Join-Path $root 'Modules\SmartM365.Core\Compatibility\WindowsPowerShell5\SmartM365-WindowsPowerShell5.psm1'
    $tokens = $null; $errors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile($modulePath, [ref]$tokens, [ref]$errors)
    $direct = @($ast.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Invoke-MgGraphRequest' -and $n.Extent.Text -match 'OutputFilePath' }, $true))
    Check ($direct.Count -eq 1 -and $direct[0].Extent.Text -match '\$OutputFilePath') 'A SharePoint download bypasses the retry helper.'

    # Autopatch: the wait limit is configurable, 3600 s by default, and reaches the export loop.
    $autopatch = Join-Path $root 'SmartInventory\M365Inventory\IntuneInventory\WindowsUpdate\AutopatchAlerts\SmartM365-Intune-WindowsAutopatch-Alerts-Inventory.ps1'
    $text = [IO.File]::ReadAllText($autopatch)
    Check ($text -match "-Name 'ExportTimeoutSeconds' -DefaultValue 3600" -and $text -match 'Wait-ExportJob -JobId \$job\.id -TimeoutSeconds \$ExportTimeoutSeconds') 'The Autopatch export wait limit is not 3600 s or is not passed to the wait loop.'
    $template = Get-Content -LiteralPath ($autopatch -replace '\.ps1$', '.local.json.template') -Raw | ConvertFrom-Json
    Check ($template.ExportTimeoutSeconds -eq 3600) 'The Autopatch template does not document ExportTimeoutSeconds.'

    "PASS: $script:checks Windows PowerShell 5 network retry and Autopatch wait checks; PowerShell $($PSVersionTable.PSVersion)."
}
finally {
    Remove-Module SmartM365-WindowsPowerShell5 -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $workRoot -Recurse -Force -ErrorAction SilentlyContinue
}
