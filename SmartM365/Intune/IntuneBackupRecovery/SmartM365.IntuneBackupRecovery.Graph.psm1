#Requires -Version 7.5
<#
.SYNOPSIS
    Microsoft Graph client for Smart Intune Backup & Recovery: connection, requests,
    throttling retries and pagination.

.DESCRIPTION
    Depends only on Microsoft.Graph.Authentication (Connect-MgGraph, Invoke-MgGraphRequest).
    Responses are requested as raw JSON and parsed with -DateKind String, so timestamps are
    saved exactly as Graph returned them.

    The transport (the function that sends one HTTP request) can be replaced with
    Set-IbrGraphTransport: offline tests serve anonymized fixtures through it, so no
    network request is sent.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local

$script:IbrRestoreLoginByWam = $false
$script:IbrGraphTransport = $null
$script:IbrGraphSettings = @{
    BaseUri         = 'https://graph.microsoft.com/beta'
    V1BaseUri       = 'https://graph.microsoft.com/v1.0'
    MaxRetries      = 5
    SleepMultiplier = 1.0
}
$script:IbrRetryableGraphStatus = @(429, 503, 504)
$script:IbrHttpStatusNames = @{
    BadRequest = 400; Unauthorized = 401; Forbidden = 403; NotFound = 404; Conflict = 409
    TooManyRequests = 429; InternalServerError = 500; BadGateway = 502; ServiceUnavailable = 503; GatewayTimeout = 504
}

#region Settings and transport

function Set-IbrGraphSettings {
    [CmdletBinding()]
    param(
        [string]$BaseUri,
        [string]$V1BaseUri,
        [ValidateRange(-1, 20)][int]$MaxRetries = -1,
        # 0 disables waits between retries (tests only).
        [ValidateRange(-1.0, 10.0)][double]$SleepMultiplier = -1.0
    )

    if ($BaseUri) { $script:IbrGraphSettings.BaseUri = $BaseUri.TrimEnd('/') }
    if ($V1BaseUri) { $script:IbrGraphSettings.V1BaseUri = $V1BaseUri.TrimEnd('/') }
    if ($MaxRetries -ge 0) { $script:IbrGraphSettings.MaxRetries = $MaxRetries }
    if ($SleepMultiplier -ge 0) { $script:IbrGraphSettings.SleepMultiplier = $SleepMultiplier }
}

function Get-IbrGraphSettings {
    [CmdletBinding()]
    param()
    return [pscustomobject]$script:IbrGraphSettings
}

function Set-IbrGraphTransport {
    <#
    .SYNOPSIS
        Replaces the HTTP transport. The scriptblock receives Method, Uri and Body (JSON or $null)
        and returns the response body as JSON text. $null restores Invoke-MgGraphRequest.
    #>
    [CmdletBinding()]
    param([AllowNull()][scriptblock]$Transport)
    $script:IbrGraphTransport = $Transport
}

function Invoke-IbrGraphRawRequest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Method,
        [Parameter(Mandatory = $true)][string]$Uri,
        [AllowNull()][string]$Body
    )

    if ($null -ne $script:IbrGraphTransport) { return (& $script:IbrGraphTransport $Method $Uri $Body) }
    if ($null -ne $Body) {
        return Invoke-MgGraphRequest -Method $Method -Uri $Uri -Body $Body -ContentType 'application/json' -OutputType Json -ErrorAction Stop
    }
    return Invoke-MgGraphRequest -Method $Method -Uri $Uri -OutputType Json -ErrorAction Stop
}

#endregion

#region Connection

function Assert-IbrGraphModule {
    [CmdletBinding()]
    param()
    if (-not (Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication')) {
        throw 'Required module Microsoft.Graph.Authentication is not installed. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
}

function Get-IbrGraphContext {
    [CmdletBinding()]
    param()
    try { return (Get-MgContext -ErrorAction SilentlyContinue) } catch { return $null }
}

function Resolve-IbrSignInMode {
    <#
    .SYNOPSIS
        Returns the effective sign-in mode: Certificate, DeviceCode, Browser or Wam.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$TenantProfile, [switch]$UseDeviceCode)

    if ([string]$TenantProfile.AuthMode -eq 'Certificate') { return 'Certificate' }
    if ($UseDeviceCode) { return 'DeviceCode' }
    $mode = [string]$TenantProfile.DelegatedSignIn
    if (-not $mode -or $mode -eq 'Auto') { $mode = if ([string]$TenantProfile.ClientId) { 'Browser' } else { 'Wam' } }
    return $mode
}

function Disconnect-IbrGraph {
    [CmdletBinding()]
    param()
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null }
    catch { Write-Verbose 'No Microsoft Graph session required disconnection.' }
    if ($script:IbrRestoreLoginByWam) {
        try { Set-MgGraphOption -DisableLoginByWAM $false }
        catch { Write-IbrLog ("Unable to restore the Microsoft Graph DisableLoginByWAM option: {0}" -f $_.Exception.Message) -Level WARN }
        $script:IbrRestoreLoginByWam = $false
    }
}

function Connect-IbrGraph {
    <#
    .SYNOPSIS
        Disconnects any existing Graph session, then connects with the tenant profile
        (delegated interactive or application certificate) and checks the tenant.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$TenantProfile,
        [Parameter(Mandatory = $true)][string[]]$Scopes,
        [switch]$UseDeviceCode
    )

    Assert-IbrGraphModule
    Disconnect-IbrGraph

    $signIn = Resolve-IbrSignInMode -TenantProfile $TenantProfile -UseDeviceCode:$UseDeviceCode
    $parameters = @{ NoWelcome = $true; ContextScope = 'Process'; ErrorAction = 'Stop'; TenantId = [string]$TenantProfile.TenantId }
    if ($signIn -eq 'Certificate') {
        $parameters.ClientId = [string]$TenantProfile.ClientId
        $parameters.CertificateThumbprint = [string]$TenantProfile.CertificateThumbprint
    }
    else {
        $parameters.Scopes = $Scopes
        if ([string]$TenantProfile.ClientId) { $parameters.ClientId = [string]$TenantProfile.ClientId }
        if ($signIn -eq 'DeviceCode') { $parameters.UseDeviceCode = $true }
    }
    if ($signIn -eq 'Browser') {
        $module = Get-Module -Name 'Microsoft.Graph.Authentication' | Sort-Object Version -Descending | Select-Object -First 1
        if ($module -and $module.Version -lt [version]'2.35.1') { throw "DelegatedSignIn=Browser requires Microsoft.Graph.Authentication 2.35.1 or later (loaded: $($module.Version))." }
        if (-not [bool](Get-MgGraphOption).DisableLoginByWAM) {
            Set-MgGraphOption -DisableLoginByWAM $true
            $script:IbrRestoreLoginByWam = $true
        }
    }
    if ($signIn -eq 'Wam') {
        Write-IbrLog 'Sign-in uses the Web Account Manager broker (default Microsoft Graph PowerShell client). Prefer DelegatedSignIn=Browser with your own ClientId.' -Level WARN
    }
    Write-IbrLog ("Connecting to Microsoft Graph. Tenant profile={0}; SignIn={1}; Scopes={2}" -f $TenantProfile.Name, $signIn, ($Scopes -join ', '))

    try { Connect-MgGraph @parameters | Out-Null }
    catch {
        if ($script:IbrRestoreLoginByWam) { Disconnect-IbrGraph }
        $exception = $_.Exception
        if ($exception -is [Management.Automation.ActionPreferenceStopException] -and $exception.ErrorRecord -and $exception.ErrorRecord.Exception) { $exception = $exception.ErrorRecord.Exception }
        throw [InvalidOperationException]::new(("[Connect] Sign-in to tenant profile '{0}' failed or was canceled: {1}" -f $TenantProfile.Name, $exception.Message), $_.Exception)
    }
    $context = Get-IbrGraphContext
    if ($null -eq $context) { throw 'Microsoft Graph connection failed: no context was returned.' }
    if ([string]$TenantProfile.TenantIdKind -eq 'Guid' -and [string]$context.TenantId -ne [string]$TenantProfile.TenantId) {
        Disconnect-IbrGraph
        throw ("Connected tenant {0} does not match the tenant profile {1}." -f $context.TenantId, $TenantProfile.Name)
    }

    $granted = @($context.Scopes)
    if ($signIn -ne 'Certificate') {
        $missing = @($Scopes | Where-Object { $_ -notin $granted -and ($_ -replace '\.Read\.All$', '.ReadWrite.All') -notin $granted })
        if ($missing.Count -gt 0) { Write-IbrLog ("Granted permissions do not include: {0}. Requests for the related types may fail with 403." -f ($missing -join ', ')) -Level WARN }
    }
    $identity = if ($context.Account) { [string]$context.Account } else { 'application ' + [string]$context.ClientId }
    Write-IbrLog ("Connected to Microsoft Graph. TenantId={0}; Identity={1}; AuthType={2}" -f $context.TenantId, $identity, $context.AuthType)
    return [pscustomobject]@{
        TenantId = [string]$context.TenantId
        Identity = $identity
        AuthType = [string]$context.AuthType
        Scopes   = $granted
    }
}

#endregion

#region Requests

function Start-IbrSleep {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][double]$Seconds)
    $effective = $Seconds * [double]$script:IbrGraphSettings.SleepMultiplier
    if ($effective -gt 0) { Start-Sleep -Milliseconds ([int]($effective * 1000)) }
}

function Get-IbrHttpErrorInfo {
    <#
    .SYNOPSIS
        Extracts HTTP status, Retry-After, message and request id from a Graph SDK error.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$ErrorRecord)

    $exception = if ($ErrorRecord -is [Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    $statusCode = 0
    $retryAfter = $null
    $requestId = ''
    $message = [string]$exception.Message

    $current = $exception
    while ($null -ne $current -and $statusCode -eq 0) {
        $responseProperty = $current.PSObject.Properties['Response']
        if ($null -ne $responseProperty -and $null -ne $responseProperty.Value) {
            $response = $responseProperty.Value
            if ($response.PSObject.Properties['StatusCode']) { $statusCode = [int]$response.StatusCode }
            if ($response.PSObject.Properties['Headers'] -and $null -ne $response.Headers) {
                $header = $response.Headers.PSObject.Properties['RetryAfter']
                if ($null -ne $header -and $null -ne $header.Value) {
                    if ($null -ne $header.Value.Delta) { $retryAfter = [int][Math]::Ceiling($header.Value.Delta.TotalSeconds) }
                    elseif ($null -ne $header.Value.Date) { $retryAfter = [int][Math]::Max(0, [Math]::Ceiling(($header.Value.Date - [datetimeoffset]::UtcNow).TotalSeconds)) }
                }
            }
        }
        $current = $current.InnerException
    }

    if ($statusCode -eq 0) {
        $statusLine = [regex]::Match($message, '(?m)^HTTP/\d(\.\d)?\s+(?<Code>[1-5]\d\d)\b')
        $numeric = [regex]::Match($message, '\b(4\d\d|5\d\d)\b')
        $named = [regex]::Match($message, '\b(' + (($script:IbrHttpStatusNames.Keys | Sort-Object) -join '|') + ')\b')
        if ($statusLine.Success) { $statusCode = [int]$statusLine.Groups['Code'].Value }
        elseif ($named.Success) { $statusCode = $script:IbrHttpStatusNames[$named.Value] }
        elseif ($numeric.Success) { $statusCode = [int]$numeric.Value }
    }

    $details = ''
    if ($ErrorRecord -is [Management.Automation.ErrorRecord] -and $null -ne $ErrorRecord.ErrorDetails) { $details = [string]$ErrorRecord.ErrorDetails.Message }
    $jsonStart = $message.IndexOf('{"error"')
    if (-not $details -and $jsonStart -ge 0) { $details = $message.Substring($jsonStart).Trim() }
    $headerRequestId = [regex]::Match($message, '(?im)^request-id:\s*(?<Id>[0-9a-f-]{36})\s*$')
    if ($headerRequestId.Success) { $requestId = $headerRequestId.Groups['Id'].Value }
    if ($details) {
        try {
            $parsed = $details | ConvertFrom-Json -ErrorAction Stop
            if ($parsed.PSObject.Properties['error']) {
                if ($parsed.error.PSObject.Properties['message'] -and $parsed.error.message) { $message = [string]$parsed.error.message }
                if ($parsed.error.PSObject.Properties['innerError'] -and $parsed.error.innerError.PSObject.Properties['request-id']) { $requestId = [string]$parsed.error.innerError.'request-id' }
            }
        }
        catch { $message = $details }
    }
    elseif ($message -match '\r?\n') {
        $message = ([regex]::Split($message, '\r?\n') | Where-Object { $_.Trim() } | Select-Object -First 1).Trim()
    }

    return [pscustomobject]@{ StatusCode = $statusCode; RetryAfterSeconds = $retryAfter; Message = $message; RequestId = $requestId }
}

function Get-IbrRetryDelaySeconds {
    [CmdletBinding()]
    param([int]$Attempt, [AllowNull()]$RetryAfterSeconds)
    if ($null -ne $RetryAfterSeconds -and [int]$RetryAfterSeconds -gt 0) { return [Math]::Min(300, [int]$RetryAfterSeconds) }
    return [Math]::Min(60, [Math]::Pow(2, $Attempt))
}

function Resolve-IbrGraphUri {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Uri, [ValidateSet('beta', 'v1.0')][string]$Api = 'beta')

    if ($Uri -match '^https://') { return $Uri }
    $base = if ($Api -eq 'v1.0') { $script:IbrGraphSettings.V1BaseUri } else { $script:IbrGraphSettings.BaseUri }
    return $base + '/' + $Uri.TrimStart('/')
}

function New-IbrGraphRequestException {
    param([string]$Message, [int]$StatusCode, [Exception]$InnerException)
    $exception = [InvalidOperationException]::new($Message, $InnerException)
    $exception.Data['StatusCode'] = $StatusCode
    return $exception
}

function Invoke-IbrGraphRequest {
    <#
    .SYNOPSIS
        Sends a Graph REST request with throttling retries; returns the parsed response.
        Errors carry the HTTP status in Exception.Data['StatusCode'] and name the step.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][ValidateSet('GET', 'POST', 'PATCH', 'PUT', 'DELETE')][string]$Method,
        [Parameter(Mandatory = $true)][string]$Uri,
        [ValidateSet('beta', 'v1.0')][string]$Api = 'beta',
        $Body,
        [string]$Step = 'Graph',
        [int]$MaxRetries = -1
    )

    if ($MaxRetries -lt 0) { $MaxRetries = [int]$script:IbrGraphSettings.MaxRetries }
    $fullUri = Resolve-IbrGraphUri -Uri $Uri -Api $Api
    $json = if ($PSBoundParameters.ContainsKey('Body')) { ConvertTo-IbrJson -InputObject $Body -Compress } else { $null }

    for ($attempt = 1; ; $attempt++) {
        try {
            $response = Invoke-IbrGraphRawRequest -Method $Method -Uri $fullUri -Body $json
            if ($null -eq $response) { return $null }
            if ($response -is [string]) { return (ConvertFrom-IbrJson -Json $response) }
            return $response
        }
        catch {
            $info = Get-IbrHttpErrorInfo -ErrorRecord $_
            $path = ([Uri]$fullUri).AbsolutePath
            if ($info.StatusCode -in $script:IbrRetryableGraphStatus -and $attempt -le $MaxRetries) {
                $delay = Get-IbrRetryDelaySeconds -Attempt $attempt -RetryAfterSeconds $info.RetryAfterSeconds
                Write-IbrLog ("[{0}] {1} {2} returned HTTP {3}. Retry {4}/{5} in {6} s." -f $Step, $Method, $path, $info.StatusCode, $attempt, $MaxRetries, $delay) -Level WARN
                Start-IbrSleep -Seconds $delay
                continue
            }
            $statusText = if ($info.StatusCode) { "HTTP $($info.StatusCode)" } else { 'no HTTP status' }
            $requestText = if ($info.RequestId) { " RequestId=$($info.RequestId)." } else { '' }
            throw (New-IbrGraphRequestException -Message ("[{0}] {1} {2} failed ({3}): {4}{5}" -f $Step, $Method, $path, $statusText, $info.Message, $requestText) -StatusCode $info.StatusCode -InnerException $_.Exception)
        }
    }
}

function Get-IbrGraphCollection {
    <#
    .SYNOPSIS
        Reads every page of a Graph collection through @odata.nextLink.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Uri,
        [ValidateSet('beta', 'v1.0')][string]$Api = 'beta',
        [string]$Step = 'Graph'
    )

    $items = [Collections.Generic.List[object]]::new()
    $visited = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $next = Resolve-IbrGraphUri -Uri $Uri -Api $Api
    while (-not [string]::IsNullOrWhiteSpace($next)) {
        if (-not $visited.Add($next)) { throw "[$Step] Graph returned the same @odata.nextLink twice; paging stopped." }
        $page = Invoke-IbrGraphRequest -Method GET -Uri $next -Api $Api -Step $Step
        if ($null -eq $page) { break }
        $values = $page.PSObject.Properties['value']
        if ($null -eq $values) { throw "[$Step] The response of $Uri is not a collection (no value property)." }
        foreach ($item in @($values.Value)) { if ($null -ne $item) { $items.Add($item) } }
        $next = if ($page.PSObject.Properties['@odata.nextLink']) { [string]$page.'@odata.nextLink' } else { '' }
    }
    # Callers wrap the call in @(...) to always get an array.
    return $items.ToArray()
}

function Get-IbrGraphErrorStatus {
    <#
    .SYNOPSIS
        Returns the HTTP status attached to an exception thrown by Invoke-IbrGraphRequest (0 when none).
    #>
    [CmdletBinding()]
    [OutputType([int])]
    param([Parameter(Mandatory = $true)]$ErrorRecord)
    $exception = if ($ErrorRecord -is [Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    while ($null -ne $exception) {
        if ($exception.Data.Contains('StatusCode')) { return [int]$exception.Data['StatusCode'] }
        $exception = $exception.InnerException
    }
    return 0
}

#endregion

Export-ModuleMember -Function @(
    'Set-IbrGraphSettings', 'Get-IbrGraphSettings', 'Set-IbrGraphTransport',
    'Assert-IbrGraphModule', 'Get-IbrGraphContext', 'Resolve-IbrSignInMode', 'Disconnect-IbrGraph', 'Connect-IbrGraph',
    'Get-IbrHttpErrorInfo', 'Get-IbrRetryDelaySeconds', 'Resolve-IbrGraphUri', 'Invoke-IbrGraphRequest',
    'Get-IbrGraphCollection', 'Get-IbrGraphErrorStatus'
)
