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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCVJ29hAsljXDUh
# k/tTmaV5c4w1W4AMBryQGjH65GP2JqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIOSfVRd4j9zXZa//e1rS/imNU2CIrcPC12vDnSDNR/fNMA0GCSqG
# SIb3DQEBAQUABIIBgJF6BiP003Yq7bzoTt02gZhYmmOkw28/tsDuHda8EsiDEA/b
# gNPzvkb/A1tDLzLUmB1BFVMNL/1Sss6sra9c0soQB7ltroUlb8i9F4amodduW+Q+
# YZW0JGWjjESd2G+OOYxacKeXMaQ4l56bDvXS2l+6oFgf8Z5DoAaHKHyVgEjZtcdx
# vhpTFPzL0+RFDu8jPYvU3NO65j97eCnYIMy7UoGlpGIux0jBkWQP2jsUylJ6PB3I
# II8AECTa/DAXQ7bNrjs9IrWdwquhUxR7/feJjiLgC0qxQXGb1qA7ghvU8GQphy6Y
# mTuMEVmCQk9/YrIlj1m/xCoRQ3+5UCCYnjL57N3DSKv32gimUHkJYfy3LU409W9j
# mEVejDB3CMoPgtrh7l0D6RW4FhfLbAUgqTNYeqRGv/NsRDl1t063zdXhinav6isf
# fSvoEu7snQTPI6x72u1+5VvdCxXCO68UwdIiCphcDW0956pwOstyhbK7PhfYIVco
# sw3ZXskByx1Nl/fW7aGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMTgwOTIx
# MzhaMC8GCSqGSIb3DQEJBDEiBCDdAUiFTeL5CbxZfm1Mpwiz1wZpIhVru7a3os9r
# 6cJRLzANBgkqhkiG9w0BAQEFAASCAgAnX7AMroMVrKQqg4CrBs712mr6vsJwz6In
# 7kMopmLyB9LM91mzkeCG97FneHn0BTXYSpB4oWwOCxvKfTcQTVnUE3Mo9bPyIFBN
# hZx5QbRPcOBWeQljLW8Uo7abUOlbLfEr6CXBnJ+uFuKRVwVK/cl4k2xVZ7Slv0Qr
# 6VifSrGG0/v3qynM8ooT67rq8NjopmLgFQYUXvurSg48+a0Z4RmQisyu8RNI3tLq
# CrLITg5n0K+pcibNv0HB7M6PPVlxU5eJc3UZ5lMd0onCoMeuAG9rskeJ6/tC9dXQ
# s1bz+5vqlFsKTOj26m2TSaA5r+IdafM1ML0lfwsx1STo/DWZP1HJ4mQ7vx6dqCjC
# lVdAuII6sgYRO4Kv2+8a/k+2/HyMUUzrlf6F4io8mI3FWPL7p56ElWTx6UNvjRW/
# BPHbH75WerkCXJ8rRN3MGvuAMwHAmed4DifmVsGhJL+3dMgknx6odfCFc4iep1AA
# z2Kjed+L7zZw6DlPOjbI+BbEDFUXTzJsTVeK/MPwvb/oWfsnBzrPlyOkQadd7bEY
# +lPehLls1fJCXZre8j++MXVqVw1JG4qTLmoNpN7jGguv10TUy8SIwn73+0xbB1oe
# Yxx7P/FUG+GjHwXFLlbzAwDZdIC0j7v/D4APcX2c98rl9dJHZ8E/WXw8aW9KUviy
# iYOX3VxUmQ==
# SIG # End signature block
