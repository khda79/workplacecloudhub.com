#Requires -Version 7.5
<#
.SYNOPSIS
    Microsoft Graph client of Smart Intune Assessment & Design: reads only.

.DESCRIPTION
    The only file with network code. One function sends requests, Invoke-IadGraphGet: it has no method
    and no body parameter, and holds the only Invoke-MgGraphRequest of the tool, with GET written in
    the code. A request may only go to graph.microsoft.com, on a path given by Set-IadGraphReadPath;
    without that list every request is refused.

    The sign-in itself sends POST requests to Microsoft Entra to get the token: this is the
    authentication, not a change in the tenant.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

$script:GraphHost = 'graph.microsoft.com'
$script:ReadPath = [string[]]@()
$script:Transport = $null
$script:Journal = [Collections.Generic.List[object]]::new()
$script:SleepMultiplier = 1.0
$script:RestoreWam = $false

#region Settings

function Set-IadGraphReadPath {
    <#
    .SYNOPSIS
        Paths a request may read, without version ('/deviceManagement/intents'); a path below one is allowed.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Path)
    foreach ($item in $Path) { if ($item -cnotmatch '^/[A-Za-z][A-Za-z0-9/]*$') { throw "Graph path '$item' is not valid." } }
    $script:ReadPath = $Path
}

function Set-IadGraphTransport {
    <#
    .SYNOPSIS
        Offline tests only: a script block that receives the address and returns JSON text. $null restores Graph.
    #>
    param([AllowNull()][scriptblock]$Transport, [double]$SleepMultiplier = 1.0)
    $script:Transport = $Transport
    $script:SleepMultiplier = $SleepMultiplier
}

function Get-IadGraphJournal {
    <#
    .SYNOPSIS
        Requests sent since the last Clear-IadGraphJournal: time, method, path, status. Never a value.
    #>
    return , $script:Journal.ToArray()
}

function Clear-IadGraphJournal { $script:Journal.Clear() }

function Get-IadGraphWriteRight {
    <#
    .SYNOPSIS
        Rights of the token that can change something. The tool never uses them.
    #>
    param([AllowEmptyCollection()][AllowNull()][string[]]$Scope)
    return , [string[]]@($Scope | Where-Object { $_ -match '\.(ReadWrite|Write|FullControl|PrivilegedOperations|Manage|Send|Create|Delete|Update|Invite)(\.|$)' } | Sort-Object -Unique)
}

#endregion

#region Connection

function New-IadAuthException { param([string]$Message) return (New-IadException -Message $Message -ExitCode 3) }

function Test-IadSignInCertificate {
    <#
    .SYNOPSIS
        Checks the sign-in certificate before connecting. Returns the days left.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Thumbprint)
    $clean = $Thumbprint -replace '[^0-9A-Fa-f]', ''
    if (-not $clean) { throw (New-IadAuthException 'The tenant profile has no certificate thumbprint.') }
    $certificate = $null
    foreach ($location in 'CurrentUser', 'LocalMachine') {
        $store = [Security.Cryptography.X509Certificates.X509Store]::new('My', $location)
        try {
            $store.Open('ReadOnly')
            $found = $store.Certificates.Find('FindByThumbprint', $clean, $false)
            if ($found.Count -gt 0) { $certificate = $found[0]; break }
        }
        catch { Write-Verbose "Certificate store $location not readable." }
        finally { $store.Close() }
    }
    if ($null -eq $certificate) { throw (New-IadAuthException 'The sign-in certificate of the profile was not found in the personal stores of this computer.') }
    if (-not $certificate.HasPrivateKey) { throw (New-IadAuthException 'The private key of the sign-in certificate is not available to this account.') }
    if ($certificate.NotBefore -gt [datetime]::Now -or $certificate.NotAfter -le [datetime]::Now) { throw (New-IadAuthException ('The sign-in certificate is not valid today (from {0:yyyy-MM-dd} to {1:yyyy-MM-dd}).' -f $certificate.NotBefore, $certificate.NotAfter)) }
    return [int][Math]::Floor(($certificate.NotAfter - [datetime]::Now).TotalDays)
}

$script:WamMark = Join-Path ([Environment]::GetFolderPath('LocalApplicationData', 'DoNotVerify')) 'SmartM365\IntuneAssessmentDesign\restore-sign-in-option'

function Disconnect-IadGraph {
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { Write-Verbose 'No session to close.' }
    # The option is kept by the Microsoft module for every program of the person. The mark tells the next
    # start to give it back when this program was killed during a sign-in.
    if ($script:RestoreWam -or [IO.File]::Exists($script:WamMark)) { Set-MgGraphOption -DisableLoginByWAM $false; $script:RestoreWam = $false; [IO.File]::Delete($script:WamMark) }
}

function Connect-IadGraph {
    <#
    .SYNOPSIS
        Signs in with a tenant profile and checks the tenant. Only read permissions are asked for.
        Returns the rights of the token, with those that can write: a warning, never a refusal.
    #>
    param([Parameter(Mandatory = $true)][psobject]$TenantProfile, [Parameter(Mandatory = $true)][string[]]$Scope)
    foreach ($item in $Scope) { if ($item -cnotmatch '^[A-Za-z]+\.Read\.All$') { throw (New-IadException -Message "Permission '$item' refused: only *.Read.All permissions are requested." -ExitCode 5) } }
    if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) { throw (New-IadAuthException 'The module Microsoft.Graph.Authentication is required to read a tenant. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser') }
    Import-Module Microsoft.Graph.Authentication -MinimumVersion 2.35.1 -ErrorAction Stop
    Disconnect-IadGraph
    $tenantId = [guid]::Empty
    if (-not [guid]::TryParse([string]$TenantProfile.TenantId, [ref]$tenantId)) { throw (New-IadAuthException "Tenant profile '$($TenantProfile.Name)': the tenant id must be a GUID.") }
    $parameters = @{ NoWelcome = $true; ContextScope = 'Process'; ErrorAction = 'Stop'; TenantId = [string]$tenantId }
    $certificate = $TenantProfile.AuthMode -eq 'Certificate'
    if ($certificate) {
        if (-not $TenantProfile.ClientId) { throw (New-IadAuthException "Tenant profile '$($TenantProfile.Name)' has no client id.") }
        $days = Test-IadSignInCertificate -Thumbprint $TenantProfile.CertificateThumbprint
        if ($days -lt 30) { Write-IadLog "The sign-in certificate expires in $days day(s)." -Level WARN }
        $parameters.ClientId = $TenantProfile.ClientId
        $parameters.CertificateThumbprint = $TenantProfile.CertificateThumbprint
    }
    else {
        $parameters.Scopes = $Scope
        if ($TenantProfile.ClientId) {
            $parameters.ClientId = $TenantProfile.ClientId
            # The refusal of Microsoft stays in the browser: this program does not see it, and waits.
            Write-IadLog 'The sign-in opens in the browser. If the page shows an error (AADSTS500113: no reply address), the application of the profile does not allow a sign-in window: stop, then choose the certificate or InteractiveMicrosoft.'
            if (-not [bool](Get-MgGraphOption).DisableLoginByWAM) { [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($script:WamMark)); [IO.File]::WriteAllText($script:WamMark, ''); $script:RestoreWam = $true; Set-MgGraphOption -DisableLoginByWAM $true }
        }
    }
    Write-IadLog ("Connecting with tenant profile '{0}' ({1}, {2}), read only." -f $TenantProfile.Name, $TenantProfile.Environment, $TenantProfile.AuthMode)
    try { Connect-MgGraph @parameters | Out-Null }
    catch { $text = $_.Exception.Message; Disconnect-IadGraph
        if (-not $certificate -and $TenantProfile.ClientId) { $text += ' The application of the profile must allow a sign-in window: platform "Mobile and desktop applications" with the address http://localhost. Otherwise use the certificate, or the application of Microsoft (InteractiveMicrosoft).' }
        elseif ($text -like '*window handle*') { $text += ' Windows needs a window for this sign-in: use the window of this tool, or a PowerShell window that you see.' }
        throw (New-IadAuthException "Sign-in failed or canceled: $text")
    }
    $context = Get-MgContext
    if ($null -eq $context -or [string]$context.TenantId -ne [string]$tenantId) { Disconnect-IadGraph; throw (New-IadAuthException 'The connected tenant is not the tenant of the profile.') }
    if ($certificate -and ([string]$context.ClientId -ne $TenantProfile.ClientId -or [string]$context.AuthType -ne 'AppOnly')) { Disconnect-IadGraph; throw (New-IadAuthException 'The connected application is not the application of the profile.') }
    if (-not $certificate -and ([string]$context.AuthType -ne 'Delegated' -or ($TenantProfile.ClientId -and [string]$context.ClientId -ne $TenantProfile.ClientId))) { Disconnect-IadGraph; throw (New-IadAuthException 'The sign-in is not the one that was chosen.') }
    $rights = [string[]]@($context.Scopes)
    $write = Get-IadGraphWriteRight -Scope $rights
    if ($write.Count -gt 0) { Write-IadLog ("The signed-in identity has {0} right(s) that can change the tenant: {1}. This tool only sends GET requests and never uses them." -f $write.Count, ($write -join ', ')) -Level WARN }
    $missing = [string[]]@($Scope | Where-Object { $_ -notin $rights -and ($_ -replace '\.Read\.All$', '.ReadWrite.All') -notin $rights })
    if ($missing.Count -gt 0) { Write-IadLog ("Missing read permissions: {0}. The related types will not be read." -f ($missing -join ', ')) -Level WARN }
    return [pscustomobject]@{ TenantId = [string]$tenantId; AuthType = [string]$context.AuthType; Rights = $rights; WriteRights = $write; MissingRights = $missing }
}

#endregion

#region Requests

function Assert-IadGraphUri {
    <#
    .SYNOPSIS
        Last check before a request leaves: Graph server, known version, plain path of the list.
        The next page given by Graph goes through the same check.
    #>
    param([Parameter(Mandatory = $true)][string]$Uri)
    $parsed = $null
    $problem = ''
    if (-not [Uri]::TryCreate($Uri, [UriKind]::Absolute, [ref]$parsed)) { $problem = 'not a valid address' }
    elseif ($parsed.Scheme -cne 'https' -or $parsed.Host -ne $script:GraphHost -or -not $parsed.IsDefaultPort -or $parsed.UserInfo) { $problem = 'not the Microsoft Graph server' }
    else {
        # The text itself, before [Uri] resolves the segments that go up.
        $path = [Uri]::UnescapeDataString(($Uri -split '[?#]', 2)[0])
        if ($path.Contains('\') -or $path.Substring(8).Contains('//') -or @($path -split '/' | Where-Object { $_ -in '.', '..' }).Count -gt 0) { $problem = 'not a plain path' }
        elseif ($parsed.AbsolutePath -cnotmatch '^/(beta|v1\.0)(/.+)$') { $problem = 'unknown Graph version' }
        else {
            $asked = $Matches[2].TrimEnd('/')
            if ($path -match 'getOmaSettingPlainTextValue|/microsoft\.graph\.\w+\(') { $problem = 'function that can return a secret' }
            elseif (@($script:ReadPath | Where-Object { $asked -eq $_ -or $asked.StartsWith("$_/", [StringComparison]::OrdinalIgnoreCase) }).Count -eq 0) { $problem = 'not an address of the catalog' }
        }
    }
    if ($problem) { throw (New-IadException -Message ('Graph address refused ({0}): {1}. Nothing was sent.' -f $problem, $(if ($parsed) { $parsed.Host + $parsed.AbsolutePath } else { 'not readable' })) -ExitCode 5) }
}

function Get-IadHttpError {
    <#
    .SYNOPSIS
        HTTP status, Retry-After and Graph error code of an error.
    #>
    param([Parameter(Mandatory = $true)][Management.Automation.ErrorRecord]$ErrorRecord)
    $status = 0; $wait = $null; $current = $ErrorRecord.Exception
    while ($null -ne $current -and $status -eq 0) {
        if ($current.Data.Contains('StatusCode')) { $status = [int]$current.Data['StatusCode'] }
        $response = $current.PSObject.Properties['Response']
        if ($status -eq 0 -and $response -and $response.Value -and $response.Value.PSObject.Properties['StatusCode']) {
            $status = [int]$response.Value.StatusCode
            $header = if ($response.Value.PSObject.Properties['Headers'] -and $response.Value.Headers) { $response.Value.Headers.PSObject.Properties['RetryAfter'] }
            if ($header -and $header.Value) {
                if ($null -ne $header.Value.Delta) { $wait = $header.Value.Delta.TotalSeconds }
                elseif ($null -ne $header.Value.Date) { $wait = ($header.Value.Date - [datetimeoffset]::UtcNow).TotalSeconds }
            }
        }
        $current = $current.InnerException
    }
    $text = [string]$ErrorRecord.Exception.Message + "`n" + $(if ($ErrorRecord.ErrorDetails) { $ErrorRecord.ErrorDetails.Message })
    if ($status -eq 0 -and $text -match '(?m)^HTTP/\d(?:\.\d)?\s+([1-5]\d\d)\b') { $status = [int]$Matches[1] }
    $code = if ($text -match '"code"\s*:\s*"([A-Za-z0-9_.-]{1,80})"') { $Matches[1] } else { '' }
    return [pscustomobject]@{ Status = $status; RetryAfter = $wait; Code = $code }
}

function Invoke-IadGraphGet {
    <#
    .SYNOPSIS
        Reads one Graph address, with retries on 429, 502, 503 and 504. Path: '/deviceManagement/...'.
        An error carries the HTTP status in Exception.Data['StatusCode'].
    #>
    param([Parameter(Mandatory = $true)][string]$Path, [ValidateSet('beta', 'v1.0')][string]$Api = 'beta', [ValidateSet('en-US', 'fr-FR')][string]$Language = 'en-US', [ValidateRange(0, 10)][int]$MaxRetries = 5)
    $uri = if ($Path -match '^[A-Za-z]+://') { $Path } else { "https://$script:GraphHost/$Api/" + $Path.TrimStart('/') }
    Assert-IadGraphUri -Uri $uri
    $shown = ([Uri]$uri).AbsolutePath
    for ($attempt = 1; ; $attempt++) {
        $entry = [pscustomobject]@{ time = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ'); method = 'GET'; path = $shown; status = 'OK' }
        $script:Journal.Add($entry)
        try {
            $answer = if ($null -ne $script:Transport) { & $script:Transport $uri }
            else { Invoke-MgGraphRequest -Method GET -Uri $uri -Headers @{ 'Accept-Language' = $Language } -OutputType Json -ErrorAction Stop }
            if ([string]::IsNullOrWhiteSpace($answer)) { return $null }
            return (ConvertFrom-IadJson -Json ([string]$answer))
        }
        catch {
            $info = Get-IadHttpError -ErrorRecord $_
            $entry.status = if ($info.Status) { "HTTP $($info.Status)" } else { 'Error' }
            if ($info.Status -in 429, 502, 503, 504 -and $attempt -le $MaxRetries) {
                $delay = if ($info.RetryAfter -gt 0) { [Math]::Min(300, $info.RetryAfter) } else { [Math]::Min(60, [Math]::Pow(2, $attempt)) }
                Write-IadLog ('GET {0}: HTTP {1}, retry {2} of {3} in {4:n0} s.' -f $shown, $info.Status, $attempt, $MaxRetries, $delay) -Level WARN
                if ($delay * $script:SleepMultiplier -gt 0) { Start-Sleep -Milliseconds ([int]($delay * 1000 * $script:SleepMultiplier)) }
                continue
            }
            # The message of Graph can hold a value: only the status and the code are kept.
            $exception = New-IadException -Message ('GET {0} failed: {1}{2}' -f $shown, $(if ($info.Status) { "HTTP $($info.Status)" } else { $_.Exception.GetType().Name }), $(if ($info.Code) { ", $($info.Code)" }))
            $exception.Data['StatusCode'] = $info.Status
            throw $exception
        }
    }
}

function Get-IadGraphCollection {
    <#
    .SYNOPSIS
        Reads every page of a list. MaxItems stops earlier. An object that changes during the read can
        come again on a later page: only its last state is kept.
    #>
    param([Parameter(Mandatory = $true)][string]$Path, [ValidateSet('beta', 'v1.0')][string]$Api = 'beta', [ValidateSet('en-US', 'fr-FR')][string]$Language = 'en-US', [int]$MaxItems = [int]::MaxValue)
    $items = [Collections.Generic.List[object]]::new()
    $visited = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $place = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
    $next = $Path
    while ($next) {
        if (-not $visited.Add($next)) { throw (New-IadException -Message "Graph returned the same page twice for $Path.") }
        $page = Invoke-IadGraphGet -Path $next -Api $Api -Language $Language
        # A success without content, given for a retired feature, is an empty list. Later, it would hide a part of the list.
        if ($null -eq $page -and $visited.Count -eq 1) { break }
        if ($null -eq $page -or $null -eq $page.PSObject.Properties['value']) { throw (New-IadException -Message "The answer of $Path is not a list.") }
        foreach ($item in @($page.value)) {
            if ($null -eq $item) { continue }
            $id = Get-IadPropertyText -InputObject $item -Path 'id'
            if ($id -and $place.ContainsKey($id)) { $items[$place[$id]] = $item; continue }
            if ($id) { $place[$id] = $items.Count }
            $items.Add($item)
        }
        $next = if ($items.Count -lt $MaxItems) { [string](Get-IadObjectPropertyOrDefault $page '@odata.nextLink' '') } else { '' }
    }
    return , $items.ToArray()
}

function Get-IadGraphStatus {
    <#
    .SYNOPSIS
        HTTP status of an error of this module, 0 when unknown.
    #>
    param([Parameter(Mandatory = $true)][Management.Automation.ErrorRecord]$ErrorRecord)
    if ($ErrorRecord.Exception.Data.Contains('StatusCode')) { return [int]$ErrorRecord.Exception.Data['StatusCode'] }
    return 0
}

#endregion

Export-ModuleMember -Function Set-IadGraphReadPath, Set-IadGraphTransport, Get-IadGraphJournal, Clear-IadGraphJournal, Get-IadGraphWriteRight, Test-IadSignInCertificate, Connect-IadGraph, Disconnect-IadGraph, Assert-IadGraphUri, Invoke-IadGraphGet, Get-IadGraphCollection, Get-IadGraphStatus

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCA4iGjUvGFMTsa
# xpjrVhVPHTKujrW2AWYf5qJzFx35G6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEICNBGFQtS37SCGU70aCPFxVnj/9rEd/jCNXUKIYeM3HqMA0GCSqG
# SIb3DQEBAQUABIIBgJeelBqsM3B5nf4b06IIThFMci3lIKzefl6b/NMDfa4E3xEi
# DtRaVf9tq35KsgMsAZL7GPRnGJhO6Hy73BwP3+TtAf0arNUT5yJPNnfAZneOUjn0
# u2gpCdhU4A1Zk1Ptx4bgG53TenxnYi2hzT0Ygs2r8zvdPb0cbhyvILtm/GceVVqm
# gbKOWAUBH1PAA0dfjkf6z/NLCgla3LR/oAbR7J7LN2gigfF8ZkHRGWWFdhdTQqE4
# 9yfEIg/rlnbAFKobLk+Pz8pl7RG/PwIcyySSD8SsUsS3wjKQRe5kbR9GR0TV3xbC
# Nfb8PNRGhLm7CtjCza2/bqDTavkEYFpkGQdshVRolV+cELCplSbBHait5ZgGNiiO
# YmmCPGHgWLVeFwJSSQyuhdojBfwfOh1G1IId0ydeTjqNJyaKtZ1hhT4/mEH9Rxor
# Q6jHoaQwoUT28zEHn1aHkJGJt0j+DkyrRP3vCsEPAgjarHouJRI1jE+K1udpEAAg
# ncN6n/vG4hayCOjhD6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxOTI5
# MDBaMC8GCSqGSIb3DQEJBDEiBCB71FCPNbyopJgJfkx125u3ARfesvquL9YYy4ud
# G4UKSDANBgkqhkiG9w0BAQEFAASCAgCxIbXxohpBD8EMPgo/myRQKcMaja2I6Vnh
# BtKMZ1FkR+kQaNwMMADdPT0BZIdevpyrL7wntaQfhU+fkRSpXyhluT5RPVrOS6ie
# nPvafX2QKWg7oAx9fn2vk3PA0+Nf+wUr2L+nWETV4CkroUxn4aOkIn8G1MVetNI4
# Olt/LXaGx1RpOxK1xv86BWNff//z85Zi6apwwwf/9+0VLXKmwsbTsXrf2kfWlxQe
# k5sK6csO7KhaJediZWfjcIv5ZlUA0ronsuUYtS6uzMjI9J1eKf5+jeAqy/z9WjYt
# z9sHjs6pGhBhMkoVfdpq/MHQIEZFyix3SS3deKpRT1Ellj0kiGreM/v4EbjJmSMr
# AlQcxC91zXElNJLWC9H77vngQwlUyIqaBJBUoiwTHrQocz278lv3eP3rugod3q0l
# LMvfYxot+SFhI3sw62XNuDbK56kGds9Wr7oLKwvXmNA0p4aQ0qRtjey+svRotxzg
# 6iWqbQbWQJI7YZA5wZUxqSujw4ZtNauujuZ/g8l8TbI3pByToauhC94mCKbeI3SD
# /QAkXS6N/Xd68uDIjlWaxUIEj0KJy85FWF7d0Z7HL334lWl3ILkJ1RcPOuJ57NzN
# ycdIeghPUoPgUgZxeLkHfNPZ4dooT/nazf7PBGUfO/l09Bh7SQMYg4Vqx+tUnhzg
# 1Xx8UuZZ2A==
# SIG # End signature block
