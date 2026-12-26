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

function Disconnect-IadGraph {
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { Write-Verbose 'No session to close.' }
    if ($script:RestoreWam) { Set-MgGraphOption -DisableLoginByWAM $false; $script:RestoreWam = $false }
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
            if (-not [bool](Get-MgGraphOption).DisableLoginByWAM) { Set-MgGraphOption -DisableLoginByWAM $true; $script:RestoreWam = $true }
        }
    }
    Write-IadLog ("Connecting with tenant profile '{0}' ({1}, {2}), read only." -f $TenantProfile.Name, $TenantProfile.Environment, $TenantProfile.AuthMode)
    try { Connect-MgGraph @parameters | Out-Null }
    catch { $text = $_.Exception.Message; Disconnect-IadGraph; throw (New-IadAuthException "Sign-in failed or canceled: $text") }
    $context = Get-MgContext
    if ($null -eq $context -or [string]$context.TenantId -ne [string]$tenantId) { Disconnect-IadGraph; throw (New-IadAuthException 'The connected tenant is not the tenant of the profile.') }
    if ($certificate -and ([string]$context.ClientId -ne $TenantProfile.ClientId -or [string]$context.AuthType -ne 'AppOnly')) { Disconnect-IadGraph; throw (New-IadAuthException 'The connected application is not the application of the profile.') }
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
        Reads every page of a list. MaxItems stops earlier.
    #>
    param([Parameter(Mandatory = $true)][string]$Path, [ValidateSet('beta', 'v1.0')][string]$Api = 'beta', [ValidateSet('en-US', 'fr-FR')][string]$Language = 'en-US', [int]$MaxItems = [int]::MaxValue)
    $items = [Collections.Generic.List[object]]::new()
    $visited = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $next = $Path
    while ($next) {
        if (-not $visited.Add($next)) { throw (New-IadException -Message "Graph returned the same page twice for $Path.") }
        $page = Invoke-IadGraphGet -Path $next -Api $Api -Language $Language
        # A success without content, given for a retired feature, is an empty list. Later, it would hide a part of the list.
        if ($null -eq $page -and $visited.Count -eq 1) { break }
        if ($null -eq $page -or $null -eq $page.PSObject.Properties['value']) { throw (New-IadException -Message "The answer of $Path is not a list.") }
        foreach ($item in @($page.value)) { if ($null -ne $item) { $items.Add($item) } }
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
