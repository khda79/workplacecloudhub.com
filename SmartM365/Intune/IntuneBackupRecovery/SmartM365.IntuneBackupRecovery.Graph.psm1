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
$script:IbrReadOnlySession = $false
# Why the session is read only: shown when a write is refused.
$script:IbrReadOnlyReason = ''
# Not empty: the session stays read only until the sign-out, Set-IbrGraphSessionMode cannot open it.
$script:IbrReadOnlyLock = ''
# Application (certificate) session allowed to write: the tenant and application checked before every write.
$script:IbrApplicationWrite = $null
$script:IbrGraphRequestJournal = $null
$script:IbrGraphWritePolicy = $null
$script:IbrGraphTransport = $null
# The only server a request may go to: the sign-in token is valid there and is never sent elsewhere.
$script:IbrGraphHost = 'graph.microsoft.com'
# Addresses of the catalog a request may use (Set-IbrGraphDestination); $null = only the server is checked.
$script:IbrGraphDestination = $null
$script:IbrGraphSettings = @{
    BaseUri         = 'https://graph.microsoft.com/beta'
    V1BaseUri       = 'https://graph.microsoft.com/v1.0'
    MaxRetries      = 5
    SleepMultiplier = 1.0
}
$script:IbrRetryableGraphStatus = @(429, 503, 504)
$script:IbrGraphWritesAnswered = [long]0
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

    foreach ($base in @($BaseUri, $V1BaseUri)) {
        if ($base -and $base.TrimEnd('/') -notmatch ('^https://' + [regex]::Escape($script:IbrGraphHost) + '/(beta|v1\.0)$')) { throw ("Graph address '{0}' refused: only https://{1}/beta and https://{1}/v1.0 are allowed." -f $base, $script:IbrGraphHost) }
    }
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

function Get-IbrGraphTransport {
    <#
    .SYNOPSIS
        Returns the HTTP transport set with Set-IbrGraphTransport, or $null when requests go to
        Invoke-MgGraphRequest. Lets a guard wrap the transport in place (live validation tools).
    #>
    [CmdletBinding()]
    [OutputType([scriptblock])]
    param()
    return $script:IbrGraphTransport
}

function Start-IbrGraphRequestJournal {
    <#
    .SYNOPSIS
        Starts recording every Graph request sent (method, path, query, outcome; never the body).
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    if ($PSCmdlet.ShouldProcess('Graph requests', 'Start the journal')) { $script:IbrGraphRequestJournal = [Collections.Generic.List[object]]::new() }
}

function Stop-IbrGraphRequestJournal {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    if ($PSCmdlet.ShouldProcess('Graph requests', 'Stop the journal')) { $script:IbrGraphRequestJournal = $null }
}

function Get-IbrGraphRequestJournal {
    [CmdletBinding()]
    param()
    if ($null -eq $script:IbrGraphRequestJournal) { return @() }
    return $script:IbrGraphRequestJournal.ToArray()
}

function Set-IbrGraphWritePolicy {
    <#
    .SYNOPSIS
        Limits the writes (every method but GET) to requests matching one of the patterns
        (regular expressions on "METHOD /version/path", without the query). The first write
        that matches none trips the policy: it is refused before it leaves the computer, and
        every later write is refused too. $null or an empty list removes the policy.
        CreatePattern maps a create pattern to the collection path of the object it creates:
        after such a create succeeds, writes under the new object only (its id from the
        response) are allowed too, for its children and settings.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([AllowNull()][AllowEmptyCollection()][string[]]$AllowedPattern, [Collections.IDictionary]$CreatePattern = @{})
    if (-not $PSCmdlet.ShouldProcess('Graph writes', 'Set the write policy')) { return }
    if ($null -eq $AllowedPattern -or $AllowedPattern.Count -eq 0) { $script:IbrGraphWritePolicy = $null; return }
    $allowed = [Collections.Generic.List[string]]::new()
    foreach ($pattern in $AllowedPattern) { $allowed.Add($pattern) }
    $script:IbrGraphWritePolicy = [pscustomobject]@{ Allowed = $allowed; Create = $CreatePattern; Tripped = $false; Refused = [Collections.Generic.List[string]]::new(); Learned = [Collections.Generic.List[string]]::new() }
}

function Get-IbrGraphWritePolicyState {
    <#
    .SYNOPSIS
        Returns the write policy state (Allowed, Tripped, Refused) or $null when none is set.
    #>
    [CmdletBinding()]
    param()
    return $script:IbrGraphWritePolicy
}

function Get-IbrJsonPropertyName {
    <#
    .SYNOPSIS
        Names of the top-level properties of a JSON request body (for an array, of its objects),
        never their values: what a failed write sent, safe for logs and reports.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([AllowNull()][AllowEmptyString()][string]$Json)
    if ([string]::IsNullOrWhiteSpace($Json)) { return @() }
    try { $value = ConvertFrom-Json -InputObject $Json -ErrorAction Stop } catch { return @('(body not JSON)') }
    $names = [Collections.Generic.List[string]]::new()
    foreach ($item in @($value)) {
        if ($null -eq $item -or $item -isnot [psobject] -or $item -is [string] -or $item -is [ValueType]) { continue }
        foreach ($property in @($item.PSObject.Properties)) { if (-not $names.Contains($property.Name)) { $names.Add($property.Name) } }
    }
    return $names.ToArray()
}

function Invoke-IbrGraphRawRequest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Method,
        [Parameter(Mandatory = $true)][string]$Uri,
        [AllowNull()][string]$Body
    )

    # Checked again where the request leaves, whatever called this function.
    Assert-IbrGraphUri -Uri $Uri -Method $Method
    $entry = $null
    if ($null -ne $script:IbrGraphRequestJournal) {
        $parsed = [Uri]$Uri
        $entry = [pscustomobject]@{ time = [datetime]::UtcNow.ToString('HH:mm:ss'); method = $Method; path = $parsed.AbsolutePath; query = [Uri]::UnescapeDataString($parsed.Query); outcome = '' }
        $script:IbrGraphRequestJournal.Add($entry)
    }
    try {
        $response = if ($null -ne $script:IbrGraphTransport) { & $script:IbrGraphTransport $Method $Uri $Body }
        # A [string] parameter turns $null into an empty string: test for empty, not for $null.
        elseif (-not [string]::IsNullOrEmpty($Body)) { Invoke-MgGraphRequest -Method $Method -Uri $Uri -Body $Body -ContentType 'application/json' -OutputType Json -ErrorAction Stop }
        else { Invoke-MgGraphRequest -Method $Method -Uri $Uri -OutputType Json -ErrorAction Stop }
        if ($null -ne $entry) { $entry.outcome = 'OK' }
        return $response
    }
    catch {
        if ($null -ne $entry) {
            $info = Get-IbrHttpErrorInfo -ErrorRecord $_
            $entry.outcome = if ($info.StatusCode) { 'HTTP ' + $info.StatusCode } else { 'Error' }
            # Diagnosis without values: Graph error code, correlation ids, names of the properties sent.
            $entry | Add-Member -NotePropertyName diagnostic -NotePropertyValue (Format-IbrGraphErrorDiagnostic -ErrorCode $info.ErrorCode -RequestId $info.RequestId -ClientRequestId $info.ClientRequestId -SentProperty @(Get-IbrJsonPropertyName -Json $Body)) -Force
        }
        throw
    }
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

function New-IbrAuthException {
    <#
    .SYNOPSIS
        Sign-in or credential failure. The CLI maps it to exit code 3.
    #>
    param([Parameter(Mandatory = $true)][string]$Message, [Exception]$InnerException)
    $exception = if ($null -ne $InnerException) { [InvalidOperationException]::new($Message, $InnerException) } else { [InvalidOperationException]::new($Message) }
    $exception.Data['IbrExitCode'] = 3
    return $exception
}

function Test-IbrAuthCertificate {
    <#
    .SYNOPSIS
        Checks the certificate of an application (app-only) sign-in before connecting: present in
        CurrentUser\My or LocalMachine\My, private key available, inside its validity period.
        Throws an authentication error (exit code 3) when it cannot be used; Status ExpiresSoon
        when it expires within WarningDays.
    #>
    [CmdletBinding(DefaultParameterSetName = 'Thumbprint')]
    param(
        [Parameter(Mandatory = $true, ParameterSetName = 'Thumbprint')][AllowEmptyString()][string]$Thumbprint,
        [Parameter(Mandatory = $true, ParameterSetName = 'Certificate')][Security.Cryptography.X509Certificates.X509Certificate2]$Certificate,
        [ValidateRange(0, 365)][int]$WarningDays = 30,
        [datetime]$Now = [datetime]::Now
    )
    if ($PSCmdlet.ParameterSetName -eq 'Thumbprint') {
        $clean = ($Thumbprint -replace '[^0-9A-Fa-f]', '').ToUpperInvariant()
        if (-not $clean) { throw (New-IbrAuthException -Message 'The tenant profile has no CertificateThumbprint.') }
        foreach ($location in @('CurrentUser', 'LocalMachine')) {
            $store = [Security.Cryptography.X509Certificates.X509Store]::new('My', $location)
            try {
                $store.Open([Security.Cryptography.X509Certificates.OpenFlags]::ReadOnly)
                $found = $store.Certificates.Find([Security.Cryptography.X509Certificates.X509FindType]::FindByThumbprint, $clean, $false)
                if ($found.Count -gt 0) { $Certificate = $found[0]; break }
            }
            catch { Write-Verbose ("Certificate store {0}\My not readable: {1}" -f $location, $_.Exception.Message) }
            finally { $store.Close() }
        }
        if ($null -eq $Certificate) { throw (New-IbrAuthException -Message ("Sign-in certificate {0} not found in CurrentUser\My or LocalMachine\My of the account running the tool." -f $clean)) }
    }
    if (-not $Certificate.HasPrivateKey) { throw (New-IbrAuthException -Message ("The private key of sign-in certificate {0} is not available to the account running the tool." -f $Certificate.Thumbprint)) }
    if ($Certificate.NotBefore -gt $Now) { throw (New-IbrAuthException -Message ("Sign-in certificate {0} is not valid before {1:yyyy-MM-dd}." -f $Certificate.Thumbprint, $Certificate.NotBefore)) }
    if ($Certificate.NotAfter -le $Now) { throw (New-IbrAuthException -Message ("Sign-in certificate {0} expired on {1:yyyy-MM-dd}. Renew it and upload the new public key to the app registration." -f $Certificate.Thumbprint, $Certificate.NotAfter)) }
    $daysLeft = [int][Math]::Floor(($Certificate.NotAfter - $Now).TotalDays)
    $status = if ($daysLeft -lt $WarningDays) { 'ExpiresSoon' } else { 'Valid' }
    if ($status -eq 'ExpiresSoon') { Write-IbrLog ("Sign-in certificate {0} expires in {1} day(s) ({2:yyyy-MM-dd}). Renew it before scheduled backups fail." -f $Certificate.Thumbprint, $daysLeft, $Certificate.NotAfter) -Level WARN }
    return [pscustomobject]@{ Thumbprint = $Certificate.Thumbprint; Subject = $Certificate.Subject; NotAfter = $Certificate.NotAfter; DaysLeft = $daysLeft; Status = $status }
}

function Get-IbrGraphSessionMode {
    <#
    .SYNOPSIS
        ReadOnly when the request layer refuses every method but GET: BackupOnly profile and
        application (certificate) sign-in (locked until the sign-out), plan, dry run or simulation.
        ReadWrite otherwise.
    #>
    [CmdletBinding()]
    param()
    if ($script:IbrReadOnlyLock -or $script:IbrReadOnlySession) { return 'ReadOnly' }
    return 'ReadWrite'
}

function Set-IbrGraphSessionMode {
    <#
    .SYNOPSIS
        Sets the session mode (used by the plan, the live validation guard, the demo and the
        tests). Throws when ReadWrite is asked for a session locked read only at the sign-in.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][ValidateSet('ReadOnly', 'ReadWrite')][string]$Mode,
        # Why the session is read only, shown when a write is refused.
        [string]$Reason = 'plan, dry run or simulation'
    )
    if ($Mode -eq 'ReadWrite' -and $script:IbrReadOnlyLock) { throw ("The Graph session is locked read only until the sign-out ({0})." -f $script:IbrReadOnlyLock) }
    if ($PSCmdlet.ShouldProcess('Graph session', "Set mode $Mode")) {
        $script:IbrReadOnlySession = $Mode -eq 'ReadOnly'
        $script:IbrReadOnlyReason = if ($Mode -eq 'ReadOnly') { $Reason } else { '' }
    }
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
    $script:IbrReadOnlySession = $false
    $script:IbrReadOnlyReason = ''
    $script:IbrReadOnlyLock = ''
    $script:IbrApplicationWrite = $null
    if ($script:IbrRestoreLoginByWam) {
        try { Set-MgGraphOption -DisableLoginByWAM $false }
        catch { Write-IbrLog ("Unable to restore the Microsoft Graph DisableLoginByWAM option: {0}" -f $_.Exception.Message) -Level WARN }
        $script:IbrRestoreLoginByWam = $false
        $script:IbrReadOnlySession = $false
    }
}

function Connect-IbrGraph {
    <#
    .SYNOPSIS
        Disconnects any existing Graph session, then connects with the tenant profile
        (delegated interactive or application certificate) and checks the tenant and, for a
        certificate, the application. A BackupOnly or certificate session is locked read only.
    .PARAMETER ApplicationWriteTenant
        Live validation campaigns only: tenant id (GUID) an application sign-in may write to. Refused
        unless Test-IbrApplicationWriteAllowed accepts the profile (needs ApplicationWriteConfig).
        The session still starts read only.
    .PARAMETER ApplicationWriteConfig
        Configuration that lists the protected (Production or BackupOnly) tenants.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$TenantProfile,
        [Parameter(Mandatory = $true)][string[]]$Scopes,
        [switch]$UseDeviceCode,
        [string]$ApplicationWriteTenant = '',
        [AllowNull()][psobject]$ApplicationWriteConfig = $null
    )

    Assert-IbrGraphModule
    Disconnect-IbrGraph

    if ($ApplicationWriteTenant) {
        $refused = if ($null -eq $ApplicationWriteConfig) { 'the configuration is needed to know the protected tenants.' } else { Test-IbrApplicationWriteAllowed -TenantProfile $TenantProfile -Config $ApplicationWriteConfig -ConfirmTenant $ApplicationWriteTenant }
        if ($refused) { throw (New-IbrAuthException -Message ('Application sign-in with writes refused before any connection: {0}' -f $refused)) }
    }

    $backupOnly = (Get-IbrTenantProfileUsage -TenantProfile $TenantProfile) -eq 'BackupOnly'
    if ($backupOnly) {
        $writeScopes = @($Scopes | Where-Object { $_ -like '*.ReadWrite.*' })
        if ($writeScopes.Count -gt 0) { throw (New-IbrAuthException -Message ("Tenant profile '{0}' is BackupOnly: write permissions are never requested ({1})." -f $TenantProfile.Name, ($writeScopes -join ', '))) }
    }

    $signIn = Resolve-IbrSignInMode -TenantProfile $TenantProfile -UseDeviceCode:$UseDeviceCode
    $parameters = @{ NoWelcome = $true; ContextScope = 'Process'; ErrorAction = 'Stop'; TenantId = [string]$TenantProfile.TenantId }
    if ($signIn -eq 'Certificate') {
        if (-not [string]$TenantProfile.ClientId) { throw (New-IbrAuthException -Message ("Tenant profile '{0}' uses AuthMode=Certificate but has no ClientId." -f $TenantProfile.Name)) }
        $warningProperty = $TenantProfile.PSObject.Properties['CertificateExpiryWarningDays']
        $warningDays = if ($null -ne $warningProperty -and $null -ne $warningProperty.Value) { [int]$warningProperty.Value } else { 30 }
        [void](Test-IbrAuthCertificate -Thumbprint ([string]$TenantProfile.CertificateThumbprint) -WarningDays $warningDays)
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
        throw (New-IbrAuthException -Message ("[Connect] Sign-in to tenant profile '{0}' failed or was canceled: {1}" -f $TenantProfile.Name, $exception.Message) -InnerException $_.Exception)
    }
    $context = Get-IbrGraphContext
    if ($null -eq $context) { throw (New-IbrAuthException -Message 'Microsoft Graph connection failed: no context was returned.') }
    if ([string]$TenantProfile.TenantIdKind -eq 'Guid' -and [string]$context.TenantId -ne [string]$TenantProfile.TenantId) {
        Disconnect-IbrGraph
        throw (New-IbrAuthException -Message ("Connected tenant {0} does not match the tenant profile {1}." -f $context.TenantId, $TenantProfile.Name))
    }
    if ($signIn -eq 'Certificate' -and ([string]$context.ClientId -ne [string]$TenantProfile.ClientId -or [string]$context.AuthType -ne 'AppOnly')) {
        Disconnect-IbrGraph
        throw (New-IbrAuthException -Message ("The connected application or its sign-in type (AuthType={0}) does not match the tenant profile {1}." -f $context.AuthType, $TenantProfile.Name))
    }
    if ($backupOnly) {
        # Backup source: GET only, whatever the sign-in mode and the permissions granted.
        $script:IbrReadOnlySession = $true
        $script:IbrReadOnlyReason = 'BackupOnly tenant profile, a backup source is never written'
        $script:IbrReadOnlyLock = $script:IbrReadOnlyReason
    }
    if ($signIn -eq 'Certificate') {
        # Application sign-in: read only, whatever the app registration is allowed to do. Locked unless
        # a live validation campaign asked for a write session (all its conditions were checked above).
        $script:IbrReadOnlySession = $true
        if (-not $backupOnly) { $script:IbrReadOnlyReason = 'application sign-in with a certificate; restore and rollback need a delegated sign-in' }
        if ($ApplicationWriteTenant) {
            $script:IbrApplicationWrite = [pscustomobject]@{ TenantId = [string]([guid]$ApplicationWriteTenant); ClientId = [string]([guid][string]$TenantProfile.ClientId) }
            Write-IbrLog ("Application session of tenant profile {0} (Test, AllowCertificateWrite): writes are allowed on this test tenant only, within the protections of the campaign (allow list, name prefix, dry runs, write limit). Read only until a planned write is opened; the tenant and the application are checked before every write." -f $TenantProfile.Name) -Level WARN
        }
        elseif (-not $script:IbrReadOnlyLock) { $script:IbrReadOnlyLock = $script:IbrReadOnlyReason }
        $writeRoles = @(@($context.Scopes) | Where-Object { $_ -like '*.ReadWrite.*' })
        if (-not $ApplicationWriteTenant) {
            # Message only: the lock above already applies, whatever is logged here.
            $optIn = $TenantProfile.PSObject.Properties['AllowCertificateWrite']
            if ($null -ne $optIn -and $optIn.Value -eq $true -and -not $backupOnly) {
                Write-IbrLog ("Application session of tenant profile {0} (Test, AllowCertificateWrite): this session is read only. Writes to this test tenant are allowed only in a live validation campaign, with its protections." -f $TenantProfile.Name)
            }
            else {
                $message = "Application session of tenant profile {0} ({1}, {2}): read only is mandatory, no write is possible with this profile." -f $TenantProfile.Name, [string]$TenantProfile.Environment, (Get-IbrTenantProfileUsage -TenantProfile $TenantProfile)
                if ($writeRoles.Count -gt 0) { Write-IbrLog ("{0} The application has write permissions ({1}) that it does not need: remove them from the app registration (least privilege)." -f $message, ($writeRoles -join ', ')) -Level WARN }
                else { Write-IbrLog $message }
            }
        }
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
        Extracts HTTP status, Retry-After, message, request id and Graph error code from a Graph SDK error.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$ErrorRecord)

    $exception = if ($ErrorRecord -is [Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    $statusCode = 0
    $retryAfter = $null
    $requestId = ''
    $errorCode = ''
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

    $clientRequestId = ''
    $details = ''
    if ($ErrorRecord -is [Management.Automation.ErrorRecord] -and $null -ne $ErrorRecord.ErrorDetails) { $details = [string]$ErrorRecord.ErrorDetails.Message }
    $jsonStart = $message.IndexOf('{"error"')
    if (-not $details -and $jsonStart -ge 0) { $details = $message.Substring($jsonStart).Trim() }
    foreach ($text in @([string]$exception.Message, $details)) {
        if (-not $text) { continue }
        $headerRequestId = [regex]::Match($text, '(?im)^request-id:\s*(?<Id>[0-9a-f-]{36})\s*$')
        if ($headerRequestId.Success -and -not $requestId) { $requestId = $headerRequestId.Groups['Id'].Value }
        $headerClientId = [regex]::Match($text, '(?im)^client-request-id:\s*(?<Id>[0-9a-f-]{36})\s*$')
        if ($headerClientId.Success -and -not $clientRequestId) { $clientRequestId = $headerClientId.Groups['Id'].Value }
    }
    if ($statusCode -eq 0 -and $details) {
        $detailsStatus = [regex]::Match($details, '(?m)^HTTP/\d(\.\d)?\s+(?<Code>[1-5]\d\d)\b')
        if ($detailsStatus.Success) { $statusCode = [int]$detailsStatus.Groups['Code'].Value }
    }
    # The SDK can put the whole HTTP dump (request line, headers, JSON body) in ErrorDetails: keep the JSON body only.
    $detailsJson = $details.IndexOf('{"error"')
    if ($detailsJson -gt 0) { $details = $details.Substring($detailsJson).Trim() }
    elseif ($details -and $detailsJson -lt 0 -and $details -match '(?m)^HTTP/\d') { $details = '' }
    if ($details) {
        try {
            $parsed = $details | ConvertFrom-Json -ErrorAction Stop
            if ($parsed.PSObject.Properties['error']) {
                if ($parsed.error.PSObject.Properties['code'] -and $parsed.error.code) { $errorCode = [string]$parsed.error.code }
                if ($parsed.error.PSObject.Properties['message'] -and $parsed.error.message) { $message = [string]$parsed.error.message }
                if ($parsed.error.PSObject.Properties['innerError'] -and $parsed.error.innerError.PSObject.Properties['request-id']) { $requestId = [string]$parsed.error.innerError.'request-id' }
                if ($parsed.error.PSObject.Properties['innerError'] -and $parsed.error.innerError.PSObject.Properties['client-request-id'] -and -not $clientRequestId) { $clientRequestId = [string]$parsed.error.innerError.'client-request-id' }
                # Intune wraps its own error in the message as JSON text: keep its Message field.
                if ($message.TrimStart().StartsWith('{')) {
                    try { $inner = ConvertFrom-Json -InputObject $message -ErrorAction Stop; if ($inner.PSObject.Properties['Message'] -and [string]$inner.Message) { $message = [string]$inner.Message } }
                    catch { Write-Verbose 'The Graph error message is not JSON.' }
                }
            }
        }
        catch { $message = ([regex]::Split($details, '\r?\n') | Where-Object { $_.Trim() } | Select-Object -First 1) }
    }
    elseif ($message -match '\r?\n') {
        $message = ([regex]::Split($message, '\r?\n') | Where-Object { $_.Trim() } | Select-Object -First 1).Trim()
    }
    # Graph error code: the SDK puts the whole HTTP dump (request line, headers, then the JSON body) in
    # ErrorDetails or in the exception message; read the code from the JSON body wherever it is.
    if (-not $errorCode) {
        foreach ($text in @($details, [string]$exception.Message)) {
            if (-not $text) { continue }
            $start = $text.IndexOf('{"error"')
            if ($start -lt 0) { continue }
            try {
                $body = $text.Substring($start).Trim() | ConvertFrom-Json -ErrorAction Stop
                if ($body.error.PSObject.Properties['code'] -and $body.error.code) { $errorCode = [string]$body.error.code; break }
            }
            catch { Write-Verbose 'The error body is not JSON: no Graph error code.' }
        }
    }

    return [pscustomobject]@{ StatusCode = $statusCode; RetryAfterSeconds = $retryAfter; Message = $message; RequestId = $requestId; ClientRequestId = $clientRequestId; ErrorCode = $errorCode }
}

function Format-IbrGraphErrorDiagnostic {
    <#
    .SYNOPSIS
        One line for logs and reports: Graph error code, request-id, client-request-id and the names
        of the properties sent (never their values). Empty parts are left out.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([string]$ErrorCode = '', [string]$RequestId = '', [string]$ClientRequestId = '', [string[]]$SentProperty = @())
    $parts = [Collections.Generic.List[string]]::new()
    if ($ErrorCode) { $parts.Add('code ' + $ErrorCode) }
    if ($RequestId) { $parts.Add('request-id ' + $RequestId) }
    if ($ClientRequestId) { $parts.Add('client-request-id ' + $ClientRequestId) }
    $names = @($SentProperty | Where-Object { $_ })
    if ($names.Count -gt 0) { $parts.Add('properties sent: ' + ($names -join ', ')) }
    return ($parts -join '; ')
}

function Get-IbrRetryDelaySeconds {
    [CmdletBinding()]
    param([int]$Attempt, [AllowNull()]$RetryAfterSeconds)
    if ($null -ne $RetryAfterSeconds -and [int]$RetryAfterSeconds -gt 0) { return [Math]::Min(300, [int]$RetryAfterSeconds) }
    return [Math]::Min(60, [Math]::Pow(2, $Attempt))
}

function Set-IbrGraphDestination {
    <#
    .SYNOPSIS
        Limits every request, reads included, to the addresses of the catalog
        (Get-IbrGraphDestination): Read and Write lists of paths with their Graph version; an
        address below a listed one is allowed. $null removes the list: the server and the Graph
        version are still checked.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([AllowNull()][psobject]$Destination)
    if (-not $PSCmdlet.ShouldProcess('Graph requests', 'Set the allowed addresses')) { return }
    if ($null -eq $Destination) { $script:IbrGraphDestination = $null; return }
    if (@($Destination.Read).Count -eq 0 -or @($Destination.Write).Count -eq 0) { throw 'The list of allowed Graph addresses is empty.' }
    $script:IbrGraphDestination = [pscustomobject]@{ Read = [string[]]@($Destination.Read); Write = [string[]]@($Destination.Write) }
}

function Assert-IbrGraphUri {
    <#
    .SYNOPSIS
        Last check of an address before a request: https, the Microsoft Graph server, its usual
        port, no user name, a known Graph version, no path that goes up, and an address of the
        catalog when Set-IbrGraphDestination gave the list. The address can come from a backup,
        a journal or a Graph answer (next page): anything else is refused, and nothing is sent,
        so the sign-in token never leaves for another server.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Uri, [string]$Method = '')
    $problem = ''
    $parsed = $null
    if (-not [Uri]::TryCreate($Uri, [UriKind]::Absolute, [ref]$parsed)) { $problem = 'it is not a valid address' }
    elseif ($parsed.Scheme -cne 'https' -or $parsed.Host -ne $script:IbrGraphHost -or -not $parsed.IsDefaultPort -or $parsed.UserInfo) { $problem = 'it is not the Microsoft Graph server' }
    else {
        # The text itself, before [Uri] resolves the segments that go up; the query is not a path.
        $path = ($Uri -split '[?#]', 2)[0]
        $segments = @([Uri]::UnescapeDataString($path) -split '[/\\]')
        if ($path.Contains('\') -or $path.Substring(8).Contains('//') -or @($segments | Where-Object { $_ -in @('.', '..') }).Count -gt 0) { $problem = 'its path is not a plain Graph path' }
        elseif ($parsed.AbsolutePath -cnotmatch '^/(beta|v1\.0)/.') { $problem = 'it is not a known Graph version' }
        elseif ($null -ne $script:IbrGraphDestination) {
            $allowed = if ($Method -and $Method -ne 'GET') { $script:IbrGraphDestination.Write } else { $script:IbrGraphDestination.Read }
            $asked = $parsed.AbsolutePath.TrimEnd('/')
            if (@($allowed | Where-Object { $asked -eq $_ -or $asked.StartsWith($_ + '/', [StringComparison]::OrdinalIgnoreCase) }).Count -eq 0) { $problem = 'it is not an address of the catalog' }
        }
    }
    if (-not $problem) { return }
    # The query and a user name can hold a value: only the server and the path are shown.
    $shown = if ($null -ne $parsed) { '{0}://{1}{2}' -f $parsed.Scheme, $parsed.Host, $parsed.AbsolutePath } else { '(not readable)' }
    throw (New-IbrGraphRequestException -Message ("Graph address {0} refused: {1}. Nothing was sent." -f $shown, $problem) -StatusCode 0 -NotSent -Method $Method)
}

function Resolve-IbrGraphUri {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Uri, [ValidateSet('beta', 'v1.0')][string]$Api = 'beta', [string]$Method = '')

    $full = if ($Uri -match '^[A-Za-z][A-Za-z0-9+.-]*://') { $Uri }
    else {
        $base = if ($Api -eq 'v1.0') { $script:IbrGraphSettings.V1BaseUri } else { $script:IbrGraphSettings.BaseUri }
        $base + '/' + $Uri.TrimStart('/')
    }
    Assert-IbrGraphUri -Uri $full -Method $Method
    return $full
}

function New-IbrGraphRequestException {
    param([string]$Message, [int]$StatusCode, [Exception]$InnerException, [string]$Method = '', [string]$Path = '', [string]$ErrorCode = '', [int[]]$PriorStatus = @(), [switch]$NotSent, [string]$RequestId = '', [string]$ClientRequestId = '', [string[]]$SentProperty = @())
    $exception = [InvalidOperationException]::new($Message, $InnerException)
    $exception.Data['StatusCode'] = $StatusCode
    # HTTP statuses of the earlier attempts of the same request (retries), and whether nothing was sent at all.
    $exception.Data['PriorStatus'] = (@($PriorStatus) -join ',')
    $exception.Data['NotSent'] = [bool]$NotSent
    $exception.Data['Method'] = $Method
    $exception.Data['Path'] = $Path
    $exception.Data['GraphErrorCode'] = $ErrorCode
    $exception.Data['RequestId'] = $RequestId
    $exception.Data['ClientRequestId'] = $ClientRequestId
    $exception.Data['SentProperties'] = (@($SentProperty) -join ',')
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
    if (($script:IbrReadOnlyLock -or $script:IbrReadOnlySession) -and $Method -ne 'GET') {
        throw (New-IbrGraphRequestException -Message ("[{0}] {1} refused: the Graph session is read only ({2}). Nothing was written." -f $Step, $Method, $(if ($script:IbrReadOnlyReason) { $script:IbrReadOnlyReason } else { 'read only mode' })) -StatusCode 0 -NotSent)
    }
    if ($null -ne $script:IbrApplicationWrite -and $Method -ne 'GET') {
        $current = Get-IbrGraphContext
        if ($null -eq $current -or [string]$current.TenantId -ne $script:IbrApplicationWrite.TenantId -or [string]$current.ClientId -ne $script:IbrApplicationWrite.ClientId -or [string]$current.AuthType -ne 'AppOnly') {
            throw (New-IbrGraphRequestException -Message ("[{0}] {1} refused: the current Graph session is not the application and tenant checked at the sign-in. Nothing was written." -f $Step, $Method) -StatusCode 0 -NotSent)
        }
    }
    $fullUri = Resolve-IbrGraphUri -Uri $Uri -Api $Api -Method $Method
    $policy = $script:IbrGraphWritePolicy
    if ($null -ne $policy -and $Method -ne 'GET') {
        $key = '{0} {1}' -f $Method, ([Uri]$fullUri).AbsolutePath
        if ($policy.Tripped -or @($policy.Allowed | Where-Object { $key -match $_ }).Count -eq 0) {
            $policy.Tripped = $true
            $policy.Refused.Add($key)
            if ($null -ne $script:IbrGraphRequestJournal) { $script:IbrGraphRequestJournal.Add([pscustomobject]@{ time = [datetime]::UtcNow.ToString('HH:mm:ss'); method = $Method; path = ([Uri]$fullUri).AbsolutePath; query = ''; outcome = 'Refused' }) }
            throw (New-IbrGraphRequestException -Message ("[{0}] {1} refused: not a write of the plan (write policy). Every later write is refused." -f $Step, $key) -StatusCode 0 -NotSent)
        }
    }
    $json = if ($PSBoundParameters.ContainsKey('Body')) { ConvertTo-IbrJson -InputObject $Body -Compress } else { $null }

    $priorStatus = [Collections.Generic.List[int]]::new()
    for ($attempt = 1; ; $attempt++) {
        try {
            $response = Invoke-IbrGraphRawRequest -Method $Method -Uri $fullUri -Body $json
            if ($Method -ne 'GET') { $script:IbrGraphWritesAnswered++ }
            if ($null -eq $response) { return $null }
            # 204 No Content (PATCH, assign, DELETE) comes back as an empty string.
            if ($response -is [string] -and [string]::IsNullOrWhiteSpace($response)) { return $null }
            $parsed = if ($response -is [string]) { ConvertFrom-IbrJson -Json $response } else { $response }
            if ($null -ne $policy -and $Method -eq 'POST' -and $null -ne $parsed) {
                # A create of the plan succeeded: allow writes under that new object only.
                foreach ($createPattern in @($policy.Create.Keys)) {
                    if ($key -notmatch $createPattern) { continue }
                    $newIdProperty = $parsed.PSObject.Properties['id']
                    if ($null -eq $newIdProperty -or -not [string]$newIdProperty.Value) { continue }
                    $learned = '^(POST|PATCH|PUT) ' + [regex]::Escape([string]$policy.Create[$createPattern] + '/' + [string]$newIdProperty.Value) + '(/.*)?$'
                    if (-not $policy.Allowed.Contains($learned)) { $policy.Allowed.Add($learned); $policy.Learned.Add($learned) }
                }
            }
            return $parsed
        }
        catch {
            $info = Get-IbrHttpErrorInfo -ErrorRecord $_
            $path = ([Uri]$fullUri).AbsolutePath
            if ($info.StatusCode -in $script:IbrRetryableGraphStatus -and $attempt -le $MaxRetries) {
                $delay = Get-IbrRetryDelaySeconds -Attempt $attempt -RetryAfterSeconds $info.RetryAfterSeconds
                Write-IbrLog ("[{0}] {1} {2} returned HTTP {3}. Retry {4}/{5} in {6} s." -f $Step, $Method, $path, $info.StatusCode, $attempt, $MaxRetries, $delay) -Level WARN
                $priorStatus.Add([int]$info.StatusCode)
                Start-IbrSleep -Seconds $delay
                continue
            }
            $statusText = if ($info.StatusCode) { "HTTP $($info.StatusCode)" } else { 'no HTTP status' }
            if ($info.ErrorCode) { $statusText += ', ' + $info.ErrorCode }
            $sentProperties = @(Get-IbrJsonPropertyName -Json $json)
            $diagnostic = Format-IbrGraphErrorDiagnostic -RequestId $info.RequestId -ClientRequestId $info.ClientRequestId -SentProperty $sentProperties
            $diagnosticText = if ($diagnostic) { " ($diagnostic)" } else { '' }
            throw (New-IbrGraphRequestException -Message ("[{0}] {1} {2} failed ({3}): {4}{5}" -f $Step, $Method, $path, $statusText, $info.Message, $diagnosticText) -StatusCode $info.StatusCode -InnerException $_.Exception -Method $Method -Path $path -ErrorCode $info.ErrorCode -PriorStatus @($priorStatus) -RequestId $info.RequestId -ClientRequestId $info.ClientRequestId -SentProperty $sentProperties)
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

function Get-IbrEndpointItem {
    <#
    .SYNOPSIS
        Objects of a catalog endpoint (Get-IbrEndpointGroup): every page of a collection, or the
        one object of a singleton, with the id and the name the catalog gives it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Group, [string]$Step = 'Graph')
    if ($null -eq $Group.Singleton) { return (Get-IbrGraphCollection -Uri $Group.Path -Api $Group.Api -Step $Step) }
    $answer = Invoke-IbrGraphRequest -Method GET -Uri $Group.Path -Api $Group.Api -Step $Step
    if ($null -eq $answer -or $null -ne $answer.PSObject.Properties['value']) { throw "[$Step] The response of $($Group.Path) is not one object." }
    $item = [ordered]@{ id = [string]$Group.Singleton.id; displayName = [string]$Group.Singleton.displayName }
    foreach ($property in $answer.PSObject.Properties) { if ($property.Name -notin @('id', 'displayName', '@odata.context')) { $item[$property.Name] = $property.Value } }
    return [pscustomobject]$item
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

function Get-IbrGraphWriteAnswerCount {
    <#
    .SYNOPSIS
        Number of writes (POST, PATCH, PUT, DELETE) Graph answered with success since the module was
        loaded. The restore compares it around a creation: no write answered and a refusal of the
        create request itself prove that nothing was created.
    #>
    [CmdletBinding()]
    [OutputType([long])]
    param()
    return [long]$script:IbrGraphWritesAnswered
}

function Test-IbrGraphCreateNotDone {
    <#
    .SYNOPSIS
        True only when an error thrown during a creation proves that Graph created nothing: the
        request was refused before it was sent, or Graph answered HTTP 4xx (not 408) on every attempt
        (429 retries included) and no write of the creation was answered with success before. Any
        other case (5xx, 408, timeout, network error, a write already answered) leaves the outcome
        unknown.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)]$ErrorRecord, [long]$WritesAnsweredBefore = -1)
    if ($WritesAnsweredBefore -ge 0 -and (Get-IbrGraphWriteAnswerCount) -ne $WritesAnsweredBefore) { return $false }
    $exception = if ($ErrorRecord -is [Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    while ($null -ne $exception -and -not $exception.Data.Contains('StatusCode')) { $exception = $exception.InnerException }
    if ($null -eq $exception) { return $false }
    if ([bool]$exception.Data['NotSent']) { return $true }
    $statuses = @([int]$exception.Data['StatusCode']) + @(([string]$exception.Data['PriorStatus']).Split(',', [StringSplitOptions]::RemoveEmptyEntries) | ForEach-Object { [int]$_ })
    return (@($statuses | Where-Object { $_ -lt 400 -or $_ -gt 499 -or $_ -eq 408 }).Count -eq 0)
}

function Test-IbrGraphObjectNotFound {
    <#
    .SYNOPSIS
        True when an error thrown by Invoke-IbrGraphRequest says that the object read by its id does not
        exist: HTTP 404, or HTTP 400 with the exact Graph error code ResourceNotFound (Intune answers so
        for a configuration policy that was just deleted). The HTTP 400 case counts only for a GET whose
        path ends with the id that was read; any other HTTP 400 stays a real error.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)]$ErrorRecord, [Parameter(Mandatory = $true)][string]$Id)
    $exception = if ($ErrorRecord -is [Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    while ($null -ne $exception -and -not $exception.Data.Contains('StatusCode')) { $exception = $exception.InnerException }
    if ($null -eq $exception) { return $false }
    $status = [int]$exception.Data['StatusCode']
    if ($status -eq 404) { return $true }
    if ($status -ne 400 -or -not $Id) { return $false }
    $code = [string]$exception.Data['GraphErrorCode']
    $method = [string]$exception.Data['Method']
    $path = [string]$exception.Data['Path']
    return ($code -ceq 'ResourceNotFound' -and $method -eq 'GET' -and $path.EndsWith('/' + $Id, [StringComparison]::OrdinalIgnoreCase))
}

#endregion

Export-ModuleMember -Function @(
    'Set-IbrGraphSettings', 'Get-IbrGraphSettings', 'Set-IbrGraphDestination', 'Set-IbrGraphTransport', 'Get-IbrGraphTransport', 'Start-IbrGraphRequestJournal', 'Stop-IbrGraphRequestJournal', 'Get-IbrGraphRequestJournal', 'Set-IbrGraphWritePolicy', 'Get-IbrGraphWritePolicyState',
    'Assert-IbrGraphModule', 'Get-IbrGraphContext', 'Test-IbrAuthCertificate', 'Get-IbrGraphSessionMode', 'Set-IbrGraphSessionMode', 'New-IbrAuthException', 'Resolve-IbrSignInMode', 'Disconnect-IbrGraph', 'Connect-IbrGraph',
    'Get-IbrHttpErrorInfo', 'Format-IbrGraphErrorDiagnostic', 'Get-IbrJsonPropertyName', 'Get-IbrRetryDelaySeconds', 'Resolve-IbrGraphUri', 'Invoke-IbrGraphRequest',
    'Get-IbrGraphCollection', 'Get-IbrEndpointItem', 'Get-IbrGraphErrorStatus', 'Get-IbrGraphWriteAnswerCount', 'Test-IbrGraphCreateNotDone', 'Test-IbrGraphObjectNotFound'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBhu31jeDrj9BvJ
# Q8uc2dJv7M1qGFJQ+TgBC7YXWQgf46CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEICdhWsTgr/iGkJv6F52Yivuxn9gErZVq/fBjJC4275VvMA0GCSqG
# SIb3DQEBAQUABIIBgGpIeW8rNNztklbEW+MgjoYmRbPiMTkiX54lGa0n+UDBWtCX
# CUhO3kVaLVfWGJOVPRERRygjnz4d+bjECIg0/W/43pgoNtMepAHspelKLV7UmP7L
# eCWfiIched8ceEZlX++q4MfA78kNAdAjv6OMW4OwAJcIIUNdJtQmT0eNqKQPnL+V
# 1ZoyovhpIL5sjQaln6Hf7/9HByToCymTQmt6RkZT9lwow+a7dN+1w5GzrURq2kcI
# Q9pYh1V9f5k073EbYaiWfMTIxrPHzmkNvGF4MmC28aR8C4jDmqKuzx7p4R8GsZe2
# RMdNTdAZp+eip+nGW7bykCFfrEddyyRc6OZuboJ1GJFZdPmhWHG6sAfef1ceyARP
# DsX1tNds5AvcHSl2dq4+ic8zdCQkKz7gR7NJ43lMBOgAZcAmMZYwTJxkCVxxuZS+
# IjS4W+jskbE6AcfSu3gAYZmaXXJwDE8rvo1g+gIeEXu/CSEA7ObdfwcC6IO2FRVO
# uOWCN9oM5S9/k0BNXaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjUxOTU0
# NTlaMC8GCSqGSIb3DQEJBDEiBCAV2mWNeDQObL0QKcpWoAGe1oie/UbSZID/h+H5
# Y77USjANBgkqhkiG9w0BAQEFAASCAgAtOAR1sOyMxqwEERd49YW0ji0bwsjxIuFE
# 3y3obUE10W/eZtbyiYvjwio6Y8CGtJt/PFtppXWv1psLMmEG7RshROIWfcl4Wpms
# ujKTOslEUmQM+H9Zf3OyVgrCcZN0qx7fjvLfr0YryVFXC1TNepXWcprLPdAIpgwI
# RU+shsu1prz7G8Q+TNoL0HCDU+5g+cDfz58B4PKqfk8qUXFfZHkMTYlAvRWtrcxR
# Gw7ccZlXf3IGplhDKGoVbMKlj14G9XaH07H1Wl1ID6sR2H2MJwvD/Fdc2GWXP8vt
# LHz84qLRuxSOUeySHNeOFyqJq3CQqEDKGqyyJVBSl4CvZCIY28KOJ6+fSAJgqWR4
# bVYJz6iF10ji4R2Ojxm1iegVWkmv+gZ1bHRp5x1kcjRrOZh7ByeL9fFdlB+EpB7H
# QUZS2Zc6QSYJRIt2ZU1Om+8n39nAaqCQNwhl7d5jPljvHamPzhdjXn5NYH1+6NjE
# FMWa1+yglaisnx4Ca3LHbrLhSHoD94C4a4HwdwUm/dke7fxsSjJVBy+q/VHTSIFj
# hbFlpUVtWlatx22VfjfAKbV/mCv/7PoiW1NBbusrKBJTZyKl6QXQfIZRmQyRdjpT
# /3Um/xMKZ+LpQrj75aQ/o9THqZIeslGCp30cCUTaSeOj0Uie2/VbeyQQwQtfZ65W
# dFmvy+0fmA==
# SIG # End signature block
