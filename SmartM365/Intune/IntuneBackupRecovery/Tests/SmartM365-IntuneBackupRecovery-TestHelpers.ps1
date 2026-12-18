<#
.SYNOPSIS
    Test helpers for Smart Intune Backup & Recovery: a fake Microsoft Graph that serves the
    anonymized fixture Tests\Fixtures\FakeTenant.json through Set-IbrGraphTransport.

.DESCRIPTION
    Resolution order for a request '<METHOD> <api> <path>[?<query>]':
      1. errors: throws an exception carrying Response.StatusCode, like the Graph SDK.
      2. routes: exact key (query decoded).
      3. GET <collection>/<id>: the item with that id in the <collection> route (query ignored).
      4. GET .../assignments: empty collection.
      5. GET v1.0 /groups?$filter=id in (...): the fixture groups with those ids.
      6. anything else: HTTP 404.
    Every request is recorded in $script:IbrFakeRequests. No network request is sent.

.VERSION
    0.1.0
#>

function New-IbrFakeHttpException {
    param([int]$StatusCode, [string]$Message = 'Fake Graph error', [int]$RetryAfterSeconds = 0)
    $exception = [Exception]::new("Response status code does not indicate success: $StatusCode. $Message")
    $headers = [pscustomobject]@{ RetryAfter = $null }
    if ($RetryAfterSeconds -gt 0) { $headers.RetryAfter = [pscustomobject]@{ Delta = [TimeSpan]::FromSeconds($RetryAfterSeconds); Date = $null } }
    $exception | Add-Member -NotePropertyName Response -NotePropertyValue ([pscustomobject]@{ StatusCode = $StatusCode; Headers = $headers })
    return $exception
}

function ConvertTo-IbrFakeRequestKey {
    param([string]$Method, [string]$Uri)
    $match = [regex]::Match($Uri, '^https://graph\.microsoft\.com/(?<Api>beta|v1\.0)(?<Path>/[^?]*)(\?(?<Query>.*))?$')
    if (-not $match.Success) { throw "Fake Graph: unexpected URI $Uri" }
    $path = [Uri]::UnescapeDataString($match.Groups['Path'].Value)
    $query = if ($match.Groups['Query'].Success) { [Uri]::UnescapeDataString($match.Groups['Query'].Value) } else { '' }
    return [pscustomobject]@{ Api = $match.Groups['Api'].Value; Path = $path; Query = $query; Key = ('{0} {1} {2}{3}' -f $Method, $match.Groups['Api'].Value, $path, $(if ($query) { '?' + $query } else { '' })) }
}

function Initialize-IbrFakeGraph {
    <#
    .SYNOPSIS
        Loads the fixture (optionally modified by -Mutate) and installs the fake transport.
    #>
    param(
        [string]$FixturePath = (Join-Path $PSScriptRoot 'Fixtures\FakeTenant.json'),
        [scriptblock]$Mutate
    )

    $script:IbrFakeTenant = ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($FixturePath)) -DateKind String -Depth 100 -AsHashtable
    if ($Mutate) { & $Mutate $script:IbrFakeTenant }
    $script:IbrFakeRequests = [Collections.Generic.List[string]]::new()
    Set-IbrGraphTransport -Transport {
        param($Method, $Uri, $Body)
        $request = ConvertTo-IbrFakeRequestKey -Method $Method -Uri $Uri
        $script:IbrFakeRequests.Add($request.Key)
        $tenant = $script:IbrFakeTenant

        if ($tenant.errors.Contains($request.Key)) {
            $failure = $tenant.errors[$request.Key]
            throw (New-IbrFakeHttpException -StatusCode ([int]$failure.status) -Message ([string]$failure.message) -RetryAfterSeconds ([int]$(if ($failure.Contains('retryAfter')) { $failure.retryAfter } else { 0 })))
        }
        if ($tenant.routes.Contains($request.Key)) { return (ConvertTo-Json -InputObject $tenant.routes[$request.Key] -Depth 100 -Compress) }

        if ($Method -eq 'GET') {
            $slash = $request.Path.LastIndexOf('/')
            $collectionKey = 'GET {0} {1}' -f $request.Api, $request.Path.Substring(0, $slash)
            $id = $request.Path.Substring($slash + 1)
            if ($tenant.routes.Contains($collectionKey)) {
                $found = @($tenant.routes[$collectionKey].value | Where-Object { [string]$_.id -eq $id })
                if ($found.Count -eq 1) { return (ConvertTo-Json -InputObject $found[0] -Depth 100 -Compress) }
            }
            if ($request.Path.EndsWith('/assignments')) { return '{"value":[]}' }
            if ($request.Api -eq 'v1.0' -and $request.Path -eq '/groups') {
                $ids = @([regex]::Matches($request.Query, "'([^']+)'") | ForEach-Object { $_.Groups[1].Value })
                $groups = @($tenant.groups | Where-Object { [string]$_.id -in $ids })
                return (ConvertTo-Json -InputObject ([ordered]@{ value = $groups }) -Depth 100 -Compress)
            }
        }
        throw (New-IbrFakeHttpException -StatusCode 404 -Message ("Fake Graph has no route for {0}" -f $request.Key))
    }
}

function Clear-IbrFakeGraph {
    Set-IbrGraphTransport -Transport $null
}

function Get-IbrTestCatalogPath {
    return (Join-Path (Split-Path -Path $PSScriptRoot -Parent) 'Catalog\SmartM365.IntuneBackupRecovery.Catalog.json')
}
