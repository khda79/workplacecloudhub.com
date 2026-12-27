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
    1.1.0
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

#region Writable fake tenant (restore tests)

$script:IbrFakeChildNames = @('settings', 'localizedNotificationMessages', 'definitionValues', 'categories', 'relationships', 'assignments')
$script:IbrFakeActions = @('assign', 'scheduleActionsForRules', 'updateDefinitionValues', 'targetApps', 'setPriority', 'updateRelationships', 'updateSettings', 'categories/$ref')

function Copy-IbrFakeValue {
    param($Value)
    if ($null -eq $Value) { return $null }
    $copy = ConvertFrom-Json -InputObject (ConvertTo-Json -InputObject $Value -Depth 100 -Compress) -AsHashtable -DateKind String -Depth 100 -NoEnumerate
    # Keep one-element arrays as arrays.
    if ($copy -is [array]) { return , $copy }
    return $copy
}

function Find-IbrFakeItem {
    <#
    .SYNOPSIS
        Resolves '<api> <path>' to the deepest stored item: returns Collection, Id, Item and Suffix.
    #>
    param([string]$Api, [string]$Path)
    $best = $null
    foreach ($collectionKey in @($script:IbrFakeStore.Collections.Keys)) {
        $parts = $collectionKey.Split(' ', 2)
        if ($parts[0] -ne $Api) { continue }
        $prefix = $parts[1] + '/'
        if (-not $Path.StartsWith($prefix)) { continue }
        $rest = $Path.Substring($prefix.Length)
        $id = $rest.Split('/')[0]
        $item = $script:IbrFakeStore.Collections[$collectionKey][$id]
        if ($null -eq $item) { continue }
        if ($null -eq $best -or $prefix.Length -gt $best.PrefixLength) {
            $suffix = if ($rest.Length -gt $id.Length) { $rest.Substring($id.Length + 1) } else { '' }
            $best = [pscustomobject]@{ Collection = $collectionKey; Id = $id; Item = $item; Suffix = $suffix; PrefixLength = $prefix.Length; ItemKey = ('{0} {1}{2}' -f $Api, $prefix, $id) }
        }
    }
    return $best
}

function Get-IbrFakeChildList {
    param([string]$ItemKey, [string]$Suffix, [switch]$Create)
    $children = $script:IbrFakeStore.Children
    if (-not $children.ContainsKey($ItemKey)) {
        if (-not $Create) { return $null }
        $children[$ItemKey] = @{}
    }
    if (-not $children[$ItemKey].ContainsKey($Suffix)) {
        if (-not $Create) { return $null }
        $children[$ItemKey][$Suffix] = [Collections.Generic.List[object]]::new()
    }
    return , $children[$ItemKey][$Suffix]
}

function Set-IbrFakeAppRelationship {
    # As Intune: the app gets its links to the apps it uses, each of these apps shows the same link as "parent",
    # and the links that start from another app do not change.
    param($Owner, [object[]]$Values = @())
    $prefix = $Owner.Collection
    $links = { param($Key) @(Get-IbrFakeChildList -ItemKey $Key -Suffix 'relationships' | ForEach-Object { $_ } | Where-Object { $null -ne $_ }) }
    $own = [Collections.Generic.List[object]]::new()
    foreach ($link in @(& $links $Owner.ItemKey)) { if ([string]$link['targetType'] -eq 'parent') { $own.Add($link) } }
    foreach ($value in $Values) { $copy = Copy-IbrFakeValue $value; $copy['id'] = '{0}_{1}' -f $Owner.Id, $copy['targetId']; $copy['targetType'] = 'child'; $own.Add($copy) }
    foreach ($otherId in @($script:IbrFakeStore.Collections[$prefix].Keys)) {
        if ($otherId -eq $Owner.Id) { continue }
        $otherKey = "$prefix/$otherId"
        $before = @(& $links $otherKey)
        $kept = @($before | Where-Object { -not ([string]$_['targetType'] -eq 'parent' -and [string]$_['targetId'] -eq $Owner.Id) })
        $added = @(foreach ($value in $Values) { if ([string]$value['targetId'] -eq $otherId) { $mirror = Copy-IbrFakeValue $value; $mirror['id'] = '{0}_{1}' -f $Owner.Id, $otherId; $mirror['targetId'] = $Owner.Id; $mirror['targetType'] = 'parent'; $mirror } })
        if ($before.Count -gt 0 -or $added.Count -gt 0) { Set-IbrFakeChildList -ItemKey $otherKey -Suffix 'relationships' -Values @($kept + $added) }
    }
    Set-IbrFakeChildList -ItemKey $Owner.ItemKey -Suffix 'relationships' -Values $own.ToArray()
}

function Set-IbrFakeChildList {
    param([string]$ItemKey, [string]$Suffix, [object[]]$Values)
    $list = Get-IbrFakeChildList -ItemKey $ItemKey -Suffix $Suffix -Create
    $list.Clear()
    foreach ($value in $Values) {
        $copy = Copy-IbrFakeValue $value
        if ($copy -is [Collections.IDictionary] -and -not $copy.Contains('id')) { $copy['id'] = [guid]::NewGuid().ToString() }
        $list.Add($copy)
    }
}

function Move-IbrFakeWrittenChild {
    # Children sent in a body (settings, ...) and @odata.bind navigations are stored as child lists.
    param([System.Collections.IDictionary]$Item, [string]$ItemKey)
    foreach ($name in @($Item.Keys)) {
        if ($name -in $script:IbrFakeChildNames -and $name -ne 'categories') {
            Set-IbrFakeChildList -ItemKey $ItemKey -Suffix $name -Values @($Item[$name])
            $Item.Remove($name)
        }
        elseif ($name.EndsWith('@odata.bind')) {
            $navigation = $name.Substring(0, $name.Length - '@odata.bind'.Length)
            $cast = ([string]$Item['@odata.type']).TrimStart('#')
            $ids = @(@($Item[$name]) | ForEach-Object { [regex]::Match([string]$_, "\('([^']+)'\)").Groups[1].Value } | ForEach-Object { @{ id = $_ } })
            Set-IbrFakeChildList -ItemKey $ItemKey -Suffix ('{0}/{1}' -f $cast, $navigation) -Values $ids
            $Item.Remove($name)
        }
    }
}

$script:IbrFakeItemTypes = @{ mobileAppPolicySetItem = '#microsoft.graph.officeSuiteApp'; deviceConfigurationPolicySetItem = '#microsoft.graph.windows10CustomConfiguration'; deviceManagementConfigurationPolicyPolicySetItem = '' }
function Set-IbrFakePolicySetItem {
    # Items of a policy set as Intune stores them: each one gets an id and a status.
    param([System.Collections.IDictionary]$PolicySet, [object[]]$Added, [object[]]$Updated, [string[]]$Deleted, [switch]$Replace)
    $items = @($(if (-not $Replace) { $PolicySet['items'] }) | Where-Object { $null -ne $_ -and [string]$_['id'] -notin $Deleted })
    foreach ($entry in @($Updated | Where-Object { $null -ne $_ })) {
        $stored = @($items | Where-Object { [string]$_['id'] -eq [string]$entry['id'] })[0]
        if ($null -eq $stored) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'Unknown policy set item') }
        foreach ($name in @($entry.Keys)) { $stored[$name] = Copy-IbrFakeValue $entry[$name] }
    }
    foreach ($entry in @($Added | Where-Object { $null -ne $_ })) {
        $copy = Copy-IbrFakeValue $entry
        # Intune finds the item type itself and refuses the one it is given (HTTP 400, test tenant, 2026-12-26).
        if ($copy.Contains('itemType')) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'An error has occurred') }
        $copy['itemType'] = [string]$script:IbrFakeItemTypes[([string]$copy['@odata.type'] -replace '^#microsoft\.graph\.', '')]
        $copy['id'] = [guid]::NewGuid().ToString(); $copy['status'] = 'success'; $copy['errorCode'] = 'noError'; $copy['displayName'] = 'Name given by Intune'
        $items += $copy
    }
    $PolicySet['items'] = @($items)
}

function New-IbrFakeStoredItem {
    param([string]$CollectionKey, [System.Collections.IDictionary]$Body)
    if (-not $script:IbrFakeStore.Collections.ContainsKey($CollectionKey)) { $script:IbrFakeStore.Collections[$CollectionKey] = [ordered]@{} }
    $item = Copy-IbrFakeValue $Body
    # Intune gives its own id to the address group of a reusable setting and drops the one it receives (test tenant, 2026-12-26).
    if ($CollectionKey -like '*/reusablePolicySettings') {
        foreach ($group in @($item['settingInstance']['groupSettingCollectionValue'] | Where-Object { $_ })) {
            foreach ($child in @($group['children'] | Where-Object { [string]$_['settingDefinitionId'] -like '*dynamickeywords_addresses_{id}_id' })) { $child['simpleSettingValue']['value'] = '{' + [guid]::NewGuid().ToString() + '}' }
        }
    }
    $item['id'] = [guid]::NewGuid().ToString()
    # Like Graph: the real creation time, which the rollback compares with the journal.
    $item['createdDateTime'] = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
    $item['lastModifiedDateTime'] = '2026-12-18T12:00:00Z'
    # Like Intune (C4, 2026-12-25): a secret OMA-URI value is encrypted, then returned hidden with its reference.
    foreach ($setting in @($item['omaSettings'] | Where-Object { $null -ne $_ -and [string]$_['omaUri'] -in $script:IbrFakeStore.EncryptedOmaUri })) {
        $reference = [guid]::NewGuid().ToString()
        $script:IbrFakeStore.Secrets[$reference] = [string]$setting['value']
        $setting['value'] = '****'; $setting['isEncrypted'] = $true; $setting['secretReferenceValueId'] = $reference
    }
    if ($CollectionKey -like '* /deviceManagement/deviceEnrollmentConfigurations') {
        # Like Intune (probe24): a new enrollment configuration gets the next priority of its kind, whatever the body says.
        $highest = 0
        foreach ($existing in @($script:IbrFakeStore.Collections[$CollectionKey].Values)) { if ([string]$existing['@odata.type'] -eq [string]$item['@odata.type'] -and [int]$existing['priority'] -gt $highest) { $highest = [int]$existing['priority'] } }
        $item['priority'] = $highest + 1
    }
    # Like Intune (test tenant, 2026-12-25): a new portal profile gets the values of Intune for four properties, whatever the body says.
    if ($CollectionKey -like '* /deviceManagement/intuneBrandingProfiles') {
        $item['companyPortalBlockedActions'] = @([ordered]@{ platform = 'android'; ownerType = 'company'; action = 'remove' })
        foreach ($name in 'isRemoveDeviceDisabled', 'isFactoryResetDisabled', 'showConfigurationManagerApps') { $item[$name] = $false }
    }
    if ($CollectionKey -like '* /deviceAppManagement/policySets') { Set-IbrFakePolicySetItem -PolicySet $item -Added @($item['items']) -Replace }
    $script:IbrFakeStore.Collections[$CollectionKey][$item['id']] = $item
    Move-IbrFakeWrittenChild -Item $item -ItemKey ('{0}/{1}' -f $CollectionKey, $item['id'])
    return $item
}

function Initialize-IbrFakeWritableGraph {
    <#
    .SYNOPSIS
        Installs a stateful fake Graph: the fixture (or an empty tenant with -Empty) loaded in
        memory; GET, POST (create, child create, actions), PATCH, PUT and DELETE change it.
        Writes are recorded in $script:IbrFakeStore.Writes (method, path, parsed body).
    #>
    param(
        [string]$FixturePath = (Join-Path $PSScriptRoot 'Fixtures\FakeTenant.json'),
        [switch]$Empty,
        [object[]]$Groups,
        [scriptblock]$Mutate
    )

    $fixture = ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($FixturePath)) -DateKind String -Depth 100 -AsHashtable
    $store = @{
        Collections = @{}
        Children    = @{}
        Groups      = [Collections.Generic.List[object]]::new()
        Errors      = @{}
        # Regex on the request key ('<METHOD> <api> <path>') -> HTTP status; for ids known only at run time.
        ErrorPatterns = [ordered]@{}
        Writes      = [Collections.Generic.List[object]]::new()
        # Ids read by id but left out of their collection list (Intune lists lag behind a creation).
        HiddenFromList = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        # Regex on the request key of a GET -> @{ Count; After; Value }: the next Count reads answer the stale Value list
        # (empty when absent) once a request matching the After regex was sent (assignments shown late after the assign action).
        StaleReads  = [ordered]@{}
        Requests    = [Collections.Generic.List[string]]::new()
        Definitions = @{}
        # Clear-text values of encrypted OMA-URI settings (getOmaSettingPlainTextValue), by secret reference id.
        EncryptedOmaUri = @('./Device/Vendor/MSFT/Contoso/Token')
        Secrets     = @{ '4f2a8c1e-0000-4a00-8000-secretref0001' = 'FakeOmaSecret-7Q2x-NotReal' }
    }
    $script:IbrFakeStore = $store
    # ADMX definitions and presentations are Microsoft data present in every tenant.
    foreach ($key in @($fixture.routes.Keys | Where-Object { $_ -like '*/definitionValues*' })) {
        foreach ($value in @($fixture.routes[$key]['value'])) {
            if ($null -ne $value['definition']) { $store.Definitions[[string]$value['definition']['id']] = Copy-IbrFakeValue $value['definition'] }
            if ($null -ne $value['presentation']) { $store.Definitions[[string]$value['presentation']['id']] = Copy-IbrFakeValue $value['presentation'] }
            foreach ($presentationValue in @($value['presentationValues'])) {
                if ($null -ne $presentationValue -and $null -ne $presentationValue['presentation']) { $store.Definitions[[string]$presentationValue['presentation']['id']] = Copy-IbrFakeValue $presentationValue['presentation'] }
            }
        }
    }
    if (-not $Empty) {
        $routes = $fixture.routes
        $pageKeys = [Collections.Generic.HashSet[string]]::new()
        foreach ($key in @($routes.Keys)) {
            $route = $routes[$key]
            if ($route -isnot [Collections.IDictionary] -or -not $route.Contains('@odata.nextLink')) { continue }
            [void]$pageKeys.Add((ConvertTo-IbrFakeRequestKey -Method GET -Uri ([string]$route['@odata.nextLink'])).Key)
        }
        $collected = @{}
        foreach ($key in @($routes.Keys)) {
            if ($pageKeys.Contains($key)) { continue }
            $match = [regex]::Match($key, '^GET (?<Api>\S+) (?<Path>[^?]+)(\?.*)?$')
            $route = $routes[$key]
            if (-not $match.Success -or $route -isnot [Collections.IDictionary] -or -not $route.Contains('value')) { continue }
            $values = [Collections.Generic.List[object]]::new()
            $page = $route
            while ($null -ne $page) {
                foreach ($value in @($page['value'])) { $values.Add((Copy-IbrFakeValue $value)) }
                $page = if ($page.Contains('@odata.nextLink')) { $routes[(ConvertTo-IbrFakeRequestKey -Method GET -Uri ([string]$page['@odata.nextLink'])).Key] } else { $null }
            }
            $collected['{0} {1}' -f $match.Groups['Api'].Value, $match.Groups['Path'].Value] = $values
        }
        # Root collections first (shortest paths), then child collections under their item.
        foreach ($collectionKey in @($collected.Keys | Sort-Object { $_.Length })) {
            $api, $path = $collectionKey.Split(' ', 2)
            $owner = Find-IbrFakeItem -Api $api -Path $path
            if ($null -ne $owner -and $owner.Suffix) { Set-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix $owner.Suffix -Values @($collected[$collectionKey]); continue }
            $items = [ordered]@{}
            foreach ($value in $collected[$collectionKey]) { if ($value -is [Collections.IDictionary] -and $value.Contains('id')) { $items[[string]$value['id']] = $value } }
            $store.Collections[$collectionKey] = $items
        }
        # Item routes (full reads, $expand) are merged into the stored item.
        foreach ($key in @($routes.Keys)) {
            $match = [regex]::Match($key, '^GET (?<Api>\S+) (?<Path>[^?]+)(\?.*)?$')
            $route = $routes[$key]
            if (-not $match.Success -or $route -isnot [Collections.IDictionary] -or $route.Contains('value')) { continue }
            $owner = Find-IbrFakeItem -Api $match.Groups['Api'].Value -Path $match.Groups['Path'].Value
            if ($null -eq $owner -or $owner.Suffix) { continue }
            foreach ($name in @($route.Keys)) { $owner.Item[$name] = Copy-IbrFakeValue $route[$name] }
        }
        foreach ($key in @($fixture.errors.Keys)) { $store.Errors[$key] = $fixture.errors[$key] }
    }
    $groupSource = if ($PSBoundParameters.ContainsKey('Groups')) { $Groups } elseif ($Empty) { @() } else { @($fixture.groups) }
    foreach ($group in @($groupSource)) { if ($null -ne $group) { $store.Groups.Add((Copy-IbrFakeValue $group)) } }
    if ($Mutate) { & $Mutate $store }

    Set-IbrGraphTransport -Transport {
        param($Method, $Uri, $Body)
        $request = ConvertTo-IbrFakeRequestKey -Method $Method -Uri $Uri
        $store = $script:IbrFakeStore
        $store.Requests.Add($request.Key)
        if ($store.Errors.ContainsKey($request.Key)) {
            $failure = $store.Errors[$request.Key]
            throw (New-IbrFakeHttpException -StatusCode ([int]$failure.status) -Message ([string]$failure.message))
        }
        foreach ($pattern in @($store.ErrorPatterns.Keys)) {
            # A text value 'status|body' answers with this body: an answer (200) or a Graph error with its code.
            if ($request.Key -match $pattern -and $store.ErrorPatterns[$pattern] -is [string]) {
                $status, $answer = ([string]$store.ErrorPatterns[$pattern]).Split('|', 2)
                if ($status -eq '200') { return $answer }
                throw (New-IbrFakeHttpException -StatusCode ([int]$status) -Message $answer)
            }
            if ($request.Key -match $pattern) { throw (New-IbrFakeHttpException -StatusCode ([int]$store.ErrorPatterns[$pattern]) -Message 'Injected fake error') }
        }
        foreach ($pattern in @($store.StaleReads.Keys)) {
            $stale = $store.StaleReads[$pattern]
            if ($Method -eq 'GET' -and $request.Key -match $pattern -and [int]$stale.Count -gt 0 -and @($store.Requests | Where-Object { $_ -match [string]$stale.After }).Count -gt 0) {
                $stale.Count = [int]$stale.Count - 1
                return (ConvertTo-Json -InputObject ([ordered]@{ value = @($stale.Value | Where-Object { $null -ne $_ }) }) -Depth 100 -Compress)
            }
        }
        $parsed = if ($Body) { ConvertFrom-Json -InputObject $Body -AsHashtable -DateKind String -Depth 100 } else { $null }
        if ($Method -ne 'GET') { $store.Writes.Add([pscustomobject]@{ Method = $Method; Api = $request.Api; Path = $request.Path; Body = $parsed }) }
        $api = $request.Api
        $path = $request.Path
        $collectionKey = '{0} {1}' -f $api, $path
        $segments = @($path.Trim('/').Split('/'))
        $json = { param($Value) ConvertTo-Json -InputObject $Value -Depth 100 -Compress }

        # Every setting definition, template and ADMX definition exists in the simulated tenants; ErrorPatterns makes one fail.
        if ($Method -eq 'GET' -and $path -match '^/deviceManagement/(configurationSettings|complianceSettings|configurationPolicyTemplates|groupPolicyDefinitions)/([^/]+)$') { return (& $json ([ordered]@{ id = [Uri]::UnescapeDataString($Matches[2]) })) }
        # The Microsoft update catalog of the simulated tenants offers one expedited release and three Windows versions; a test may give its own.
        if ($Method -eq 'GET' -and $path -eq '/deviceManagement/windowsUpdateCatalogItems' -and -not $store.Collections.ContainsKey($collectionKey)) {
            return (& $json ([ordered]@{ value = @([ordered]@{ '@odata.type' = '#microsoft.graph.windowsQualityUpdateCatalogItem'; id = 'fake-release'; displayName = 'Fake release'; releaseDateTime = '2026-12-08T00:00:00Z'; isExpeditable = $true }) + @('24H2', '25H2', '26H2' | ForEach-Object { [ordered]@{ '@odata.type' = '#microsoft.graph.windowsFeatureUpdateCatalogItem'; id = "fake-$_"; displayName = "Windows 11, version $_"; version = "Windows 11, version $_"; releaseDateTime = '2025-09-30T00:00:00Z' } }) }))
        }
        if ($Method -eq 'GET' -and $api -eq 'v1.0' -and $path -eq '/groups') {
            $ids = @([regex]::Matches($request.Query, "id in \(([^)]*)\)") | ForEach-Object { [regex]::Matches($_.Groups[1].Value, "'([^']+)'") } | ForEach-Object { $_.Groups[1].Value })
            $name = [regex]::Match($request.Query, "displayName eq '((?:[^']|'')*)'")
            $found = if ($ids.Count -gt 0) { @($store.Groups | Where-Object { [string]$_.id -in $ids }) } elseif ($name.Success) { @($store.Groups | Where-Object { [string]$_.displayName -eq $name.Groups[1].Value.Replace("''", "'") }) } else { @($store.Groups) }
            return (& $json ([ordered]@{ value = $found }))
        }

        $secretRead = [regex]::Match($path, "/getOmaSettingPlainTextValue\(secretReferenceValueId='([^']+)'\)$")
        if ($Method -eq 'GET' -and $secretRead.Success) {
            $reference = $secretRead.Groups[1].Value
            if (-not $store.Secrets.ContainsKey($reference)) { throw (New-IbrFakeHttpException -StatusCode 404 -Message 'Unknown secret reference') }
            return (& $json ([ordered]@{ value = $store.Secrets[$reference] }))
        }

        $owner = Find-IbrFakeItem -Api $api -Path $path
        # Intune leaves out the scope tags of a co-management setting when it is read by id; the list gives them (test tenant, 2026-12-26).
        if ($Method -eq 'GET' -and $path -match '^/deviceManagement/deviceEnrollmentConfigurations/[^/]+$' -and $null -ne $owner -and [string]$owner.Item['@odata.type'] -eq '#microsoft.graph.deviceComanagementAuthorityConfiguration') {
            $single = Copy-IbrFakeValue $owner.Item
            $single['roleScopeTagIds'] = @()
            return (& $json $single)
        }
        # Intune never lists the custom profiles of visionOS and tvOS, and refuses to change them (test tenant, 2026-12-26).
        $customProfile = 'apple_customprofile_profile_referred_setting'
        if ($path -like '/deviceManagement/reusablePolicySettings*') {
            if ($Method -eq 'PUT' -and $null -ne $owner -and [string]$owner.Item['settingDefinitionId'] -eq $customProfile) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'An error has occurred') }
            if ($Method -eq 'GET' -and $store.Collections.ContainsKey($collectionKey)) { return (& $json ([ordered]@{ value = @($store.Collections[$collectionKey].Values | Where-Object { [string]$_['settingDefinitionId'] -ne $customProfile -and -not $store.HiddenFromList.Contains([string]$_['id']) }) })) }
        }
        # A role assignment is its own object; the list of its role shows it without its members. A role with assignments cannot be deleted.
        $roles = 'beta /deviceManagement/roleDefinitions'
        if ($path -eq '/deviceManagement/roleAssignments' -and $Method -eq 'POST') {
            $roleId = [regex]::Match([string]$parsed['roleDefinition@odata.bind'], "roleDefinitions\('([^']+)'\)$").Groups[1].Value
            if (-not $roleId -or -not $store.Collections.ContainsKey($roles) -or $null -eq $store.Collections[$roles][$roleId]) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'Unknown role definition') }
            $parsed.Remove('roleDefinition@odata.bind')
            $stored = New-IbrFakeStoredItem -CollectionKey $collectionKey -Body $parsed
            $listed = Copy-IbrFakeValue $stored
            foreach ($name in 'members', 'roleScopeTagIds') { $listed.Remove($name) }
            (Get-IbrFakeChildList -ItemKey ('{0}/{1}' -f $roles, $roleId) -Suffix 'roleAssignments' -Create).Add($listed)
            return (& $json $stored)
        }
        if ($Method -eq 'DELETE' -and $path -match '^/deviceManagement/(roleAssignments|roleDefinitions)/([^/]+)$') {
            $kind = $Matches[1]; $deletedId = $Matches[2]
            if ($kind -eq 'roleDefinitions' -and @((Get-IbrFakeChildList -ItemKey ('{0}/{1}' -f $roles, $deletedId) -Suffix 'roleAssignments') | Where-Object { $null -ne $_ }).Count -gt 0) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'The role has assignments') }
            if ($kind -eq 'roleAssignments') {
                foreach ($itemKey in @($store.Children.Keys | Where-Object { $_ -like "$roles/*" })) {
                    $list = Get-IbrFakeChildList -ItemKey $itemKey -Suffix 'roleAssignments'
                    foreach ($entry in @($list | Where-Object { $null -ne $_ -and [string]$_['id'] -eq $deletedId })) { [void]$list.Remove($entry) }
                }
            }
        }
        switch ($Method) {
            'GET' {
                if ($store.Collections.ContainsKey($collectionKey)) { return (& $json ([ordered]@{ value = @($store.Collections[$collectionKey].Values | Where-Object { -not $store.HiddenFromList.Contains([string]$_['id']) }) })) }
                if ($null -ne $owner -and -not $owner.Suffix) {
                    $copy = Copy-IbrFakeValue $owner.Item
                    # Intune gives the content of a reusable setting only to a request that names it.
                    if ($path -like '/deviceManagement/reusablePolicySettings/*' -and $request.Query -notlike '*$select=*settingInstance*') { $copy.Remove('settingInstance') }
                    $categories = Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix 'categories'
                    if ($null -ne $categories -and -not $copy.Contains('categories') -and $request.Query -like '*expand=categories*') { $copy['categories'] = @($categories) }
                    # Like Graph: $expand=assignments returns the assignments in the item (shell and custom attribute scripts).
                    if ($request.Query -like '*expand=assignments*' -and -not $copy.Contains('assignments')) { $assigned = Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix 'assignments'; $copy['assignments'] = @($assigned | Where-Object { $null -ne $_ }) }
                    return (& $json $copy)
                }
                if ($null -ne $owner) {
                    # Like Graph (test tenant, 2026-12-21): a nested $expand on a child collection is refused.
                    if ($request.Query -match '\(\s*\$expand=') { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'The query specified in the URI is not valid. The request includes a $expand path which is too deep. The maximum depth allowed is 1.') }
                    # Definition values: definition and presentationValues only when expanded; the presentation
                    # values of one value (with their presentation only when expanded) under its id.
                    $perValue = [regex]::Match($owner.Suffix, '^definitionValues/(?<Value>[^/]+)/presentationValues$')
                    if ($perValue.Success) {
                        $storedValues = Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix 'definitionValues'
                        $definitionValue = @(@($storedValues) | Where-Object { $null -ne $_ -and [string]$_['id'] -eq $perValue.Groups['Value'].Value })[0]
                        if ($null -eq $definitionValue) { throw (New-IbrFakeHttpException -StatusCode 404 -Message 'Fake Graph: definition value not found') }
                        $storedPresentations = Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix $owner.Suffix
                        $source = if ($null -ne $storedPresentations) { @($storedPresentations) } else { @($definitionValue['presentationValues']) }
                        $presentationValues = @($source | Where-Object { $null -ne $_ } | ForEach-Object { $copy = Copy-IbrFakeValue $_; if ($request.Query -notmatch 'expand=presentation') { $copy.Remove('presentation') }; $copy })
                        return (& $json ([ordered]@{ value = $presentationValues }))
                    }
                    if ($owner.Suffix -eq 'definitionValues') {
                        $storedValues = Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix 'definitionValues'
                        $definitionValues = @(@($storedValues) | Where-Object { $null -ne $_ } | ForEach-Object {
                                $copy = Copy-IbrFakeValue $_
                                if ($request.Query -notmatch 'expand=.*\bdefinition\b') { $copy.Remove('definition') }
                                if ($request.Query -notmatch 'expand=.*\bpresentationValues\b') { $copy.Remove('presentationValues') }
                                $copy
                            })
                        return (& $json ([ordered]@{ value = $definitionValues }))
                    }
                    $list = Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix $owner.Suffix
                    if ($null -eq $list -and $owner.Item.Contains($owner.Suffix) -and $owner.Item[$owner.Suffix] -is [Collections.IList]) { $list = $owner.Item[$owner.Suffix] }
                    return (& $json ([ordered]@{ value = @($list | Where-Object { $null -ne $_ }) }))
                }
                # One object, not a list (settings of the tenant).
                if ($path -eq '/deviceManagement/settings') { return '{"deviceComplianceCheckinThresholdDays":30,"isScheduledActionEnabled":true}' }
                if ($segments.Count -eq 2) { return '{"value":[]}' }
            }
            'POST' {
                if ($path -match '^/deviceManagement/templates/(?<Template>[^/]+)/createInstance$') {
                    $body = [ordered]@{ templateId = $Matches['Template']; displayName = $parsed['displayName']; description = $parsed['description']; roleScopeTagIds = @($parsed['roleScopeTagIds']); settings = @($parsed['settingsDelta']) }
                    return (& $json (New-IbrFakeStoredItem -CollectionKey 'beta /deviceManagement/intents' -Body $body))
                }
                if ($null -ne $owner -and $owner.Suffix) {
                    $item = $owner.Item
                    switch ($owner.Suffix) {
                        'assign' {
                            $property = @($parsed.Keys)[0]
                            # Company portal profiles: the tool sends no empty filter value; a read gives them back.
                            if ($path -like '*/intuneBrandingProfiles/*') {
                                $parsed = Copy-IbrFakeValue $parsed
                                foreach ($entry in @($parsed[$property])) {
                                    if ($entry.Contains('@odata.type') -or $entry['target'].Contains('deviceAndAppManagementAssignmentFilterType')) { throw (New-IbrFakeHttpException -StatusCode 500 -Message 'An internal server error has occurred') }
                                    $entry['target']['deviceAndAppManagementAssignmentFilterId'] = $null; $entry['target']['deviceAndAppManagementAssignmentFilterType'] = 'none'
                                }
                            }
                            Set-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix 'assignments' -Values @($parsed[$property])
                            return ''
                        }
                        'update' {
                            # Action of a policy set: changes of its items and its whole list of assignments.
                            if ($parsed.Contains('assignments')) { Set-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix 'assignments' -Values @($parsed['assignments']) }
                            Set-IbrFakePolicySetItem -PolicySet $item -Added @($parsed['addedPolicySetItems']) -Updated @($parsed['updatedPolicySetItems']) -Deleted @($parsed['deletedPolicySetItems'])
                            return ''
                        }
                        'scheduleActionsForRules' { $item['scheduledActionsForRule'] = @($parsed['deviceComplianceScheduledActionForRules']); return '' }
                        'targetApps' { $item['apps'] = @($parsed['apps'] | ForEach-Object { $copy = Copy-IbrFakeValue $_; $copy['id'] = [guid]::NewGuid().ToString(); $copy }); return '' }
                        'setPriority' { $item['priority'] = $parsed['priority']; return '' }
                        'updateRelationships' { Set-IbrFakeAppRelationship -Owner $owner -Values @($parsed['relationships'] | Where-Object { $null -ne $_ }); return '' }
                        'updateSettings' { Set-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix 'settings' -Values @($parsed['settings']); return '' }
                        'categories/$ref' {
                            $categoryId = ([string]$parsed['@odata.id']).Split('/')[-1]
                            $category = $store.Collections['beta /deviceAppManagement/mobileAppCategories'][$categoryId]
                            if ($null -eq $category) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'Unknown category') }
                            (Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix 'categories' -Create).Add((Copy-IbrFakeValue $category))
                            return ''
                        }
                        'updateDefinitionValues' {
                            $list = Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix 'definitionValues' -Create
                            $bound = { param($entry) [regex]::Match([string]$entry['definition@odata.bind'], "groupPolicyDefinitions\('([^']+)'\)").Groups[1].Value }
                            # Intune refuses a definition deleted and added in the same request (test tenant, f4-run4, 2026-12-22).
                            $deletedDefinitions = @($list | Where-Object { [string]$_['id'] -in @($parsed['deletedIds']) } | ForEach-Object { [string]$_['definition']['id'] })
                            foreach ($entry in @($parsed['added'])) { if ($null -ne $entry -and (& $bound $entry) -in $deletedDefinitions) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'An error has occurred') } }
                            foreach ($entry in @($parsed['updated'])) {
                                if ($null -eq $entry) { continue }
                                $stored = @($list | Where-Object { [string]$_['id'] -eq [string]$entry['id'] })[0]
                                if ($null -eq $stored -or [string]$stored['definition']['id'] -ne (& $bound $entry)) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'Unknown definition value') }
                                $stored['enabled'] = $entry['enabled']
                                $stored['presentationValues'] = @(@($entry['presentationValues']) | Where-Object { $null -ne $_ } | ForEach-Object {
                                        $presentation = Copy-IbrFakeValue $_
                                        $presentationId = [regex]::Match([string]$presentation['presentation@odata.bind'], "presentations\('([^']+)'\)").Groups[1].Value
                                        $presentation.Remove('presentation@odata.bind')
                                        if (-not $presentation['id']) { $presentation['id'] = [guid]::NewGuid().ToString() }
                                        $presentation['presentation'] = if ($store.Definitions.ContainsKey($presentationId)) { Copy-IbrFakeValue $store.Definitions[$presentationId] } else { [ordered]@{ id = $presentationId } }
                                        $presentation
                                    })
                            }
                            foreach ($deletedId in @($parsed['deletedIds'])) { foreach ($value in @($list | Where-Object { [string]$_['id'] -eq [string]$deletedId })) { [void]$list.Remove($value) } }
                            foreach ($added in @($parsed['added'])) {
                                if ($null -eq $added) { continue }
                                $definitionId = [regex]::Match([string]$added['definition@odata.bind'], "groupPolicyDefinitions\('([^']+)'\)").Groups[1].Value
                                $presentations = @(@($added['presentationValues']) | Where-Object { $null -ne $_ } | ForEach-Object {
                                        $presentation = Copy-IbrFakeValue $_
                                        $presentationId = [regex]::Match([string]$presentation['presentation@odata.bind'], "presentations\('([^']+)'\)").Groups[1].Value
                                        $presentation.Remove('presentation@odata.bind')
                                        $presentation['id'] = [guid]::NewGuid().ToString()
                                        $presentation['presentation'] = if ($store.Definitions.ContainsKey($presentationId)) { Copy-IbrFakeValue $store.Definitions[$presentationId] } else { [ordered]@{ id = $presentationId } }
                                        $presentation
                                    })
                                $definition = if ($store.Definitions.ContainsKey($definitionId)) { Copy-IbrFakeValue $store.Definitions[$definitionId] } else { [ordered]@{ id = $definitionId } }
                                $configurationType = if ($added.Contains('configurationType')) { $added['configurationType'] } else { 'policy' }
                                $list.Add([ordered]@{ id = [guid]::NewGuid().ToString(); enabled = $added['enabled']; configurationType = $configurationType; definition = $definition; presentationValues = $presentations })
                            }
                            return ''
                        }
                        default {
                            $child = Copy-IbrFakeValue $parsed
                            $child['id'] = [guid]::NewGuid().ToString()
                            (Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix $owner.Suffix -Create).Add($child)
                            return (& $json $child)
                        }
                    }
                }
                if ($segments.Count -eq 2) { return (& $json (New-IbrFakeStoredItem -CollectionKey $collectionKey -Body $parsed)) }
            }
            { $_ -in @('PATCH', 'PUT') } {
                if ($null -ne $owner -and -not $owner.Suffix) {
                    $item = $owner.Item
                    if ($Method -eq 'PUT') { foreach ($name in @($item.Keys)) { if ($name -notin @('id', 'createdDateTime')) { $item.Remove($name) } } }
                    foreach ($name in @($parsed.Keys)) { if ($name -ne 'id') { $item[$name] = Copy-IbrFakeValue $parsed[$name] } }
                    $item['lastModifiedDateTime'] = '2026-12-18T13:00:00Z'
                    Move-IbrFakeWrittenChild -Item $item -ItemKey $owner.ItemKey
                    return ''
                }
                if ($null -ne $owner) {
                    $childSuffix = $owner.Suffix.Substring(0, $owner.Suffix.LastIndexOf('/'))
                    $childId = $owner.Suffix.Split('/')[-1]
                    $list = Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix $childSuffix
                    $child = @($list | Where-Object { [string]$_['id'] -eq $childId }) | Select-Object -First 1
                    if ($null -ne $child) { foreach ($name in @($parsed.Keys)) { $child[$name] = Copy-IbrFakeValue $parsed[$name] }; return '' }
                }
            }
            'DELETE' {
                if ($null -ne $owner -and -not $owner.Suffix) {
                    if ($owner.Collection -eq 'beta /deviceAppManagement/mobileApps') {
                        # As Intune: an app linked to another one, in either direction, is not deleted.
                        if (@(Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix 'relationships' | ForEach-Object { $_ } | Where-Object { $null -ne $_ }).Count -gt 0) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'Cannot delete this app as it is the parent of another app') }
                        foreach ($other in @($store.Collections[$owner.Collection].Keys)) { if (@(Get-IbrFakeChildList -ItemKey "$($owner.Collection)/$other" -Suffix 'relationships' | ForEach-Object { $_ } | Where-Object { $null -ne $_ -and [string]$_['targetId'] -eq $owner.Id }).Count -gt 0) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'Cannot delete this app as it is the child of another app') } }
                    }
                    $store.Collections[$owner.Collection].Remove($owner.Id)
                    $store.Children.Remove($owner.ItemKey)
                    return ''
                }
                if ($null -ne $owner) {
                    $childSuffix = $owner.Suffix.Substring(0, [Math]::Max(0, $owner.Suffix.LastIndexOf('/')))
                    $childId = $owner.Suffix.Split('/')[-1]
                    $list = Get-IbrFakeChildList -ItemKey $owner.ItemKey -Suffix $childSuffix
                    $child = @($list | Where-Object { [string]$_['id'] -eq $childId }) | Select-Object -First 1
                    if ($null -ne $child) { [void]$list.Remove($child); return '' }
                }
            }
        }
        throw (New-IbrFakeHttpException -StatusCode 404 -Message ("Fake Graph has no resource for {0}" -f $request.Key))
    }
}

function New-TestProtection([string]$Text = 'Correct-Horse-Battery-42') {  # secret-scan:allow
    $secure = [Security.SecureString]::new(); foreach ($character in $Text.ToCharArray()) { $secure.AppendChar($character) }
    New-IbrPasswordProtection -Password $secure -Iterations 100000
}

function New-TestIntuneWin {
    # A package as the Content Prep Tool writes it: content = HMAC | IV | AES-256-CBC data.
    param([string]$Path, [int]$Size = 50000, [string]$Change = '', [string]$SetupFile = 'setup.exe')
    $random = [Security.Cryptography.RandomNumberGenerator]
    $plain = $random::GetBytes($Size)
    # The content of a real package is a zip file.
    if ($Change -ne 'NotZip') { [BitConverter]::GetBytes([uint32]0x04034B50).CopyTo($plain, 0) }
    $aes = [Security.Cryptography.Aes]::Create()
    $macKey = $random::GetBytes(32)
    $cipher = $aes.EncryptCbc($plain, $aes.IV, [Security.Cryptography.PaddingMode]::PKCS7)
    $mac = [Security.Cryptography.HMACSHA256]::HashData($macKey, [byte[]]($aes.IV + $cipher))
    $digest = [Security.Cryptography.SHA256]::HashData($plain)
    $key = $aes.Key
    if ($Change -eq 'Digest') { $digest = $random::GetBytes(32) }
    if ($Change -eq 'Key') { $key = $random::GetBytes(32) }
    if ($Change -eq 'Size') { $Size++ }
    if ($Change -eq 'Data') { $cipher[1000] = $cipher[1000] -bxor 1 }
    $contentMac = if ($Change -eq 'Prefix') { $random::GetBytes(32) } else { $mac }
    $content = [byte[]]($contentMac + $aes.IV + $cipher)
    $base64 = { param($Bytes) [Convert]::ToBase64String($Bytes) }
    $doctype = if ($Change -eq 'Dtd') { '<!DOCTYPE ApplicationInfo [<!ENTITY x "y">]>' } else { '' }
    $xml = $doctype + '<ApplicationInfo xmlns:xsd="http://www.w3.org/2001/XMLSchema" ToolVersion="1.8.6.0"><Name>Contoso tool</Name><UnencryptedContentSize>' + $Size + '</UnencryptedContentSize><FileName>IntunePackage.intunewin</FileName><SetupFile>' + $SetupFile + '</SetupFile><EncryptionInfo><EncryptionKey>' + (& $base64 $key) + '</EncryptionKey><MacKey>' + (& $base64 $macKey) + '</MacKey><InitializationVector>' + (& $base64 $aes.IV) + '</InitializationVector><Mac>' + (& $base64 $mac) + '</Mac><ProfileIdentifier>ProfileVersion1</ProfileIdentifier><FileDigest>' + (& $base64 $digest) + '</FileDigest><FileDigestAlgorithm>SHA256</FileDigestAlgorithm></EncryptionInfo></ApplicationInfo>'
    [void][IO.Directory]::CreateDirectory((Split-Path $Path -Parent))
    $zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($entry in @(@('IntuneWinPackage/Contents/IntunePackage.intunewin', $content), @('IntuneWinPackage/Metadata/Detection.xml', [Text.Encoding]::UTF8.GetBytes($xml)))) {
            $stream = $zip.CreateEntry($entry[0], [IO.Compression.CompressionLevel]::NoCompression).Open()
            try { $stream.Write([byte[]]$entry[1], 0, $entry[1].Length) } finally { $stream.Dispose() }
        }
    }
    finally { $zip.Dispose() }
    return [pscustomobject]@{ Path = $Path; Content = $content; PackageId = [Convert]::ToHexString($mac).ToLowerInvariant(); Key = (& $base64 $key) }
}

function New-TestMsi {
    # A small MSI database: enough to be read, not to be installed. Padding changes its size, Mark its bytes.
    param([string]$Path, [string]$ProductCode = '{5F0C3B2A-6D41-4E8B-9A57-2C1D7E3F9B10}', [string]$Version = '1.2.3', [string]$UpgradeCode = '{A3E1D6C4-2B7F-4A90-8C35-6E9F1B2D4C78}', [string]$AllUsers = '1', [string]$Mark = 'A', [switch]$Service)
    [void][IO.Directory]::CreateDirectory((Split-Path $Path -Parent))
    $call = { param($Object, [string]$Name, [object[]]$Argument) $Object.GetType().InvokeMember($Name, [Reflection.BindingFlags]::InvokeMethod, $null, $Object, $Argument) }
    $installer = New-Object -ComObject WindowsInstaller.Installer
    $database = & $call $installer 'OpenDatabase' @($Path, 3)
    try {
        $rows = [ordered]@{ ProductCode = $ProductCode; ProductVersion = $Version; ProductName = 'Contoso MSI'; Manufacturer = 'Contoso Ltd'; UpgradeCode = $UpgradeCode; ProductLanguage = '1033'; Mark = $Mark; ALLUSERS = $AllUsers }
        $queries = @('CREATE TABLE `Property` (`Property` CHAR(72) NOT NULL, `Value` CHAR(0) NOT NULL LOCALIZABLE PRIMARY KEY `Property`)') + @($rows.Keys | Where-Object { $rows[$_] } | ForEach-Object { "INSERT INTO ``Property`` (``Property``, ``Value``) VALUES ('{0}', '{1}')" -f $_, $rows[$_] })
        if ($Service) { $queries += 'CREATE TABLE `ServiceInstall` (`ServiceInstall` CHAR(72) NOT NULL PRIMARY KEY `ServiceInstall`)', "INSERT INTO ``ServiceInstall`` (``ServiceInstall``) VALUES ('Contoso')" }
        foreach ($query in $queries) {
            $view = & $call $database 'OpenView' @($query)
            [void](& $call $view 'Execute'); [void](& $call $view 'Close')
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($view)
        }
        [void](& $call $database 'Commit')
    }
    finally { foreach ($object in $database, $installer) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($object) } }
    return (Get-Item -LiteralPath $Path)
}

function New-TestMsix {
    # An unsigned MSIX (or bundle) with its manifest and random data: enough to be read, not to be installed.
    param([string]$Path, [string]$Name = 'Contoso.TestApp', [string]$Publisher = 'CN=Contoso Test', [string]$Version = '1.0.0.0', [string]$Architecture = 'x64', [int]$Size = 60000, [switch]$Bundle, [string]$Doctype = '')
    [void][IO.Directory]::CreateDirectory((Split-Path $Path -Parent))
    $xml = $Doctype + $(if ($Bundle) { "<Bundle xmlns=`"http://schemas.microsoft.com/appx/2013/bundle`" SchemaVersion=`"6.0`"><Identity Name=`"$Name`" Publisher=`"$Publisher`" Version=`"$Version`"/><Packages><Package Type=`"application`" Version=`"$Version`" Architecture=`"$Architecture`" FileName=`"app.msix`"/><Package Type=`"resource`" Version=`"$Version`" FileName=`"fr.msix`"/><Package Version=`"$Version`" Architecture=`"x86`" FileName=`"de.msix`"/></Packages></Bundle>" }
        else { "<Package xmlns=`"http://schemas.microsoft.com/appx/manifest/foundation/windows10`"><Identity Name=`"$Name`" Publisher=`"$Publisher`" Version=`"$Version`" ProcessorArchitecture=`"$Architecture`"/><Properties><DisplayName>Contoso test app</DisplayName><PublisherDisplayName>Contoso Ltd</PublisherDisplayName></Properties></Package>" })
    $zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($entry in @(@($(if ($Bundle) { 'AppxMetadata/AppxBundleManifest.xml' } else { 'AppxManifest.xml' }), [Text.Encoding]::UTF8.GetBytes($xml)), @('content.bin', [Security.Cryptography.RandomNumberGenerator]::GetBytes($Size)))) {
            $stream = $zip.CreateEntry($entry[0], [IO.Compression.CompressionLevel]::NoCompression).Open()
            try { $stream.Write([byte[]]$entry[1], 0, $entry[1].Length) } finally { $stream.Dispose() }
        }
    }
    finally { $zip.Dispose() }
    return (Get-Item -LiteralPath $Path)
}

function Get-TestBigEndian([int64]$Value, [int]$Size) { $bytes = [BitConverter]::GetBytes($Value); [array]::Reverse($bytes); return , [byte[]]$bytes[(8 - $Size)..7] }

function New-TestZip([string]$Path, [Collections.IDictionary]$Entry) {
    [void][IO.Directory]::CreateDirectory((Split-Path $Path -Parent))
    $zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try { foreach ($name in $Entry.Keys) { $stream = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::NoCompression).Open(); try { $stream.Write([byte[]]$Entry[$name], 0, $Entry[$name].Length) } finally { $stream.Dispose() } } }
    finally { $zip.Dispose() }
    return (Get-Item -LiteralPath $Path)
}

function New-TestIpa {
    # An iOS app file: Info.plist (binary, or XML) and random data. Not signed: never installable.
    param([string]$Path, [string]$BundleId = 'com.contoso.ios', [string]$Version = '2.1.0', [string]$Build = '210', [string]$Title = 'Contoso iOS', [int]$Size = 60000, [switch]$Xml)
    $values = [ordered]@{ CFBundleIdentifier = $BundleId; CFBundleShortVersionString = $Version; CFBundleVersion = $Build; CFBundleDisplayName = $Title; MinimumOSVersion = '15.0' }
    if ($Xml) { $plist = [Text.Encoding]::UTF8.GetBytes('<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd"><plist version="1.0"><dict><key>CFBundleIcons</key><dict><key>CFBundleIdentifier</key><string>wrong.level</string></dict>' + (@($values.Keys | ForEach-Object { "<key>$_</key><string>$([Security.SecurityElement]::Escape($values[$_]))</string>" }) -join '') + '</dict></plist>') }
    else {
        $texts = @($values.Keys) + @($values.Values)
        $body = [Collections.Generic.List[byte]]::new([Text.Encoding]::ASCII.GetBytes('bplist00'))
        $offsets = @(8)
        $body.Add([byte](0xD0 + $values.Count)); foreach ($index in 1..$texts.Count) { $body.Add([byte]$index) }
        foreach ($text in $texts) {
            $offsets += $body.Count
            $wide = $text -match '[^\x00-\x7F]'
            $mark = if ($wide) { 0x60 } else { 0x50 }
            if ($text.Length -lt 15) { $body.Add([byte]($mark + $text.Length)) } else { $body.AddRange([byte[]]@(($mark + 15), 0x10, $text.Length)) }
            $body.AddRange([byte[]]$(if ($wide) { [Text.Encoding]::BigEndianUnicode.GetBytes($text) } else { [Text.Encoding]::ASCII.GetBytes($text) }))
        }
        $table = $body.Count
        foreach ($offset in $offsets) { $body.AddRange((Get-TestBigEndian $offset 2)) }
        $body.AddRange([byte[]]@(0, 0, 0, 0, 0, 0, 2, 1)); foreach ($number in $offsets.Count, 0, $table) { $body.AddRange((Get-TestBigEndian $number 8)) }
        $plist = $body.ToArray()
    }
    return (New-TestZip $Path ([ordered]@{ 'Payload/Contoso.app/Info.plist' = $plist; 'Payload/Contoso.app/Contoso' = [Security.Cryptography.RandomNumberGenerator]::GetBytes($Size); 'Payload/Contoso.app/PlugIns/One.appex/Info.plist' = [byte[]]@(1, 2, 3) }))
}

function New-TestApk {
    # An Android app file: compiled manifest (texts in UTF-8 or UTF-16) and random data. Not signed: never installable.
    param([string]$Path, [string]$Package = 'com.contoso.android', [string]$VersionCode = '37', [string]$VersionName = '3.7', [int]$Size = 60000, [switch]$Utf16, [switch]$NoNames)
    $u2 = { param($Value) [BitConverter]::GetBytes([uint16]$Value) }; $u4 = { param($Value) [BitConverter]::GetBytes([uint32]$Value) }
    # The three first texts are the names that the number table describes.
    $texts = @($(if ($NoNames) { '', '', '' } else { 'versionCode', 'versionName', 'minSdkVersion' })) + @('package', 'manifest', 'uses-sdk', $Package, $VersionName)
    $data = [Collections.Generic.List[byte]]::new(); $offsets = [Collections.Generic.List[byte]]::new()
    foreach ($text in $texts) {
        $offsets.AddRange([byte[]](& $u4 $data.Count))
        if ($Utf16) { $data.AddRange([byte[]](& $u2 $text.Length)); $data.AddRange([Text.Encoding]::Unicode.GetBytes($text)); $data.AddRange([byte[]]@(0, 0)) }
        else { $bytes = [Text.Encoding]::UTF8.GetBytes($text); $data.AddRange([byte[]]@($text.Length, $bytes.Length)); $data.AddRange($bytes); $data.Add(0) }
    }
    while ($data.Count % 4) { $data.Add(0) }
    $pool = [byte[]]((& $u2 1) + (& $u2 28) + (& $u4 (28 + $offsets.Count + $data.Count)) + (& $u4 $texts.Count) + (& $u4 0) + (& $u4 $(if ($Utf16) { 0 } else { 256 })) + (& $u4 (28 + $offsets.Count)) + (& $u4 0) + $offsets.ToArray() + $data.ToArray())
    $map = [byte[]]((& $u2 0x180) + (& $u2 8) + (& $u4 20) + (& $u4 0x0101021b) + (& $u4 0x0101021c) + (& $u4 0x0101020c))
    $none = [uint32]::MaxValue
    $attribute = { param($Name, $Kind, $Value) (& $u4 $none) + (& $u4 $Name) + (& $u4 $none) + (& $u2 8) + @([byte]0, [byte]$Kind) + (& $u4 $Value) }
    $element = { param($Name, [object[]]$List) $all = [byte[]]@($List | ForEach-Object { $_ }); (& $u2 0x102) + (& $u2 16) + (& $u4 (36 + $all.Length)) + (& $u4 1) + (& $u4 $none) + (& $u4 $none) + (& $u4 $Name) + (& $u2 20) + (& $u2 20) + (& $u2 ($all.Length / 20)) + (& $u2 0) + (& $u2 0) + (& $u2 0) + $all }
    $body = [byte[]]($pool + $map + (& $element 4 @((& $attribute 0 16 $VersionCode), (& $attribute 1 3 7), (& $attribute 3 3 6))) + (& $element 5 @(, (& $attribute 2 16 26))))
    return (New-TestZip $Path ([ordered]@{ 'AndroidManifest.xml' = [byte[]]((& $u2 3) + (& $u2 8) + (& $u4 (8 + $body.Length)) + $body); 'classes.dex' = [Security.Cryptography.RandomNumberGenerator]::GetBytes($Size) }))
}

function New-TestPkg {
    # A macOS package: xar archive with its compressed index, one Distribution and random data. Not signed.
    param([string]$Path, [string]$BundleId = 'com.contoso.mac', [string]$Version = '4.2.0', [string]$Build = '4200', [int]$Size = 60000, [switch]$Component, [switch]$Plain, [string]$Content = '')
    [void][IO.Directory]::CreateDirectory((Split-Path $Path -Parent))
    $pack = { param([byte[]]$Bytes) $out = [IO.MemoryStream]::new(); $zlib = [IO.Compression.ZLibStream]::new($out, [IO.Compression.CompressionLevel]::Optimal, $true); $zlib.Write($Bytes, 0, $Bytes.Length); $zlib.Dispose(); , $out.ToArray() }
    $xml = [Text.Encoding]::UTF8.GetBytes($(if ($Content) { $Content } elseif ($Component) { "<pkg-info identifier=`"$BundleId.pkg`" version=`"$Version`"><bundle path=`"./Contoso.app`" id=`"$BundleId`" CFBundleShortVersionString=`"$Version`" CFBundleVersion=`"$Build`"/></pkg-info>" } else { "<installer-gui-script minSpecVersion=`"1`"><pkg-ref id=`"$BundleId.pkg`" version=`"$Version`"><bundle-version><bundle id=`"$BundleId`" CFBundleShortVersionString=`"$Version`" CFBundleVersion=`"$Build`"/></bundle-version></pkg-ref></installer-gui-script>" }))
    $stored = if ($Plain) { $xml } else { & $pack $xml }
    $index = [Text.Encoding]::UTF8.GetBytes(('<?xml version="1.0" encoding="UTF-8"?><xar><toc><file id="1"><name>{0}</name><type>file</type><data><length>{1}</length><offset>0</offset><size>{2}</size><encoding style="application/{3}"/></data></file><file id="2"><name>Payload</name><type>file</type><data><length>{4}</length><offset>{1}</offset><size>{4}</size><encoding style="application/octet-stream"/></data></file></toc></xar>' -f $(if ($Component) { 'PackageInfo' } else { 'Distribution' }), $stored.Length, $xml.Length, $(if ($Plain) { 'octet-stream' } else { 'x-gzip' }), $Size))
    $packed = & $pack $index
    [IO.File]::WriteAllBytes($Path, [byte[]]([Text.Encoding]::ASCII.GetBytes('xar!') + (Get-TestBigEndian 28 2) + (Get-TestBigEndian 1 2) + (Get-TestBigEndian $packed.Length 8) + (Get-TestBigEndian $index.Length 8) + (Get-TestBigEndian 1 4) + $packed + $stored + [Security.Cryptography.RandomNumberGenerator]::GetBytes($Size)))
    return (Get-Item -LiteralPath $Path)
}

function New-TestDmg {
    # A macOS disk image: random data and the end block of the format.
    param([string]$Path, [int]$Size = 60000)
    [void][IO.Directory]::CreateDirectory((Split-Path $Path -Parent))
    [IO.File]::WriteAllBytes($Path, [byte[]]([Security.Cryptography.RandomNumberGenerator]::GetBytes($Size) + [Text.Encoding]::ASCII.GetBytes('koly') + [byte[]]::new(508)))
    return (Get-Item -LiteralPath $Path)
}

# What Intune returns for a macOS file, though none was sent.
$script:FakeMacManifest = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('<Arguments><AppType>PKG</AppType></Arguments>'))

function Publish-TestInstaller {
    # Puts an original file in the simulated Intune as the portal does: encrypted with a key that nobody keeps.
    param([string]$AppId, [string]$Path, [string]$Manifest = '', [string]$Version = '1', [switch]$Dependency)
    $plain = [IO.File]::ReadAllBytes($Path)
    $aes = [Security.Cryptography.Aes]::Create()
    $cipher = $aes.EncryptCbc($plain, $aes.IV, [Security.Cryptography.PaddingMode]::PKCS7)
    $content = [byte[]]([Security.Cryptography.HMACSHA256]::HashData([Security.Cryptography.RandomNumberGenerator]::GetBytes(32), [byte[]]($aes.IV + $cipher)) + $aes.IV + $cipher)
    $id = 'file-' + ($script:Cloud.Files.Count + 1)
    $script:Cloud["V$AppId"] = @($Version)
    $script:Cloud.Files[$id] = @{ id = $id; app = $AppId; version = $Version; name = (Split-Path $Path -Leaf); size = $plain.Length; sizeEncrypted = $content.Length; manifest = $(if ($Path -match '\.(pkg|dmg)$') { $script:FakeMacManifest } else { $Manifest }); isDependency = [bool]$Dependency; isCommitted = $true; uploadState = 'commitFileSuccess'; address = ($script:CloudSas -f $id, 0) }
    $script:Cloud.Blobs[$id] = $content
}

function Get-IbrFakeStoredItem {
    param([string]$CollectionPath, [string]$Api = 'beta')
    $key = '{0} {1}' -f $Api, $CollectionPath
    if (-not $script:IbrFakeStore.Collections.ContainsKey($key)) { return @() }
    return @($script:IbrFakeStore.Collections[$key].Values)
}

function Get-IbrFakeChild {
    param([string]$CollectionPath, [string]$Id, [string]$Suffix, [string]$Api = 'beta')
    $list = Get-IbrFakeChildList -ItemKey ('{0} {1}/{2}' -f $Api, $CollectionPath, $Id) -Suffix $Suffix
    if ($null -eq $list) { return @() }
    return @($list)
}

#endregion

function Enable-TestContentUpload {
    # Simulated Intune content service on the current fake tenant: content versions, files, Azure blocks,
    # commit checked with the key it receives. State in $script:Cloud.
    $script:CloudSas = 'https://contosostorage.blob.core.windows.net/content/{0}?sv=1&sig=FakeSasSignature-NotReal{1}'  # secret-scan:allow
    $script:Cloud = @{ Files = [ordered]@{}; Blobs = @{}; Blocks = @{}; Calls = [Collections.Generic.List[string]]::new(); Puts = [Collections.Generic.List[string]]::new(); Bodies = [Collections.Generic.List[object]]::new(); Fail = ''; Answers = [Collections.Generic.Queue[int]]::new(); CommitFails = $false; Renewed = 0 }
    $script:Fake = Get-IbrGraphTransport
    Set-IbrGraphSessionMode -Mode ReadWrite -Confirm:$false
    Set-IbrGraphTransport -Transport {
        param($Method, $Uri, $Body)
        $cloud = $script:Cloud; $sas = $script:CloudSas
        $path = ([Uri]$Uri).AbsolutePath
        $call = "$Method $path"
        $cloud.Calls.Add($call)
        if ($cloud.Fail -and $call -match $cloud.Fail) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'Injected fake error') }
        $match = [regex]::Match($path, '^/beta/deviceAppManagement/mobileApps/(?<app>[^/]+)/microsoft\.graph\.(?<type>win32LobApp|windowsMobileMSI|windowsUniversalAppX|macOSPkgApp|macOSLobApp|macOSDmgApp|iosLobApp|androidLobApp)/contentVersions(/(?<version>[^/]+)/files(/(?<file>[^/]+)(/(?<action>commit|renewUpload))?)?)?$')
        $value = if ($Body) { ConvertFrom-Json $Body -AsHashtable -Depth 50 } else { $null }
        $withContent = @('#microsoft.graph.win32LobApp', '#microsoft.graph.windowsMobileMSI', '#microsoft.graph.windowsUniversalAppX', '#microsoft.graph.macOSPkgApp', '#microsoft.graph.macOSLobApp', '#microsoft.graph.macOSDmgApp', '#microsoft.graph.iosLobApp', '#microsoft.graph.androidLobApp')
        if ($match.Success) {
            # The address holds the type of the app.
            $owner = Find-IbrFakeItem -Api beta -Path "/deviceAppManagement/mobileApps/$($match.Groups['app'].Value)"
            if ($null -ne $owner -and $owner.Item['@odata.type'] -ne ('#microsoft.graph.' + $match.Groups['type'].Value)) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'Wrong type of app') }
        }
        if (-not $match.Success) {
            $app = [regex]::Match($path, '^/beta/deviceAppManagement/mobileApps/(?<app>[^/]+)(/(?<suffix>.+))?$')
            $found = if ($app.Success) { Find-IbrFakeItem -Api beta -Path "/deviceAppManagement/mobileApps/$($app.Groups['app'].Value)" } else { $null }
            $stored = if ($null -ne $found) { $found.Item } else { @{} }
            if ($Method -eq 'POST' -and $app.Groups['suffix'].Value -eq 'assign' -and $stored['@odata.type'] -in $withContent -and $stored['publishingState'] -ne 'published') { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'The app is not published') }
            if ($Method -eq 'PATCH' -and $app.Success -and $stored['@odata.type'] -in $withContent) {
                $cloud.Bodies.Add($value)
                if (@($cloud.Files.Values | Where-Object { $_.app -eq $app.Groups['app'].Value -and $_.version -eq $value['committedContentVersion'] -and $_.isCommitted }).Count -ne 1) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'No committed content') }
                $stored['publishingState'] = 'published'
            }
            if ($Method -eq 'POST' -and $path -eq '/beta/deviceAppManagement/mobileApps' -and $value['@odata.type'] -in $withContent) {
                $cloud.Bodies.Add($value)
                # Intune gives back the rules it receives in both forms.
                $value = Copy-IbrFakeValue $value
                if ($value['@odata.type'] -ne '#microsoft.graph.win32LobApp') { $value['publishingState'] = 'notPublished'; return (& $script:Fake $Method $Uri (ConvertTo-Json $value -Depth 50)) }
                $value['detectionRules'] = @($value['rules'] | ForEach-Object { [ordered]@{ '@odata.type' = '#microsoft.graph.win32LobAppFileSystemDetection'; path = $_['path']; fileOrFolderName = $_['fileOrFolderName']; detectionType = $_['operationType'] } }); $value['requirementRules'] = @(); $value['publishingState'] = 'notPublished'
                return (& $script:Fake $Method $Uri (ConvertTo-Json $value -Depth 50))
            }
            return (& $script:Fake $Method $Uri $Body)
        }
        $json = { param($Object) ConvertTo-Json $Object -Depth 20 -Compress }
        $app = $match.Groups['app'].Value; $version = $match.Groups['version'].Value; $id = $match.Groups['file'].Value
        $view = { param($File, [switch]$Full) [ordered]@{ id = $File.id; name = $File.name; size = $File.size; sizeEncrypted = $File.sizeEncrypted; manifest = $File['manifest']; isDependency = [bool]$File['isDependency']; isCommitted = $File.isCommitted; uploadState = $File.uploadState; azureStorageUri = $(if ($Full) { $File.address }) } }
        if (-not $version) {
            # As the real service: no second content version before a first one is committed.
            if ($Method -eq 'POST' -and @($cloud["V$app"] | Where-Object { $_ }).Count -gt 0 -and @($cloud.Files.Values | Where-Object { $_.app -eq $app -and $_.isCommitted }).Count -eq 0) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'The mobile app content cannot be updated before the first content version is committed.') }
            if ($Method -eq 'POST') { $cloud['Version'] = 1 + [int]$cloud['Version']; $cloud["V$app"] = @($cloud["V$app"]) + @([string]$cloud['Version']); return (& $json @{ id = [string]$cloud['Version'] }) }
            return (& $json @{ value = @(@($cloud["V$app"]) | Where-Object { $_ } | ForEach-Object { @{ id = $_ } }) })
        }
        if (-not $id) {
            if ($Method -eq 'GET') { return (& $json @{ value = @($cloud.Files.Values | Where-Object { $_.app -eq $app -and $_.version -eq $version } | ForEach-Object { & $view $_ }) }) }
            # As the real service (test tenant, 2026-12-27): useDeviceContext, even false, only for a dual-mode MSI.
            $stored = $script:IbrFakeStore.Collections['beta /deviceAppManagement/mobileApps'][$app]
            if ($value['manifest'] -and $stored['@odata.type'] -eq '#microsoft.graph.windowsMobileMSI' -and $null -ne $stored['useDeviceContext'] -and [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([string]$value['manifest'])) -notmatch 'MsiExecutionContext="Any"') { throw (New-IbrFakeHttpException -StatusCode 400 -Message "'UseDeviceContext' has been set on application, but MSI is not a dual-mode application.") }
            $id = 'file-' + ($cloud.Files.Count + 1)
            # macOS files: Intune writes the manifest itself and refuses the one it is given (seen on a real tenant).
            $own = [string]$stored['@odata.type'] -like '#microsoft.graph.macOS*'
            if ($own -and $value['manifest']) { throw (New-IbrFakeHttpException -StatusCode 400 -Message 'Invalid manifest: must not be set in content file for the current app type.') }
            $cloud.Files[$id] = @{ id = $id; app = $app; version = $version; name = $value['name']; size = $value['size']; sizeEncrypted = $value['sizeEncrypted']; manifest = $(if ($own) { $script:FakeMacManifest } else { $value['manifest'] }); isCommitted = $false; uploadState = 'azureStorageUriRequestPending'; address = '' }
            return (& $json (& $view $cloud.Files[$id]))
        }
        $file = $cloud.Files[$id]
        if ($Method -eq 'POST' -and $match.Groups['action'].Value -eq 'renewUpload') { $cloud.Renewed++; $file.uploadState = 'azureStorageUriRenewalPending'; return '' }
        if ($Method -eq 'POST') {
            $info = $value['fileEncryptionInfo']; $blob = $cloud.Blobs[$id]
            $get = { param($Name) , [Convert]::FromBase64String([string]$info[$Name]) }
            $good = $null -ne $blob -and -not $cloud.CommitFails -and $blob.Length -eq $file.sizeEncrypted -and [string]$info['profileIdentifier'] -eq 'ProfileVersion1'
            if ($good) {
                $aes = [Security.Cryptography.Aes]::Create(); $aes.Key = (& $get 'encryptionKey')
                $plain = $aes.DecryptCbc([byte[]]$blob[48..($blob.Length - 1)], (& $get 'initializationVector'), [Security.Cryptography.PaddingMode]::PKCS7)
                $mac = [Security.Cryptography.HMACSHA256]::HashData((& $get 'macKey'), [byte[]]$blob[32..($blob.Length - 1)])
                $good = [Convert]::ToBase64String($mac) -eq $info['mac'] -and [Convert]::ToHexString([byte[]]$blob[0..31]) -eq [Convert]::ToHexString($mac) -and [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData($plain)) -eq $info['fileDigest'] -and $plain.Length -eq $file.size
            }
            $file['next'] = if ($good) { 'commitFileSuccess' } else { 'commitFileFailed' }; $file.uploadState = 'commitFilePending'
            return ''
        }
        $answer = & $json (& $view $file -Full)
        # Each state is ready one read later.
        if ($file.uploadState -eq 'azureStorageUriRequestPending') { $file.uploadState = 'azureStorageUriRequestSuccess'; $file.address = $sas -f $id, 0 }
        elseif ($file.uploadState -eq 'azureStorageUriRenewalPending') { $file.uploadState = 'azureStorageUriRenewalSuccess'; $file.address = $sas -f $id, $cloud.Renewed }
        elseif ($file.uploadState -eq 'commitFilePending') { $file.uploadState = $file['next']; $file.isCommitted = $file['next'] -eq 'commitFileSuccess' }
        return $answer
    }
    Set-IbrContentTransport -Transport { param($Uri, $Count) , [byte[]]$script:Cloud.Blobs[([Uri]$Uri).Segments[-1]][0..($Count - 1)] } -UploadTransport {
        param($Uri, $Bytes)
        $cloud = $script:Cloud
        $cloud.Puts.Add($Uri)
        if ($cloud.Answers.Count -gt 0) { $status = $cloud.Answers.Dequeue(); if ($status -eq -1) { throw [Net.Http.HttpRequestException]::new("cut $Uri") }; if ($status -ne 201) { return $status } }
        $id = ([Uri]$Uri).Segments[-1]
        $block = [regex]::Match($Uri, 'comp=block&blockid=([^&]+)$')
        if ($block.Success) { $cloud.Blocks["$id/" + [Uri]::UnescapeDataString($block.Groups[1].Value)] = $Bytes }
        else { $cloud.Blobs[$id] = [byte[]]@([regex]::Matches([Text.Encoding]::UTF8.GetString($Bytes), '<Latest>([^<]+)</Latest>') | ForEach-Object { $cloud.Blocks["$id/" + $_.Groups[1].Value] }) }
        return 201
    } -Confirm:$false
}

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCxYTBMIenzxqHN
# 6ELUU4FfzL/Kjii5SFBWPNXpu8o8+KCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIIuwh18t9skRcSOvbkE7s832QTtixPKreSWagiohiBTfMA0GCSqG
# SIb3DQEBAQUABIIBgA8cB4qqtE2W9dqzVMUTYucQn+D2zYgbL9gm5xKQDmLz0/TL
# RbTRFVMDG6OJdmFD3yCiBEbXeHvWioSlSrUPavsVs+0uj7YzsaVxpVfc4rRXw1Dd
# gKysEmHkI3PdS1VL9VF1xc1BDK5bo7IY7Rc5DDbfbMIn1X3UjNpZKl2qmdQHlW0M
# i11oCFVSfOFh4h6IQxDKdpjdMqoB+NCx2PSWr9y8VefREO0c5HekMC98VrmfSAB+
# HmtW57BexDfdvcPTt/7TC5Ka0U9cD+MrHzMWzKxRsDtcDqDylKCy0vIUI8s5vKt8
# LQz278yBz3OP9hkt8v0T+SmUAGf01jM4drf/J7A7+Prt38PGej16BWWxit9sHgDJ
# WTWOndjyW9mQW1WZA5QWCByTc4FpizEQ/SfkhBjerEs1ozui9O0USs6peZYhxoi5
# wG05Pt6K7EozIO8ENSKg6xqrPvVMovZVorVYoAUhGye6q0lHYmpw+Cw/UW2+Fqia
# sZn3r3gmQaVoTHC4I6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTU1
# MjlaMC8GCSqGSIb3DQEJBDEiBCCh+iHzLqSnKhneAUJIul85OkvMgqGWLFU3mvLh
# YrUiXTANBgkqhkiG9w0BAQEFAASCAgA1KzkGcJ1M5hZBRFmO+Uq+1GEpU8sYjn52
# kp5LbG/xA+xJ9cy5usZxYecVAgjFnMWjvUh4KqXuTnmuwc6lBxWSqQTQzkwFcFqV
# Gsz++caDXsMLL2a+VLhk4brWm5KPGpn6eyDn3yeqao2oQYweFM4VKmpGD1tgFYNb
# weocpXjX5mZKCUxicYFf35DOKNFhz4RapUnx4BcML0CVuy86gfX2NzO/JWSXMqkI
# gwOcbnLHYKaNaY7u+OlPKR7VaimhzxzHqe/4k/BCKCQP4Z6oUwSDaLQ90n8g+Mr/
# /txhAbEaakalDF3qJyEn1Wfl5V19Qtuheq4JUkj6Q/CsHQdpWzAkPISKfj2ypzQT
# SKmqJKwpxdBBhRFccQSD1wxpZFBWI0DxNecp7rtE5uiuRJydGVm/4YNVavc/9B1w
# ElTUlWtlB2Z4jraFlYmuKRby75wvZeAmU5yTiv+yrjAQamixnLBilZBES2aRyd+D
# tmP8Vk7DuAynG9FCBOUnynvGIfP/KPKwEM+lG8R9yKJiGyZEnfXAywq8s/0xFzY+
# 7cU85dUlNpD4yNElIPOb9Cm+Zz9bGVXC1AiufhHqi136yFWaULBody6gBY3dwdra
# 30PExER/pLvntpMnsI2/d7WoQgORrcyC1saWZrqxyDZIZjztbZkfq44a5n3XCvJ3
# Gh5wwN1YKw==
# SIG # End signature block
