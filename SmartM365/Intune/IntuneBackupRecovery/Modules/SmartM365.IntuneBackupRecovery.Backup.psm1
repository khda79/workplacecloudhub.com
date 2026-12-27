#Requires -Version 7.5
<#
.SYNOPSIS
    Backup service of Smart Intune Backup & Recovery: reads the selected Intune types,
    writes one JSON envelope per object, assignments and content side files, resolves
    referenced names, then writes a versioned manifest with SHA256 hashes.

.DESCRIPTION
    The backup is written in a '<stamp>.partial' folder and renamed only when the manifest
    is written, so an interrupted backup can never be taken for a finished one.

    A type that fails (permission, endpoint unavailable) does not stop the backup: it is
    recorded and the backup status becomes Incomplete. With a registry of the objects created by
    restores (-Registry), an object the list does not show yet is read by its id, checked and
    exported (provenance Journal in the manifest); any failure makes the backup Incomplete.
    Objects of a shared endpoint that no
    catalog type claims are exported under _Unclassified instead of being dropped.

    With a package library (-PackageStore), the original files of the apps (.intunewin, MSI, MSIX, PKG, DMG, IPA, APK) are kept in this
    library, next to the backups, and packages.json says for each app whether its package is saved.
    Without it, the backup is written exactly as before.

.VERSION
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Graph.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Protection.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Packages.psm1') -Scope Local

$script:IbrManifestName = 'manifest.json'
$script:IbrReferencesName = 'references.json'
$script:IbrIntegrityNote = 'The manifest is not signed: this check finds damaged, missing or added files, not a deliberate change of a file and of the manifest together. Restore only backups you trust.'
$script:IbrSecretsName = 'secrets.json'
$script:IbrPackagesName = 'packages.json'
$script:IbrPackageTypeKey = 'AppWithContent'
$script:IbrArchiveExtension = '.ibrenc'
$script:IbrUnclassifiedFolder = '_Unclassified'
$script:IbrGroupFilterChunk = 15

#region Writing

function New-IbrTypeResult {
    param([psobject]$Type)
    return [pscustomobject][ordered]@{
        key                      = [string]$Type.key
        displayName              = [string]$Type.displayName
        domain                   = [string]$Type.domain
        api                      = [string]$Type.api
        endpoints                = @($Type.endpoints | ForEach-Object { [string]$_.path })
        status                   = 'Exported'
        count                    = 0
        excluded                 = 0
        failed                   = 0
        # Objects of the registry (created by a restore) read by their id because the list did not show them yet.
        reconciled               = 0
        warnings                 = 0
        itemsWithSecretsNotExported = 0
        # Objects saved with a known limitation (content Graph does not return): never complete.
        limitedItems             = 0
        limitations              = [Collections.Generic.List[string]]::new()
        supportTargetAtBackup    = [string]$Type.supportTarget
        supportValidatedAtBackup = [string]$Type.supportValidated
        errors                   = [Collections.Generic.List[string]]::new()
        excludedItems            = [Collections.Generic.List[object]]::new()
        failedItems              = [Collections.Generic.List[object]]::new()
    }
}

function Get-IbrUniqueItemBaseName {
    param([string]$Folder, [string]$DisplayName, [string]$Id, [int]$MaxLength, [Collections.Generic.HashSet[string]]$Used)
    $base = '{0}__{1}' -f (Get-IbrSafeFileName -Name $DisplayName -MaxLength $MaxLength), (Get-IbrSafeFileName -Name $Id -MaxLength 120)
    $candidate = $base
    $suffix = 2
    while (-not $Used.Add((Join-Path $Folder $candidate))) { $candidate = '{0}_{1}' -f $base, $suffix; $suffix++ }
    return $candidate
}

function Save-IbrExportItem {
    <#
    .SYNOPSIS
        Writes the envelope, the assignments and the content side files of one exported item.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Item,
        [Parameter(Mandatory = $true)][string]$Folder,
        [Parameter(Mandatory = $true)][string]$BaseName,
        [string]$EndpointPath = '',
        [bool]$WriteContentFiles = $true
    )

    [IO.Directory]::CreateDirectory($Folder) | Out-Null
    $sideFiles = [Collections.Generic.List[object]]::new()
    if ($WriteContentFiles) {
        foreach ($side in $Item.SideFiles) {
            $fileName = '{0}.{1}' -f $BaseName, $side.Extension
            [IO.File]::WriteAllBytes((Join-Path $Folder $fileName), [byte[]]$side.Bytes)
            $sideFiles.Add([pscustomobject][ordered]@{ file = $fileName; sourcePath = [string]$side.SourcePath })
        }
    }
    $assignmentsFile = ''
    if ($null -ne $Item.Assignments) {
        $assignmentsFile = $BaseName + '.assignments.json'
        Save-IbrJsonFile -Path (Join-Path $Folder $assignmentsFile) -InputObject ([pscustomobject][ordered]@{ typeKey = $Item.TypeKey; sourceId = $Item.SourceId; assignments = @($Item.Assignments) }) -Confirm:$false
    }

    $envelope = [pscustomobject][ordered]@{
        ibr    = [pscustomobject][ordered]@{
            typeKey              = $Item.TypeKey
            sourceId             = $Item.SourceId
            displayName          = $Item.DisplayName
            odataType            = $Item.ODataType
            endpoint             = $EndpointPath
            flags                = @($Item.Meta.flags)
            warnings             = @($Item.Meta.warnings)
            limitations          = @($Item.Meta.limitations)
            secretsNotExported   = @($Item.Meta.secretsNotExported)
            secretsIncluded      = @($Item.Meta.secretsIncluded)
            references           = @($Item.Meta.references)
            navigationReferences = @($Item.Meta.navigationReferences)
            assignmentsFile      = $assignmentsFile
            sideFiles            = @($sideFiles)
        }
        object = $Item.Body
    }
    Save-IbrJsonFile -Path (Join-Path $Folder ($BaseName + '.json')) -InputObject $envelope -Confirm:$false
}

#endregion

#region References

function Resolve-IbrGroupName {
    <#
    .SYNOPSIS
        Resolves group IDs to their names and matching properties (v1.0, Group.Read.All).
        Returns a hashtable id -> entry; IDs that no longer exist are marked unresolved.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Id)

    $result = [ordered]@{}
    $ids = @($Id | Where-Object { $_ } | Select-Object -Unique)
    for ($offset = 0; $offset -lt $ids.Count; $offset += $script:IbrGroupFilterChunk) {
        $chunk = @($ids[$offset..([Math]::Min($ids.Count, $offset + $script:IbrGroupFilterChunk) - 1)])
        $filter = 'id in ({0})' -f (($chunk | ForEach-Object { "'" + $_ + "'" }) -join ',')
        $uri = '/groups?$filter={0}&$select=id,displayName,mailNickname,securityEnabled,mailEnabled,groupTypes,membershipRule' -f [Uri]::EscapeDataString($filter)
        foreach ($group in @(Get-IbrGraphCollection -Uri $uri -Api 'v1.0' -Step 'Group names')) {
            $result[[string]$group.id] = [pscustomobject][ordered]@{
                resolved        = $true
                displayName     = [string]$group.displayName
                mailNickname    = [string](Get-IbrPropertyText $group 'mailNickname')
                securityEnabled = (Get-IbrPropertyText $group 'securityEnabled') -eq 'True'
                mailEnabled     = (Get-IbrPropertyText $group 'mailEnabled') -eq 'True'
                groupTypes      = @(Get-IbrPathValue -InputObject $group -Path 'groupTypes[]' | ForEach-Object Value)
                membershipRule  = [string](Get-IbrPropertyText $group 'membershipRule')
            }
        }
    }
    foreach ($groupId in $ids) {
        if (-not $result.Contains($groupId)) { $result[$groupId] = [pscustomobject][ordered]@{ resolved = $false; displayName = ''; reason = 'Group not found (deleted or not visible).' } }
    }
    return $result
}

#endregion

#region Backup

function Get-IbrBackupStepName {
    <#
    .SYNOPSIS
        Names of the steps of a backup, in their order: one per list read in Intune, then the common ones.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Group, [switch]$Packages, [switch]$Encrypted)
    $names = @($Group | ForEach-Object { @($_.Selected | ForEach-Object { [string]$_.displayName }) -join ', ' })
    for ($index = 0; $index -lt $names.Count; $index++) {
        # A type read in several lists (app protection, one per platform): the list is named too.
        if (@($names | Where-Object { $_ -ceq $names[$index] }).Count -gt 1) { '{0}: {1}' -f $names[$index], ([string]$Group[$index].Path).Split('/')[-1] } else { $names[$index] }
    }
    'Objects read by their id'
    if ($Packages) { 'App packages' }
    'Names of the groups and linked objects'
    if ($Encrypted) { 'Writing and encrypting the backup' } else { 'Writing the backup' }
}

function Invoke-IbrBackup {
    <#
    .SYNOPSIS
        Backs up the selected catalog types of the connected tenant. Returns the backup path,
        its status (Complete, CompletedWithWarnings, Incomplete) and the manifest.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][object[]]$Types,
        [Parameter(Mandatory = $true)][string]$BackupRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [string]$TenantDisplayName = '',
        [string]$Identity = '',
        [ValidateRange(8, 200)][int]$MaxFileNameLength = 60,
        [bool]$WriteContentFiles = $true,
        [datetime]$Timestamp = [datetime]::UtcNow,
        # Encrypts the backup into one <stamp>.ibrenc archive (New-IbrPasswordProtection or New-IbrCertificateProtection).
        [psobject]$Protection,
        # Reads the secret values that Graph gives back (encrypted OMA-URI values). Needs -Protection.
        [switch]$IncludeSecrets,
        # Registry of the objects known to exist (Get-IbrRegistryExpectedObject, campaign registry):
        # Objects (typeKey, id, displayName, origin, reference) and Problems. Each object of a selected
        # type that the list does not show is read by its id, checked and exported (provenance
        # Journal); any failure, and any registry problem, makes the backup Incomplete.
        [AllowNull()][psobject]$Registry = $null,
        # Intune service release of the tenant (New-IbrIntuneServiceRelease). Without it: read from
        # Graph when a documented API exists (none today), else Unknown.
        [AllowNull()][psobject]$IntuneServiceRelease = $null,
        # Library of the app packages (folder outside the backups); '' = packages are not saved. Needs
        # -Protection: a .intunewin file holds its own key.
        [AllowEmptyString()][string]$PackageStore = '',
        # Folder with the .intunewin files to add to the library; '' = only the library is used.
        [AllowEmptyString()][string]$PackageSource = '',
        # Called when a step starts and during it: names of all the steps, number of the current one
        # (from 0), detail, objects saved so far.
        [AllowNull()][scriptblock]$Progress = $null
    )

    if ($PackageStore -and $null -eq $Protection) { throw 'Saving the app packages needs an encrypted backup: give a password or an encryption certificate.' }
    if ($IncludeSecrets -and $null -eq $Protection) { throw 'Include secrets needs an encrypted backup: give a password or an encryption certificate.' }
    if ($null -eq $IntuneServiceRelease) { $IntuneServiceRelease = Get-IbrIntuneServiceReleaseFromGraph }
    if ($null -eq $IntuneServiceRelease) { $IntuneServiceRelease = New-IbrIntuneServiceRelease -Release '' }
    $releaseProblems = @(Test-IbrIntuneServiceRelease -InputObject $IntuneServiceRelease)
    if ($releaseProblems.Count -gt 0) { throw ('Intune service release: ' + ($releaseProblems -join ' ')) }

    $tool = Get-IbrToolInfo
    $stamp = $Timestamp.ToUniversalTime().ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture)
    $tenantFolder = Join-Path $BackupRoot (Get-IbrSafeFileName -Name $TenantId -MaxLength 120)
    $finalName = $stamp
    $suffix = 2
    # A folder or an archive, finished or not: two backups of the same second never share a name.
    while (@('', '.partial', $script:IbrArchiveExtension, ($script:IbrArchiveExtension + '.partial')).Where({ Test-Path -LiteralPath (Join-Path $tenantFolder ($finalName + $_)) }).Count -gt 0) { $finalName = '{0}-{1}' -f $stamp, $suffix; $suffix++ }
    # Marks the backup as running, and as interrupted when the program is killed.
    $markFolder = Join-Path $tenantFolder ($finalName + '.partial')
    # The files of an encrypted backup are in clear text until they are in the archive: never in the backup
    # folder, which Windows or another program can synchronize or copy.
    $workFolder = if ($null -ne $Protection) { New-IbrPlainWorkPath } else { $markFolder }
    $finalFolder = Join-Path $tenantFolder $finalName
    foreach ($path in @($markFolder, $workFolder)) { [void][IO.Directory]::CreateDirectory($path) }
    Write-IbrLog ("Backup started. Tenant={0}; Types={1}; Folder={2}" -f $TenantId, $Types.Count, $finalFolder)

    try {
        $results = [ordered]@{}
        foreach ($type in $Types) { $results[[string]$type.key] = New-IbrTypeResult -Type $type }
        $usedNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $names = @{}
        $allReferences = [Collections.Generic.List[object]]::new()
        $unclassified = [Collections.Generic.List[object]]::new()
        $globalWarnings = [Collections.Generic.List[string]]::new()
        $secretRecords = [Collections.Generic.List[object]]::new()
        $exportContext = @{ IncludeSecrets = [bool]$IncludeSecrets }
        $packageApps = [Collections.Generic.List[object]]::new()
        # Collection items and registry objects go through the same export (full read, children, assignments).
        $exportOne = {
            param($Type, $SourceItem, $Result, [string]$EndpointPath)
            $item = Export-IbrItem -Type $Type -ListItem $SourceItem -EndpointPath $EndpointPath -Context $exportContext
            $folder = Join-Path $workFolder $Type.key
            $baseName = Get-IbrUniqueItemBaseName -Folder $folder -DisplayName $item.DisplayName -Id $item.SourceId -MaxLength $MaxFileNameLength -Used $usedNames
            Save-IbrExportItem -Item $item -Folder $folder -BaseName $baseName -EndpointPath $EndpointPath -WriteContentFiles $WriteContentFiles
            $Result.count++
            if ($item.Meta.warnings.Count -gt 0) { $Result.warnings += $item.Meta.warnings.Count }
            if ($item.Meta.secretsNotExported.Count -gt 0) { $Result.itemsWithSecretsNotExported++ }
            if ($item.Meta.limitations.Count -gt 0) {
                $Result.limitedItems++
                foreach ($limitation in $item.Meta.limitations) { if (-not $Result.limitations.Contains($limitation)) { $Result.limitations.Add($limitation) } }
            }
            if ($item.Secrets.Count -gt 0) { $secretRecords.Add([pscustomobject][ordered]@{ typeKey = [string]$Type.key; sourceId = $item.SourceId; secrets = @($item.Secrets) }) }
            $names['{0}|{1}' -f $Type.referenceKind, $item.SourceId] = $item.DisplayName
            foreach ($reference in $item.Meta.references) { $allReferences.Add($reference) }
            if ($PackageStore -and [string]$Type.key -eq $script:IbrPackageTypeKey) { $packageApps.Add($item.Body) }
        }

        # Registry objects by type; an id the registry gives with two types or two names is contradictory.
        $selectedKeys = @($Types | ForEach-Object { [string]$_.key })
        $expectedByType = @{}
        $expectedEndpoint = @{}
        $reconItems = [Collections.Generic.List[object]]::new()
        $reconProblems = [Collections.Generic.List[string]]::new()
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        if ($null -ne $Registry) {
            foreach ($problem in @($Registry.Problems | Where-Object { $_ })) { $reconProblems.Add('Registry: ' + [string]$problem) }
            foreach ($sameId in @(@($Registry.Objects | Where-Object { $null -ne $_ -and [string]$_.id -and [string]$_.typeKey }) | Group-Object { ([string]$_.id).ToLowerInvariant() })) {
                $first = $sameId.Group[0]
                $kinds = @($sameId.Group | ForEach-Object { [string]$_.typeKey } | Select-Object -Unique)
                $labels = @($sameId.Group | ForEach-Object { [string]$_.displayName } | Where-Object { $_ } | Select-Object -Unique)
                $entry = [pscustomobject][ordered]@{
                    typeKey = ($kinds -join ', '); id = [string]$first.id; displayName = ($labels -join ' | ')
                    origin = ((@($sameId.Group | ForEach-Object { [string]$_.origin } | Select-Object -Unique)) -join ', '); reference = ((@($sameId.Group | ForEach-Object { [string]$_.reference } | Where-Object { $_ } | Select-Object -Unique)) -join ', ')
                    status = ''; provenance = ''; message = ''
                }
                if ($kinds.Count -gt 1 -or $labels.Count -gt 1) {
                    $entry.status = 'Contradictory'; $entry.message = 'The registry gives this id with several types or names.'
                    $reconItems.Add($entry); $reconProblems.Add(('{0} {1}: {2}' -f $entry.typeKey, $entry.id, $entry.message))
                    continue
                }
                if ($kinds[0] -notin $selectedKeys) { continue }
                if (-not $expectedByType.ContainsKey($kinds[0])) { $expectedByType[$kinds[0]] = [Collections.Generic.List[object]]::new() }
                $expectedByType[$kinds[0]].Add($entry)
                $expectedEndpoint[[string]$entry.id] = [string]($sameId.Group | ForEach-Object { Get-IbrPropertyText $_ 'endpoint' } | Where-Object { $_ } | Select-Object -First 1)
            }
        }

        $allGroups = @(Get-IbrEndpointGroup -Catalog $Catalog -SelectedTypes $Types)
        $savePackages = $PackageStore -and $script:IbrPackageTypeKey -in $selectedKeys
        $steps = @(Get-IbrBackupStepName -Group $allGroups -Packages:$savePackages -Encrypted:($null -ne $Protection))
        $stepState = @{ Index = -1 }
        $report = {
            param([string]$Detail = '', [switch]$Next)
            if ($Next) { $stepState.Index++ }
            if ($null -eq $Progress) { return }
            $saved = 0
            foreach ($typeResult in $results.Values) { $saved += [int]$typeResult.count }
            & $Progress $steps $stepState.Index $Detail $saved
        }
        $listedGroups = [Collections.Generic.List[object]]::new()
        foreach ($group in $allGroups) {
            & $report -Next
            Write-IbrLog ("Reading {0} ({1})" -f $group.Path, (($group.Selected | ForEach-Object key) -join ', '))
            try {
                $listItems = @(Get-IbrEndpointItem -Group $group -Step ('List ' + $group.Path))
            }
            catch {
                $message = $_.Exception.Message
                Write-IbrLog $message -Level ERROR
                foreach ($type in $group.Selected) {
                    $result = $results[[string]$type.key]
                    $result.status = 'Failed'
                    $result.errors.Add($message)
                }
                continue
            }
            $listedGroups.Add($group)

            $itemNumber = 0
            foreach ($listItem in $listItems) {
                $itemNumber++
                & $report ('object {0} of {1}' -f $itemNumber, $listItems.Count)
                $claims = @($group.Types | Where-Object { Test-IbrPartitionMatch -Type $_ -Item $listItem })
                $itemId = Get-IbrPropertyText -InputObject $listItem -Path 'id'
                if ($claims.Count -ne 1) {
                    foreach ($selectedType in @($group.Selected)) { [void]$seen.Add(('{0}|{1}' -f $selectedType.key, $itemId)) }
                    $reason = if ($claims.Count -eq 0) { 'No catalog type claims this object.' } else { 'Several catalog types claim this object: ' + (($claims | ForEach-Object key) -join ', ') }
                    $folder = Join-Path (Join-Path $workFolder $script:IbrUnclassifiedFolder) (Get-IbrSafeFileName -Name ($group.Path.Split('/')[-1]) -MaxLength 80)
                    [IO.Directory]::CreateDirectory($folder) | Out-Null
                    $baseName = Get-IbrUniqueItemBaseName -Folder $folder -DisplayName (Get-IbrObjectDisplayName $listItem) -Id $itemId -MaxLength $MaxFileNameLength -Used $usedNames
                    Save-IbrJsonFile -Path (Join-Path $folder ($baseName + '.json')) -InputObject ([pscustomobject][ordered]@{ ibr = [pscustomobject][ordered]@{ typeKey = ''; sourceId = $itemId; endpoint = $group.Path; reason = $reason }; object = $listItem }) -Confirm:$false
                    $unclassified.Add([pscustomobject][ordered]@{ endpoint = $group.Path; id = $itemId; odataType = (Get-IbrPropertyText $listItem '@odata.type'); reason = $reason })
                    Write-IbrLog ("Unclassified object {0} from {1}: {2}" -f $itemId, $group.Path, $reason) -Level WARN
                    continue
                }

                $type = $claims[0]
                if ($type.key -notin @($group.Selected | ForEach-Object key)) { continue }
                [void]$seen.Add(('{0}|{1}' -f $type.key, $itemId))
                $result = $results[[string]$type.key]
                $exclusion = Get-IbrExclusionReason -Type $type -Item $listItem
                if ($exclusion) {
                    $result.excluded++
                    $result.excludedItems.Add([pscustomobject][ordered]@{ id = $itemId; displayName = (Get-IbrObjectDisplayName $listItem); reason = $exclusion })
                    continue
                }

                try { & $exportOne $type $listItem $result $group.Path }
                catch {
                    $message = $_.Exception.Message
                    Write-IbrLog ("[{0}] Object {1} failed: {2}" -f $type.key, $itemId, $message) -Level ERROR
                    $result.failed++
                    $result.failedItems.Add([pscustomobject][ordered]@{ id = $itemId; displayName = (Get-IbrObjectDisplayName $listItem); error = $message })
                }
            }
        }

        & $report -Next
        # Registry objects no list of their type showed: read by id, identity checked, exported like a list
        # item. Done once every collection of the type was read (app protection has one per platform).
        foreach ($type in @($Types)) {
            if (-not $expectedByType.ContainsKey([string]$type.key)) { continue }
            $groups = @($listedGroups | Where-Object { @($_.Selected | ForEach-Object key) -contains [string]$type.key })
            if ($groups.Count -eq 0) { continue }
            $result = $results[[string]$type.key]
            foreach ($expected in $expectedByType[[string]$type.key]) {
                $reconItems.Add($expected)
                if ($seen.Contains(('{0}|{1}' -f $type.key, $expected.id))) { $expected.status = 'InCollection'; $expected.provenance = 'Collection'; continue }
                $problem = ''
                $object = $null
                $readError = ''
                $paths = @(Get-IbrTypeReadEndpoint -Type $type -Known ([string]$expectedEndpoint[[string]$expected.id]))
                foreach ($group in @($allGroups | Where-Object { $_.Path -in $paths -and @($_.Selected | ForEach-Object key) -contains [string]$type.key })) {
                    try { $object = Invoke-IbrGraphRequest -Method GET -Uri (Get-IbrItemUri -EndpointPath $group.Path -Id $expected.id) -Api $group.Api -Step ('Registry check ' + $type.key); $readError = ''; break }
                    catch { if (-not (Test-IbrGraphObjectNotFound -ErrorRecord $_ -Id $expected.id) -and -not $readError) { $readError = $_.Exception.Message } }
                }
                if ($readError) { $expected.status = 'ReadFailed'; $problem = 'the read by id failed: ' + $readError }
                elseif ($null -eq $object) { $expected.status = 'Missing'; $problem = 'not found by its id (deleted outside the tool, or never created)' }
                else {
                    $claims = @($group.Types | Where-Object { Test-IbrPartitionMatch -Type $_ -Item $object })
                    $name = Get-IbrObjectDisplayName $object
                    if ((Get-IbrPropertyText $object 'id') -ne $expected.id) { $expected.status = 'IdentityMismatch'; $problem = 'the read by id did not return this object' }
                    elseif ($claims.Count -ne 1 -or [string]$claims[0].key -ne [string]$type.key) { $expected.status = 'IdentityMismatch'; $problem = 'the object read by its id is not a ' + $type.key }
                    elseif ($expected.displayName -and $name -cne $expected.displayName) { $expected.status = 'IdentityMismatch'; $problem = ('the object read by its id is named "{0}", the registry says "{1}"' -f $name, $expected.displayName) }
                    elseif (Get-IbrExclusionReason -Type $type -Item $object) { $expected.status = 'Excluded'; $expected.message = [string](Get-IbrExclusionReason -Type $type -Item $object); continue }
                }
                if (-not $problem) {
                    try {
                        & $exportOne $type $object $result $group.Path
                        [void]$seen.Add(('{0}|{1}' -f $type.key, $expected.id))
                        $result.reconciled++
                        $expected.status = 'Reconciled'; $expected.provenance = 'Journal'
                        $expected.message = 'Not yet in the list of ' + $group.Path + '; read by its id with its children and assignments.'
                        Write-IbrLog ("[{0}] {1} ({2}) is not yet in the list: read by its id and exported (registry {3})." -f $type.key, $expected.displayName, $expected.id, $expected.origin) -Level WARN
                        continue
                    }
                    catch { $expected.status = 'ExportFailed'; $problem = 'its read by id was not complete: ' + $_.Exception.Message }
                }
                $expected.message = $problem
                $text = ('{0} "{1}" ({2}) of the registry: {3}' -f $type.key, $expected.displayName, $expected.id, $problem)
                $reconProblems.Add($text)
                $result.errors.Add($text)
                if ($result.status -eq 'Exported') { $result.status = 'Partial' }
                Write-IbrLog $text -Level ERROR
            }
        }

        # Objects that Intune never lists (custom profiles of visionOS and tvOS, test tenant, 2026-12-26) but that a
        # saved policy uses: read by the id the policy holds. One that nothing uses cannot be found.
        foreach ($type in @($Types | Where-Object { [bool](Get-IbrObjectPropertyOrDefault $_ 'readReferenced' $false) })) {
            $result = $results[[string]$type.key]
            $endpointPath = [string]@($type.endpoints)[0].path
            foreach ($id in @($allReferences | Where-Object { $_.kind -eq [string]$type.referenceKind } | ForEach-Object { [string]$_.id } | Select-Object -Unique)) {
                if ($seen.Contains(('{0}|{1}' -f $type.key, $id))) { continue }
                try {
                    $object = Invoke-IbrGraphRequest -Method GET -Uri (Get-IbrItemUri -EndpointPath $endpointPath -Id $id) -Api ([string]$type.api) -Step ('Referenced ' + $type.key)
                    & $exportOne $type $object $result $endpointPath
                    [void]$seen.Add(('{0}|{1}' -f $type.key, $id))
                    Write-IbrLog ("[{0}] {1} is not in the list of Intune: read by its id, because a saved policy uses it." -f $type.key, $id)
                }
                catch {
                    if (Test-IbrGraphObjectNotFound -ErrorRecord $_ -Id $id) { $globalWarnings.Add(('{0} {1}, used by a saved policy, was not found: deleted or not visible.' -f $type.displayName, $id)); continue }
                    $message = $_.Exception.Message
                    Write-IbrLog ("[{0}] Object {1} failed: {2}" -f $type.key, $id, $message) -Level ERROR
                    $result.failed++
                    $result.failedItems.Add([pscustomobject][ordered]@{ id = $id; displayName = ''; error = $message })
                }
            }
        }

        foreach ($result in $results.Values) {
            if ($result.status -ne 'Failed' -and $result.failed -gt 0) { $result.status = 'Partial' }
            Write-IbrLog ("{0}: {1}, exported={2}, excluded={3}, failed={4}, warnings={5}, limited={6}" -f $result.key, $result.status, $result.count, $result.excluded, $result.failed, $result.warnings, $result.limitedItems)
            foreach ($limitation in $result.limitations) { Write-IbrLog ("{0}: known limitation for {1} object(s): {2}" -f $result.key, $result.limitedItems, $limitation) -Level WARN }
        }

        # Packages of the apps: kept in the library, never in the backup. A missing package is a warning,
        # never an error: the configuration of the app is saved.
        $packages = $null
        if ($PackageStore) {
            if ($script:IbrPackageTypeKey -notin $selectedKeys) { $globalWarnings.Add('The app packages were not saved: the apps with content are not selected.') }
            else {
                & $report -Next
                $packages = Save-IbrAppPackage -App $packageApps.ToArray() -StoreRoot $PackageStore -TenantId $TenantId -Protection $Protection -SourceFolder $PackageSource -Progress $report
                foreach ($problem in $packages.Problems) { $globalWarnings.Add('App packages: ' + $problem) }
                $open = @($packages.Entries | Where-Object { $_.status -notin @('Saved', 'NoContent') })
                if ($open.Count -gt 0) { $globalWarnings.Add(('{0} app package(s) are not saved ({1}). See packages.json.' -f $open.Count, ((@($open | Group-Object status | Sort-Object Name | ForEach-Object { '{0}: {1}' -f $_.Name, $_.Count })) -join ', '))) }
                Write-IbrLog ('App packages: {0} saved, {1} not saved.' -f @($packages.Entries | Where-Object status -eq 'Saved').Count, $open.Count)
                foreach ($entry in $open) { Write-IbrLog ('App package not saved: {0} [{1}] {2}' -f $entry.displayName, $entry.status, $entry.message) -Level WARN }
                Save-IbrJsonFile -Path (Join-Path $workFolder $script:IbrPackagesName) -InputObject ([pscustomobject][ordered]@{ packagesSchemaVersion = 1; items = @($packages.Entries) }) -Confirm:$false
            }
        }

        & $report -Next
        # Referenced names: objects of this backup first, then Entra groups through Graph.
        $references = [ordered]@{}
        $groupIds = @($allReferences | Where-Object { $_.kind -eq 'Group' } | ForEach-Object id | Select-Object -Unique)
        $groupResolution = 'NotNeeded'
        if ($groupIds.Count -gt 0) {
            try {
                $references['Group'] = Resolve-IbrGroupName -Id $groupIds
                $groupResolution = 'Resolved'
                $unresolved = @($references['Group'].Values | Where-Object { -not $_.resolved }).Count
                if ($unresolved -gt 0) { $globalWarnings.Add("$unresolved referenced group(s) were not found (deleted or not visible).") }
            }
            catch {
                $groupResolution = 'Failed'
                $globalWarnings.Add('Group names could not be resolved: ' + $_.Exception.Message)
                Write-IbrLog ('Group names could not be resolved: ' + $_.Exception.Message) -Level ERROR
            }
        }
        foreach ($reference in $allReferences) {
            if ($reference.kind -eq 'Group') { continue }
            if (-not $references.Contains($reference.kind)) { $references[$reference.kind] = [ordered]@{} }
            $key = '{0}|{1}' -f $reference.kind, $reference.id
            if (-not $references[$reference.kind].Contains($reference.id)) {
                $references[$reference.kind][$reference.id] = if ($names.ContainsKey($key)) { [pscustomobject][ordered]@{ resolved = $true; displayName = $names[$key] } } else { [pscustomobject][ordered]@{ resolved = $false; displayName = ''; reason = 'Not in this backup (type not selected, built-in or deleted).' } }
            }
        }
        Save-IbrJsonFile -Path (Join-Path $workFolder $script:IbrReferencesName) -InputObject $references -Confirm:$false

        & $report -Next
        $failedTypes = @($results.Values | Where-Object { $_.status -ne 'Exported' }).Count
        # An object with a known limitation never leaves the backup Complete.
        $warningCount = @($results.Values | Measure-Object -Property warnings -Sum).Sum + @($results.Values | Measure-Object -Property limitedItems -Sum).Sum + $globalWarnings.Count + $unclassified.Count
        $reconciledCount = @($reconItems | Where-Object status -eq 'Reconciled').Count
        if ($reconciledCount -gt 0) { $globalWarnings.Add(('{0} object(s) of the registry were not yet in their list: read by their id and exported (provenance Journal, see reconciliation).' -f $reconciledCount)) }
        $warningCount += $reconciledCount
        # Never Complete when an object the registry expects could not be backed up, or the registry cannot be trusted.
        $status = if ($failedTypes -gt 0 -or $groupResolution -eq 'Failed' -or $reconProblems.Count -gt 0) { 'Incomplete' } elseif ($warningCount -gt 0) { 'CompletedWithWarnings' } else { 'Complete' }

        $secretCount = @($secretRecords | ForEach-Object { $_.secrets.Count } | Measure-Object -Sum).Sum
        if ($secretRecords.Count -gt 0) {
            Save-IbrJsonFile -Path (Join-Path $workFolder $script:IbrSecretsName) -InputObject ([pscustomobject][ordered]@{ secretsSchemaVersion = 1; items = @($secretRecords) }) -Confirm:$false
        }
        $files = [Collections.Generic.List[object]]::new()
        foreach ($file in @(Get-ChildItem -LiteralPath $workFolder -File -Recurse | Sort-Object FullName)) {
            $files.Add([pscustomobject][ordered]@{ path = (Get-IbrRelativePath -Root $workFolder -Path $file.FullName); sha256 = (Get-IbrFileSha256 -Path $file.FullName); size = $file.Length })
        }
        $manifest = [pscustomobject][ordered]@{
            backupSchemaVersion = $tool.BackupSchemaVersion
            toolName            = $tool.ToolName
            toolVersion         = $tool.ToolVersion
            catalogVersion      = [string]$Catalog.catalogVersion
            createdUtc          = $Timestamp.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
            tenantId            = $TenantId
            tenantDisplayName   = $TenantDisplayName
            intuneServiceRelease              = $IntuneServiceRelease.intuneServiceRelease
            intuneServiceReleaseSource        = [string]$IntuneServiceRelease.intuneServiceReleaseSource
            intuneServiceReleaseDetectedAtUtc = $IntuneServiceRelease.intuneServiceReleaseDetectedAtUtc
            intuneServiceReleaseStatus        = [string]$IntuneServiceRelease.intuneServiceReleaseStatus
            account             = $Identity
            status              = $status
            groupResolution     = $groupResolution
            secretsIncluded     = [bool]$IncludeSecrets
            secretValues        = [int]$secretCount
            encryption          = $(if ($null -ne $Protection) { [pscustomobject][ordered]@{ cipher = 'AES-256-GCM'; protection = [string]$Protection.Kind } } else { $null })
            warnings            = @($globalWarnings)
            types               = @($results.Values)
            unclassified        = @($unclassified)
            reconciliation      = $(if ($null -ne $Registry) { [pscustomobject][ordered]@{ source = [string](Get-IbrObjectPropertyOrDefault $Registry 'Source' ''); checked = $reconItems.Count; inCollection = @($reconItems | Where-Object status -eq 'InCollection').Count; reconciled = $reconciledCount; problems = @($reconProblems); items = @($reconItems) } } else { $null })
            files               = @($files)
        }
        Save-IbrJsonFile -Path (Join-Path $workFolder $script:IbrManifestName) -InputObject $manifest -Confirm:$false
        $objectCount = [int](@($results.Values | Measure-Object -Property count -Sum).Sum)
    }
    catch {
        # An encrypted backup never leaves its plaintext working folder behind, even when it fails.
        if ($null -ne $Protection) {
            Remove-IbrPlainFolder -Path $workFolder
            if (Test-Path -LiteralPath $markFolder) { Remove-Item -LiteralPath $markFolder -Recurse -Force }
        }
        throw
    }
    if ($null -ne $Protection) {
        # The plaintext folder exists only while it is zipped; it is overwritten and removed after the archive is checked.
        $metadata = [ordered]@{
            tenantId = $TenantId; tenantDisplayName = $TenantDisplayName; createdUtc = $manifest.createdUtc; status = $status; objects = $objectCount
            types = @($results.Values).Count; toolVersion = $tool.ToolVersion; backupSchemaVersion = $tool.BackupSchemaVersion; secretsIncluded = [bool]$IncludeSecrets
            intuneServiceRelease = $IntuneServiceRelease.intuneServiceRelease; intuneServiceReleaseStatus = [string]$IntuneServiceRelease.intuneServiceReleaseStatus
        }
        try { $archive = Protect-IbrBackupFolder -Path $workFolder -Protection $Protection -DestinationPath ($finalFolder + $script:IbrArchiveExtension) -Metadata $metadata -RemoveSource -Confirm:$false }
        catch { Remove-IbrPlainFolder -Path $workFolder; throw }
        finally { if (Test-Path -LiteralPath $markFolder) { Remove-Item -LiteralPath $markFolder -Recurse -Force } }
        Write-IbrLog ("Backup finished. Status={0}; Objects={1}; Files={2}; Secret values={3}; Archive={4}" -f $status, $objectCount, $files.Count, $secretCount, $archive.Path)
        return [pscustomobject]@{ Path = $archive.Path; Status = $status; Manifest = $manifest; Encrypted = $true; Packages = @($(if ($null -ne $packages) { $packages.Entries })) }
    }
    Move-Item -LiteralPath $workFolder -Destination $finalFolder
    Write-IbrLog ("Backup finished. Status={0}; Objects={1}; Files={2}; Folder={3}" -f $status, $objectCount, $files.Count, $finalFolder)
    return [pscustomobject]@{ Path = $finalFolder; Status = $status; Manifest = $manifest; Encrypted = $false; Packages = @() }
}

#endregion

#region Integrity

function Test-IbrBackupIntegrity {
    <#
    .SYNOPSIS
        Checks a backup folder: manifest schema version, presence and SHA256 of every listed
        file, and no file that is not listed. Returns Valid, Errors, Warnings, ListedFiles and
        Note. The manifest is not signed: this finds damaged, missing or added files, it does not
        prove that nobody changed the backup and its manifest together. Packages gives the entries of
        packages.json, or nothing for a backup made without the app packages. Content gives the files of
        an archive opened in memory; Path is then only its name.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Content)

    $errors = [Collections.Generic.List[string]]::new()
    $warnings = [Collections.Generic.List[string]]::new()
    $badFiles = [Collections.Generic.List[string]]::new()
    $listed = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $keep = $null -ne $Content
    if ($null -eq $Content -and (Test-Path -LiteralPath $Path -PathType Container)) { $Content = Get-IbrFolderContent -Path $Path }
    $manifestFile = if ($null -ne $Content) { Get-IbrContentFile -Content $Content -RelativePath $script:IbrManifestName } else { $null }
    $manifest = $null
    $packages = $null
    if ($Path.EndsWith('.partial')) { $errors.Add('This backup was interrupted (.partial folder) and must not be used.') }
    if ($null -eq $manifestFile) { $errors.Add('manifest.json is missing.') }
    else {
        try { $manifest = Read-IbrContentJson -Content $Content -RelativePath $script:IbrManifestName } catch { $errors.Add($_.Exception.Message) }
    }
    if ($null -ne $manifest) {
        $supported = (Get-IbrToolInfo).BackupSchemaVersion
        $version = [int](Get-IbrPropertyText $manifest 'backupSchemaVersion')
        if ($version -gt $supported) { $errors.Add("Backup schema version $version is newer than the supported version $supported. Use a newer version of the tool.") }
        elseif ($version -lt 1) { $errors.Add('Backup schema version is missing or invalid.') }
        # Schema 3 writes the Intune service release (Available with its source and date, or Unknown).
        if ($version -ge 3) { foreach ($problem in @(Test-IbrIntuneServiceRelease -InputObject $manifest)) { $errors.Add('Manifest: ' + $problem) } }

        $listedEntries = @(Get-IbrObjectPropertyOrDefault $manifest 'files' @() | Where-Object { $null -ne $_ })
        $hashes = Get-IbrContentSha256 -Content $Content -RelativePath ([string[]]@($listedEntries | ForEach-Object { [string]$_.path })) -KeepJson:$keep
        foreach ($file in $listedEntries) {
            $relative = [string]$file.path
            # A path found in the backup is inside it; only another one needs the check.
            if (-not $Content.Files.ContainsKey($relative) -and -not (Test-IbrPathInside -Path (Join-Path $Path $relative) -Parent $Path)) { $errors.Add("Listed file is outside the backup folder: $relative"); $badFiles.Add($relative); continue }
            [void]$listed.Add($relative)
            if (-not $hashes.ContainsKey($relative)) { $errors.Add("Missing file: $relative"); $badFiles.Add($relative); continue }
            if ($hashes[$relative] -eq '') { $errors.Add("File cannot be read: $relative"); $badFiles.Add($relative); continue }
            if ($hashes[$relative] -ne ([string]$file.sha256).ToUpperInvariant()) { $errors.Add("Hash mismatch: $relative"); $badFiles.Add($relative) }
        }
        foreach ($relative in $Content.Names) {
            if ($relative -ne $script:IbrManifestName -and -not $listed.Contains($relative)) { $errors.Add("File not listed in the manifest, it is refused: $relative") }
        }
        if ($listed.Contains($script:IbrPackagesName) -and -not $badFiles.Contains($script:IbrPackagesName)) {
            try { $packages = @((Read-IbrContentJson -Content $Content -RelativePath $script:IbrPackagesName).items | Where-Object { $null -ne $_ }) }
            catch { $errors.Add('packages.json cannot be read: the state of the app packages is unknown.') }
        }
        if ([string](Get-IbrObjectPropertyOrDefault $manifest 'status' '') -eq 'Incomplete') { $warnings.Add('The backup status is Incomplete: some types or names were not exported (see manifest).') }
        $reconciliation = Get-IbrObjectPropertyOrDefault $manifest 'reconciliation' $null
        if ($null -ne $reconciliation) {
            foreach ($entry in @(Get-IbrObjectPropertyOrDefault $reconciliation 'items' @() | Where-Object { [string]$_.status -eq 'Reconciled' })) { $warnings.Add(('Read by its id, not from the list (provenance {0}): {1} {2} ({3})' -f $entry.provenance, $entry.typeKey, $entry.displayName, $entry.id)) }
            foreach ($problem in @(Get-IbrObjectPropertyOrDefault $reconciliation 'problems' @())) { $warnings.Add('Registry object not backed up: ' + [string]$problem) }
        }
        foreach ($typeResult in @(Get-IbrObjectPropertyOrDefault $manifest 'types' @())) {
            $limited = [int](Get-IbrObjectPropertyOrDefault $typeResult 'limitedItems' 0)
            foreach ($limitation in @(Get-IbrObjectPropertyOrDefault $typeResult 'limitations' @())) { if ($limited -gt 0 -and $limitation) { $warnings.Add(('Known limitation, {0} ({1} object(s)): {2}' -f $typeResult.key, $limited, $limitation)) } }
        }
    }
    return [pscustomobject]@{ Valid = ($errors.Count -eq 0); Errors = @($errors); Warnings = @($warnings); Manifest = $manifest; BadFiles = @($badFiles); ListedFiles = @($listed); Packages = $packages; Note = $script:IbrIntegrityNote }
}

function Get-IbrBackupList {
    <#
    .SYNOPSIS
        Lists the backup folders under a backup root (newest first) from their manifests.
        Interrupted (.partial) folders are listed with status Interrupted. Hashes are not checked.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$BackupRoot)
    $backups = [Collections.Generic.List[object]]::new()
    if (-not (Test-Path -LiteralPath $BackupRoot -PathType Container)) { return $backups.ToArray() }
    foreach ($tenantFolder in @(Get-ChildItem -LiteralPath $BackupRoot -Directory)) {
        foreach ($folder in @(Get-ChildItem -LiteralPath $tenantFolder.FullName -Directory)) {
            $manifestPath = Join-Path $folder.FullName $script:IbrManifestName
            $interrupted = $folder.Name.EndsWith('.partial')
            if (-not $interrupted -and -not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) { continue }
            $manifest = $null
            if (-not $interrupted) { try { $manifest = Read-IbrJsonFile -Path $manifestPath } catch { $manifest = $null } }
            $objects = 0
            if ($null -ne $manifest) { foreach ($type in @($manifest.types)) { $objects += [int](Get-IbrObjectPropertyOrDefault $type 'count' 0) } }
            $backups.Add([pscustomobject][ordered]@{
                    Name          = $folder.Name
                    Path          = $folder.FullName
                    TenantId      = $(if ($null -ne $manifest) { [string](Get-IbrObjectPropertyOrDefault $manifest 'tenantId' '') } else { $tenantFolder.Name })
                    TenantName    = $(if ($null -ne $manifest) { [string](Get-IbrObjectPropertyOrDefault $manifest 'tenantDisplayName' '') } else { '' })
                    CreatedUtc    = $(if ($null -ne $manifest) { [string](Get-IbrObjectPropertyOrDefault $manifest 'createdUtc' '') } else { '' })
                    Status        = $(if ($interrupted) { 'Interrupted' } elseif ($null -eq $manifest) { 'Unreadable' } else { [string](Get-IbrObjectPropertyOrDefault $manifest 'status' '') })
                    Objects       = $objects
                    Types         = $(if ($null -ne $manifest) { @($manifest.types).Count } else { 0 })
                    ToolVersion   = $(if ($null -ne $manifest) { [string](Get-IbrObjectPropertyOrDefault $manifest 'toolVersion' '') } else { '' })
                    SchemaVersion = $(if ($null -ne $manifest) { [int](Get-IbrObjectPropertyOrDefault $manifest 'backupSchemaVersion' 0) } else { 0 })
                    IntuneRelease = $(if ($null -ne $manifest -and [string](Get-IbrObjectPropertyOrDefault $manifest 'intuneServiceReleaseStatus' '') -eq 'Available') { [string]$manifest.intuneServiceRelease } else { 'Unknown' })
                    Encrypted     = $false
                    Secrets       = $(if ($null -ne $manifest) { [bool](Get-IbrObjectPropertyOrDefault $manifest 'secretsIncluded' $false) } else { $false })
                })
        }
        # Encrypted archives: the public header gives the summary (authenticated only when the archive is opened).
        foreach ($file in @(Get-ChildItem -LiteralPath $tenantFolder.FullName -File -Filter ('*' + $script:IbrArchiveExtension))) {
            $metadata = $null
            try { $metadata = (Read-IbrArchiveHeader -Path $file.FullName).metadata } catch { $metadata = $null }
            $backups.Add([pscustomobject][ordered]@{
                    Name          = $file.Name
                    Path          = $file.FullName
                    TenantId      = $(if ($null -ne $metadata) { [string](Get-IbrObjectPropertyOrDefault $metadata 'tenantId' '') } else { $tenantFolder.Name })
                    TenantName    = $(if ($null -ne $metadata) { [string](Get-IbrObjectPropertyOrDefault $metadata 'tenantDisplayName' '') } else { '' })
                    CreatedUtc    = $(if ($null -ne $metadata) { [string](Get-IbrObjectPropertyOrDefault $metadata 'createdUtc' '') } else { '' })
                    Status        = $(if ($null -ne $metadata) { [string](Get-IbrObjectPropertyOrDefault $metadata 'status' '') } else { 'Unreadable' })
                    Objects       = $(if ($null -ne $metadata) { [int](Get-IbrObjectPropertyOrDefault $metadata 'objects' 0) } else { 0 })
                    Types         = $(if ($null -ne $metadata) { [int](Get-IbrObjectPropertyOrDefault $metadata 'types' 0) } else { 0 })
                    ToolVersion   = $(if ($null -ne $metadata) { [string](Get-IbrObjectPropertyOrDefault $metadata 'toolVersion' '') } else { '' })
                    SchemaVersion = $(if ($null -ne $metadata) { [int](Get-IbrObjectPropertyOrDefault $metadata 'backupSchemaVersion' 0) } else { 0 })
                    IntuneRelease = $(if ($null -ne $metadata -and [string](Get-IbrObjectPropertyOrDefault $metadata 'intuneServiceReleaseStatus' '') -eq 'Available') { [string]$metadata.intuneServiceRelease } else { 'Unknown' })
                    Encrypted     = $true
                    Secrets       = $(if ($null -ne $metadata) { [bool](Get-IbrObjectPropertyOrDefault $metadata 'secretsIncluded' $false) } else { $false })
                })
        }
    }
    return @($backups | Sort-Object Name -Descending)
}

#endregion

#region Schema migrations

function Update-IbrBackupSchema {
    <#
    .SYNOPSIS
        Brings a manifest and the object envelopes of an older backup schema to the current one,
        in memory only: the backup files are never changed (their hashes stay valid).
        Each step adds what a newer schema writes, with the value an older backup implies.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Manifest, [AllowEmptyCollection()][object[]]$Envelope = @())
    $current = (Get-IbrToolInfo).BackupSchemaVersion
    $version = [int](Get-IbrPropertyText $Manifest 'backupSchemaVersion')
    $from = $version
    while ($version -lt $current) {
        switch ($version) {
            1 {
                # Schema 2 (tool 0.3.0): encrypted archives and "Include secrets".
                foreach ($name in @('secretsIncluded', 'secretValues', 'encryption')) {
                    if ($null -eq $Manifest.PSObject.Properties[$name]) { $Manifest | Add-Member -NotePropertyName $name -NotePropertyValue $(switch ($name) { 'secretsIncluded' { $false } 'secretValues' { 0 } default { $null } }) }
                }
                foreach ($item in @($Envelope)) {
                    if ($null -ne $item -and $null -ne $item.PSObject.Properties['ibr'] -and $null -eq $item.ibr.PSObject.Properties['secretsIncluded']) { $item.ibr | Add-Member -NotePropertyName secretsIncluded -NotePropertyValue @() }
                }
            }
            2 {
                # Schema 3 (tool 0.3.0): Intune service release; an older backup did not record it.
                $unknown = New-IbrIntuneServiceRelease -Release ''
                foreach ($property in @($unknown.PSObject.Properties)) {
                    if ($null -eq $Manifest.PSObject.Properties[$property.Name]) { $Manifest | Add-Member -NotePropertyName $property.Name -NotePropertyValue $property.Value }
                }
            }
            default { throw "No migration is defined from backup schema $version." }
        }
        $version++
    }
    if ($from -ne $current) {
        $Manifest.backupSchemaVersion = $current
        $Manifest | Add-Member -NotePropertyName migratedFrom -NotePropertyValue $from -Force
        Write-IbrLog ("Backup schema {0} read as schema {1} (in memory; the backup files are not changed)." -f $from, $current)
    }
    return $from
}

#endregion

#region Encrypted backups, jobs and retention

function Test-IbrBackupPathIntegrity {
    <#
    .SYNOPSIS
        Integrity of a backup folder or of an encrypted archive. An archive is authenticated, then
        checked like a folder (manifest, SHA256 of every file) in memory. A very large one is
        extracted to a temporary folder, overwritten and removed after the check.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    if (-not (Test-IbrArchivePath -Path $Path)) { return (Test-IbrBackupIntegrity -Path $Path) }
    $content = Open-IbrArchiveContent -Path $Path -Protection $Protection
    if ($null -ne $content) {
        try {
            $check = Test-IbrBackupIntegrity -Path $content.Root -Content $content
            $check | Add-Member -NotePropertyName Encrypted -NotePropertyValue $true -Force
            return $check
        }
        finally { Close-IbrBackupContent -Content $content }
    }
    $temp = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IBR-Verify-' + [guid]::NewGuid().ToString('N'))
    try {
        $folder = Expand-IbrEncryptedBackup -Path $Path -Protection $Protection -Destination (Join-Path $temp 'backup') -Confirm:$false
        $check = Test-IbrBackupIntegrity -Path $folder
        $check | Add-Member -NotePropertyName Encrypted -NotePropertyValue $true -Force
        return $check
    }
    finally { if (Test-Path -LiteralPath $temp) { Remove-IbrPlainFolder -Path $temp } }
}

function Invoke-IbrBackupRetention {
    <#
    .SYNOPSIS
        Removes the old backups of one tenant. KeepLast keeps the newest N usable backups
        (Complete or CompletedWithWarnings); KeepDays keeps every backup younger than N days; a
        backup is removed only when no active rule keeps it. The newest usable backup is always
        kept. Incomplete and unreadable backups never count as usable: they are removed once
        older than the oldest usable backup kept. Interrupted (.partial) folders older than one
        day are removed, and so are the clear working folders that an encrypted backup of this Windows
        user left in the temporary folder when it was killed. 0 turns a rule off; with both rules off nothing is removed.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][string]$BackupRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [ValidateRange(0, 10000)][int]$KeepLast = 0,
        [ValidateRange(0, 36500)][int]$KeepDays = 0,
        [datetime]$Now = [datetime]::UtcNow
    )
    $removed = [Collections.Generic.List[object]]::new()
    if ($KeepLast -eq 0 -and $KeepDays -eq 0) { return $removed.ToArray() }
    $tenantFolder = Join-Path $BackupRoot (Get-IbrSafeFileName -Name $TenantId -MaxLength 120)
    if (-not (Test-Path -LiteralPath $tenantFolder -PathType Container)) { return $removed.ToArray() }
    $now = $Now.ToUniversalTime()
    $entries = @(Get-IbrBackupList -BackupRoot $BackupRoot | Where-Object { (Split-Path -Path $_.Path -Parent) -eq $tenantFolder } | ForEach-Object {
            $created = [datetime]::MinValue
            if (-not [datetime]::TryParse([string]$_.CreatedUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal -bor [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$created)) {
                $created = (Get-Item -LiteralPath $_.Path).LastWriteTimeUtc
            }
            [pscustomobject]@{ Entry = $_; Created = $created; Usable = ([string]$_.Status -in @('Complete', 'CompletedWithWarnings')) }
        } | Sort-Object Created -Descending)
    $usable = @($entries | Where-Object Usable)
    $keep = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if ($usable.Count -gt 0) { [void]$keep.Add($usable[0].Entry.Path) }
    for ($index = 0; $index -lt $usable.Count; $index++) {
        $candidate = $usable[$index]
        $byCount = $KeepLast -gt 0 -and $index -lt $KeepLast
        $byAge = $KeepDays -gt 0 -and ($now - $candidate.Created).TotalDays -lt $KeepDays
        if ($byCount -or $byAge) { [void]$keep.Add($candidate.Entry.Path) }
    }
    $oldestKept = @($usable | Where-Object { $keep.Contains($_.Entry.Path) } | Select-Object -Last 1)
    foreach ($candidate in $entries) {
        $path = [string]$candidate.Entry.Path
        if ($keep.Contains($path)) { continue }
        $reason = ''
        if ([string]$candidate.Entry.Status -eq 'Interrupted') {
            if (($now - $candidate.Created).TotalDays -ge 1) { $reason = 'Interrupted backup older than one day.' }
        }
        elseif ($candidate.Usable) { $reason = ('Retention: KeepLast={0}, KeepDays={1}.' -f $KeepLast, $KeepDays) }
        elseif ($oldestKept.Count -gt 0 -and $candidate.Created -lt $oldestKept[0].Created) { $reason = ('{0} backup older than the oldest usable backup kept.' -f $candidate.Entry.Status) }
        if (-not $reason) { continue }
        if ($PSCmdlet.ShouldProcess($path, 'Remove old backup')) {
            Remove-Item -LiteralPath $path -Recurse -Force
            Write-IbrLog ("Backup removed: {0} ({1})" -f $path, $reason)
            $removed.Add([pscustomobject][ordered]@{ Path = $path; Status = [string]$candidate.Entry.Status; Reason = $reason })
        }
    }
    foreach ($folder in @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Directory -Filter 'SmartM365-IBR-Backup-*' -ErrorAction SilentlyContinue)) {
        $time = if ($folder.CreationTimeUtc -gt $folder.LastWriteTimeUtc) { $folder.CreationTimeUtc } else { $folder.LastWriteTimeUtc }
        if ($folder.Name -cnotmatch '^SmartM365-IBR-Backup-[0-9a-f]{32}$' -or ([datetime]::UtcNow - $time).TotalDays -lt 1) { continue }
        # A link would lead to files that are not the ones of the tool.
        if (@(@($folder) + @(Get-ChildItem -LiteralPath $folder.FullName -Recurse -Force) | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }).Count -gt 0) { continue }
        if ($PSCmdlet.ShouldProcess($folder.FullName, 'Overwrite and remove the clear files of an interrupted backup')) {
            Remove-IbrPlainFolder -Path $folder.FullName
            $reason = 'Clear working folder of a backup interrupted more than one day ago.'
            Write-IbrLog ("Backup removed: {0} ({1})" -f $folder.FullName, $reason)
            $removed.Add([pscustomobject][ordered]@{ Path = $folder.FullName; Status = 'Interrupted'; Reason = $reason })
        }
    }
    return $removed.ToArray()
}

function Get-IbrIntuneServiceReleaseFromGraph {
    <#
    .SYNOPSIS
        Reads the Intune service release from Microsoft Graph. No documented Graph API (v1.0 or
        beta) returns it (checked 2026-12-20): returns $null and sends no request. Undocumented
        admin center endpoints are never used.
    #>
    [CmdletBinding()]
    param()
    return $null
}

function Resolve-IbrIntuneServiceRelease {
    <#
    .SYNOPSIS
        Intune service release of a backup or restore target: the value given now (Manual,
        dated now), else the tenant profile value (Manual, dated when it was checked, or now),
        else Graph (none documented), else Unknown.
    #>
    [CmdletBinding()]
    param([AllowEmptyString()][string]$Release = '', [AllowNull()][psobject]$TenantProfile = $null, [datetime]$Now = [datetime]::UtcNow)
    if ($Release.Trim()) { return (New-IbrIntuneServiceRelease -Release $Release -Source Manual -DetectedAtUtc $Now) }
    $profileRelease = if ($null -ne $TenantProfile -and $null -ne $TenantProfile.PSObject.Properties['IntuneServiceRelease']) { [string]$TenantProfile.IntuneServiceRelease } else { '' }
    if ($profileRelease) {
        $checked = [string]$TenantProfile.IntuneServiceReleaseCheckedUtc
        $date = if ($checked) { [datetime]::Parse($checked, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal) } else { $Now }
        return (New-IbrIntuneServiceRelease -Release $profileRelease -Source Manual -DetectedAtUtc $date)
    }
    $fromGraph = Get-IbrIntuneServiceReleaseFromGraph
    if ($null -ne $fromGraph) { return $fromGraph }
    return (New-IbrIntuneServiceRelease -Release '')
}

function Invoke-IbrBackupJob {
    <#
    .SYNOPSIS
        One backup run as the command line and the scheduled task do it: sign-in (a certificate
        sign-in is read only), backup, integrity check of what was written (archive included),
        retention, sign-out. Returns ExitCode 0 (usable backup) or 2 (Incomplete or not valid);
        sign-in failures throw with exit code 3, archive failures with exit code 4.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][psobject]$Config,
        [Parameter(Mandatory = $true)][psobject]$TenantProfile,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][object[]]$Types,
        [Parameter(Mandatory = $true)][string]$BackupRoot,
        [AllowNull()][psobject]$Protection,
        [switch]$IncludeSecrets,
        [switch]$UseDeviceCode,
        # Returns the registry of the objects created by restores for the connected tenant id
        # (Get-IbrRegistryExpectedObject): local files only, see Invoke-IbrBackup -Registry.
        [scriptblock]$RegistryProvider = $null,
        # Intune service release entered for this backup (4 digits); '' = the tenant profile value, else Unknown.
        [AllowEmptyString()][string]$IntuneServiceRelease = '',
        # Library of the app packages and folder with the .intunewin files, see Invoke-IbrBackup.
        [AllowEmptyString()][string]$PackageStore = '',
        [AllowEmptyString()][string]$PackageSource = '',
        # The risks of a backup without encryption are accepted (needed for a Production profile).
        [switch]$AcceptUnencryptedBackup
    )
    if ($PackageStore -and $null -eq $Protection) { throw 'Saving the app packages needs an encrypted backup: set Backup.Encryption to Password or Certificate.' }
    if ($IncludeSecrets -and $null -eq $Protection) { throw 'Include secrets needs an encrypted backup: set Backup.Encryption to Password or Certificate.' }
    # Checked before the sign-in: a bad value never costs a connection.
    $release = Resolve-IbrIntuneServiceRelease -Release $IntuneServiceRelease -TenantProfile $TenantProfile
    if ($null -eq $Protection) { Assert-IbrUnencryptedBackup -TenantProfile $TenantProfile -Accepted:$AcceptUnencryptedBackup }
    $scopes = Get-IbrRequiredReadPermission -Types $Types
    Write-IbrLog ("Tenant profile={0}; Environment={1}; AuthMode={2}; Types={3}; BackupRoot={4}; Encryption={5}; IncludeSecrets={6}" -f $TenantProfile.Name, $TenantProfile.Environment, $TenantProfile.AuthMode, $Types.Count, $BackupRoot, $(if ($null -ne $Protection) { $Protection.Kind } else { 'None' }), [bool]$IncludeSecrets)
    $settings = $Config.Graph
    Set-IbrGraphSettings -BaseUri ([string]$settings.BaseUri) -V1BaseUri ([string]$settings.V1BaseUri) -MaxRetries ([int]$settings.MaxRetries)
    $connection = Connect-IbrGraph -TenantProfile $TenantProfile -Scopes $scopes -UseDeviceCode:$UseDeviceCode
    try {
        $tenantName = ''
        try {
            $organization = Invoke-IbrGraphRequest -Method GET -Uri '/organization?$select=id,displayName' -Api 'v1.0' -Step 'Organization'
            $tenantName = [string](@($organization.value)[0].displayName)
        }
        catch { Write-IbrLog ('Tenant display name not read: ' + $_.Exception.Message) -Level WARN }
        $backupSettings = $Config.Backup
        $Registry = if ($null -ne $RegistryProvider) { & $RegistryProvider ([string]$connection.TenantId) } else { $null }
        $result = Invoke-IbrBackup -Catalog $Catalog -Types $Types -BackupRoot $BackupRoot -TenantId $connection.TenantId -TenantDisplayName $tenantName -Identity $connection.Identity -MaxFileNameLength ([int]$backupSettings.MaxFileNameLength) -WriteContentFiles ([bool]$backupSettings.WriteContentFiles) -Protection $Protection -IncludeSecrets:$IncludeSecrets -Registry $Registry -IntuneServiceRelease $release -PackageStore $PackageStore -PackageSource $PackageSource
    }
    finally { Disconnect-IbrGraph }
    $check = Test-IbrBackupPathIntegrity -Path $result.Path -Protection $Protection
    foreach ($message in @($check.Errors)) { Write-IbrLog $message -Level ERROR }
    $exitCode = if ($result.Status -eq 'Incomplete' -or -not $check.Valid) { 2 } else { 0 }
    $removed = @()
    $retention = Get-IbrObjectPropertyOrDefault $Config.Backup 'Retention' $null
    if ($exitCode -eq 0 -and $null -ne $retention) {
        $removed = @(Invoke-IbrBackupRetention -BackupRoot $BackupRoot -TenantId $connection.TenantId -KeepLast ([int](Get-IbrObjectPropertyOrDefault $retention 'KeepLast' 0)) -KeepDays ([int](Get-IbrObjectPropertyOrDefault $retention 'KeepDays' 0)) -Confirm:$false)
    }
    elseif ($exitCode -ne 0) { Write-IbrLog 'Retention skipped: the new backup is not usable, so no older backup is removed.' -Level WARN }
    Write-IbrLog ("Backup status: {0}; integrity: {1}; removed by retention: {2}; path: {3}" -f $result.Status, $(if ($check.Valid) { 'valid' } else { 'INVALID' }), $removed.Count, $result.Path)
    return [pscustomobject]@{ ExitCode = $exitCode; Result = $result; Check = $check; Removed = $removed; Connection = $connection }
}

#endregion
Export-ModuleMember -Function @(
    'Invoke-IbrBackup', 'Test-IbrBackupIntegrity', 'Resolve-IbrGroupName', 'Save-IbrExportItem', 'Get-IbrBackupList',
    'Update-IbrBackupSchema', 'Test-IbrBackupPathIntegrity', 'Invoke-IbrBackupRetention', 'Invoke-IbrBackupJob',
    'Get-IbrIntuneServiceReleaseFromGraph', 'Resolve-IbrIntuneServiceRelease'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCBknMuHZHJdP086
# Cis2TTd/snCIc1fecKgl6BrPccBhlaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIOb2meWWd1gkS0eE+qsPC4nwcH2q5a31aveaJFRgTiZoMA0GCSqG
# SIb3DQEBAQUABIIBgIIfnU+fwwQGviTPbHkZqZ8ok6umtdHqrg3IrYo5q7U0Ffwb
# qVVFJ6M+X6y5y6U3inRh10EfQRO6xY93La1rI7HTkQ/r5WbxPqul7hZgVnTAij44
# tn0jsuw29ArGFJWRFzekwjtsblnagcATXWGyu95EEuaqd37rVMRGPeL/I5AJ6vMP
# WiHcZAi3GDuZwgteqNM3EPkLZIv25UaQEHys0AolSCMUF5N6ZzBmNzgr0qzp+MOc
# vNDj8Vb2ZfJphhDM8w7T612PHsZBs6aiDAl+keTHw3vVLfHediKRLYBZ6CwzoVf3
# Q+wuNezHdZL4I7RXi5v+MzWDRaNl8aV/VHXop3GnT2Cvet+ASXvg2NbtNOcLYcHF
# wJmbhwIQk+8MV7gCJfaTkYFkMvHHADsuGFh1P5wXCQzqFDWCjEQP7df0MKAOExK8
# Kj2fljuKOnhNVHP8SqxOKLtnvm5Khb8Z/zlEJXprMVQAXAqT1xxH5SZ1WpaTZrWg
# 20j27AsJTcZnYWP3D6GCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTU1
# MjVaMC8GCSqGSIb3DQEJBDEiBCA4TLHyjEssQRQwQ+OvfIml/xj7rvhc1HTwUXce
# Q2NOSTANBgkqhkiG9w0BAQEFAASCAgCwsPivfDYPb2pyp7lbFKS1Ason1FDhr/Mw
# oNnXjHLGg6GwWdkFyqJ+vcI/lExKsNImijpwaF1m1cuQw+MdSKl6/GHwfSODbqah
# 09Sv/WKPqj+xyRPdQ+N3sOQI49wTlTrPZUl6fqJCDnpbG7Qr2frbN9IkgsRUq1UE
# DZOJMfJnrmqWlRsgggb/dmjpkzoqAmZKfowr3vXva0uNero8Fs8Y3f1ONL3A9p6D
# ymwe4en2AH5qHaBFHzyL3GcMMDdM1uNoyd23QFULv3l3d0WKkH4Wa13Lg2QK5GC6
# 8RabGV7iO064dp1Q2pOU91WacN4iu29Tkz49+5yYjngdAVSdY5m9YabGVOj9SQc+
# Mhz18Be3ha7D1cDpFmujySvgBf82qlc9yk/j9B80iu88Q5ZaFrnWBL7oGd1lLpFA
# aIyvn3stUCiiKMJZ9UpmtRxqF9Ets5f4S8QoDOs8syiwzroRRXomJ2qATQSoD0Uf
# ys9mWv+2QG+KpEcoEZhVvC3j+af5KLvXbF4lLeMznQ6jZMKeb6epHPBSvlvR3FDp
# tRQCixTaaOQfS6NEL1TuBFofnHwuJrzQDtXDZdqsyjzxPdc8YBnNPuQpPOTIuIQu
# ft7wn7I6e+7DEn1Lyv72U4R2Wk829UreQElUzCYC+LQHrnOln1i6aHfZqTotApeM
# ccCzicURBQ==
# SIG # End signature block
