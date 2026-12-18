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
    recorded and the backup status becomes Incomplete. Objects of a shared endpoint that no
    catalog type claims are exported under _Unclassified instead of being dropped.

.VERSION
    0.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Catalog.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Graph.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1') -Scope Local

$script:IbrManifestName = 'manifest.json'
$script:IbrReferencesName = 'references.json'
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
        warnings                 = 0
        itemsWithSecretsNotExported = 0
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
            secretsNotExported   = @($Item.Meta.secretsNotExported)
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
        [datetime]$Timestamp = [datetime]::UtcNow
    )

    $tool = Get-IbrToolInfo
    $stamp = $Timestamp.ToUniversalTime().ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture)
    $tenantFolder = Join-Path $BackupRoot (Get-IbrSafeFileName -Name $TenantId -MaxLength 120)
    $finalName = $stamp
    $suffix = 2
    while ((Test-Path -LiteralPath (Join-Path $tenantFolder $finalName)) -or (Test-Path -LiteralPath (Join-Path $tenantFolder ($finalName + '.partial')))) { $finalName = '{0}-{1}' -f $stamp, $suffix; $suffix++ }
    $workFolder = Join-Path $tenantFolder ($finalName + '.partial')
    $finalFolder = Join-Path $tenantFolder $finalName
    [IO.Directory]::CreateDirectory($workFolder) | Out-Null
    Write-IbrLog ("Backup started. Tenant={0}; Types={1}; Folder={2}" -f $TenantId, $Types.Count, $finalFolder)

    $results = [ordered]@{}
    foreach ($type in $Types) { $results[[string]$type.key] = New-IbrTypeResult -Type $type }
    $usedNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $names = @{}
    $allReferences = [Collections.Generic.List[object]]::new()
    $unclassified = [Collections.Generic.List[object]]::new()
    $globalWarnings = [Collections.Generic.List[string]]::new()

    foreach ($group in @(Get-IbrEndpointGroup -Catalog $Catalog -SelectedTypes $Types)) {
        Write-IbrLog ("Reading {0} ({1})" -f $group.Path, (($group.Selected | ForEach-Object key) -join ', '))
        try {
            $listItems = @(Get-IbrGraphCollection -Uri $group.Path -Api $group.Api -Step ('List ' + $group.Path))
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

        foreach ($listItem in $listItems) {
            $claims = @($group.Types | Where-Object { Test-IbrPartitionMatch -Type $_ -Item $listItem })
            $itemId = Get-IbrPropertyText -InputObject $listItem -Path 'id'
            if ($claims.Count -ne 1) {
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
            $result = $results[[string]$type.key]
            $exclusion = Get-IbrExclusionReason -Type $type -Item $listItem
            if ($exclusion) {
                $result.excluded++
                $result.excludedItems.Add([pscustomobject][ordered]@{ id = $itemId; displayName = (Get-IbrObjectDisplayName $listItem); reason = $exclusion })
                continue
            }

            try {
                $item = Export-IbrItem -Type $type -ListItem $listItem -EndpointPath $group.Path
                $folder = Join-Path $workFolder $type.key
                $baseName = Get-IbrUniqueItemBaseName -Folder $folder -DisplayName $item.DisplayName -Id $item.SourceId -MaxLength $MaxFileNameLength -Used $usedNames
                Save-IbrExportItem -Item $item -Folder $folder -BaseName $baseName -EndpointPath $group.Path -WriteContentFiles $WriteContentFiles
                $result.count++
                if ($item.Meta.warnings.Count -gt 0) { $result.warnings += $item.Meta.warnings.Count }
                if ($item.Meta.secretsNotExported.Count -gt 0) { $result.itemsWithSecretsNotExported++ }
                $names['{0}|{1}' -f $type.referenceKind, $item.SourceId] = $item.DisplayName
                foreach ($reference in $item.Meta.references) { $allReferences.Add($reference) }
            }
            catch {
                $message = $_.Exception.Message
                Write-IbrLog ("[{0}] Object {1} failed: {2}" -f $type.key, $itemId, $message) -Level ERROR
                $result.failed++
                $result.failedItems.Add([pscustomobject][ordered]@{ id = $itemId; displayName = (Get-IbrObjectDisplayName $listItem); error = $message })
            }
        }
    }

    foreach ($result in $results.Values) {
        if ($result.status -ne 'Failed' -and $result.failed -gt 0) { $result.status = 'Partial' }
        Write-IbrLog ("{0}: {1}, exported={2}, excluded={3}, failed={4}, warnings={5}" -f $result.key, $result.status, $result.count, $result.excluded, $result.failed, $result.warnings)
    }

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

    $failedTypes = @($results.Values | Where-Object { $_.status -ne 'Exported' }).Count
    $warningCount = @($results.Values | Measure-Object -Property warnings -Sum).Sum + $globalWarnings.Count + $unclassified.Count
    $status = if ($failedTypes -gt 0 -or $groupResolution -eq 'Failed') { 'Incomplete' } elseif ($warningCount -gt 0) { 'CompletedWithWarnings' } else { 'Complete' }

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
        account             = $Identity
        status              = $status
        groupResolution     = $groupResolution
        secretsIncluded     = $false
        encryption          = $null
        warnings            = @($globalWarnings)
        types               = @($results.Values)
        unclassified        = @($unclassified)
        files               = @($files)
    }
    Save-IbrJsonFile -Path (Join-Path $workFolder $script:IbrManifestName) -InputObject $manifest -Confirm:$false
    Move-Item -LiteralPath $workFolder -Destination $finalFolder
    Write-IbrLog ("Backup finished. Status={0}; Objects={1}; Files={2}; Folder={3}" -f $status, (@($results.Values | Measure-Object -Property count -Sum).Sum), $files.Count, $finalFolder)
    return [pscustomobject]@{ Path = $finalFolder; Status = $status; Manifest = $manifest }
}

#endregion

#region Integrity

function Test-IbrBackupIntegrity {
    <#
    .SYNOPSIS
        Checks a backup folder: manifest schema version, presence and SHA256 of every listed
        file, and files that are not listed. Returns Valid, Errors and Warnings.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)

    $errors = [Collections.Generic.List[string]]::new()
    $warnings = [Collections.Generic.List[string]]::new()
    $manifestPath = Join-Path $Path $script:IbrManifestName
    $manifest = $null
    if ($Path.EndsWith('.partial')) { $errors.Add('This backup was interrupted (.partial folder) and must not be used.') }
    if (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) { $errors.Add('manifest.json is missing.') }
    else {
        try { $manifest = Read-IbrJsonFile -Path $manifestPath } catch { $errors.Add($_.Exception.Message) }
    }
    if ($null -ne $manifest) {
        $supported = (Get-IbrToolInfo).BackupSchemaVersion
        $version = [int](Get-IbrPropertyText $manifest 'backupSchemaVersion')
        if ($version -gt $supported) { $errors.Add("Backup schema version $version is newer than the supported version $supported. Use a newer version of the tool.") }
        elseif ($version -lt 1) { $errors.Add('Backup schema version is missing or invalid.') }

        $listed = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($file in @($manifest.files)) {
            $relative = [string]$file.path
            [void]$listed.Add($relative)
            $full = Join-Path $Path $relative
            if (-not (Test-IbrPathInside -Path $full -Parent $Path)) { $errors.Add("Listed file is outside the backup folder: $relative"); continue }
            if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { $errors.Add("Missing file: $relative"); continue }
            if ((Get-IbrFileSha256 -Path $full) -ne ([string]$file.sha256).ToUpperInvariant()) { $errors.Add("Hash mismatch: $relative") }
        }
        foreach ($file in @(Get-ChildItem -LiteralPath $Path -File -Recurse)) {
            $relative = Get-IbrRelativePath -Root $Path -Path $file.FullName
            if ($relative -ne $script:IbrManifestName -and -not $listed.Contains($relative)) { $warnings.Add("File not listed in the manifest: $relative") }
        }
        if ([string]$manifest.status -eq 'Incomplete') { $warnings.Add('The backup status is Incomplete: some types or names were not exported (see manifest).') }
    }
    return [pscustomobject]@{ Valid = ($errors.Count -eq 0); Errors = @($errors); Warnings = @($warnings); Manifest = $manifest }
}

#endregion

Export-ModuleMember -Function @('Invoke-IbrBackup', 'Test-IbrBackupIntegrity', 'Resolve-IbrGroupName', 'Save-IbrExportItem')
