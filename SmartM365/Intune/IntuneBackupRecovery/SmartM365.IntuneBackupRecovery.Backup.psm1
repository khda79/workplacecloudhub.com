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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCAgAc2aICH6hR4u
# +Buk+rCXHVK8WaSAwINUY33sLZhFk6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIAhjdY4ZU8OUBl2mIPIxg538woHxRkydxvgUZ6N4XuPWMA0GCSqG
# SIb3DQEBAQUABIIBgHnP2ESg4Ktnb+3sl/HmnEtPEytZvbcn+NsoDJ4zp9IXBj8A
# 1bJuencB5ZwWRiORqRTzKJE+HAhZ13/GPfLcfZfk/OWtERfsaFs9+a5/0UsaAMpl
# SVescTTkztGcUZp6PtcHWmmbrnSySglV1oIbmLUdAdtCuABKF9fAr03pLMBccJZW
# FAbSQz/4C4d/CFsWd+uhiPdCoYTThdTSasq/r0ctcAVhYX7iKg9NJh4DNTTD2X6F
# jFxj8v4/3x+TOBJqTd19K8NEdwvfH3+a22jyQs1XJdV8mDi6all6nM5gsj3bomI0
# iZGLN1J1NI1mK5OFEYalF3it5F2OkYwAxhzFjEhJFAjKFo3ejMfZrmVuo9IG2EEY
# SHjTEQtn4jYlfPj5ri9qNXGL8xvJWUszdMho4A+vJOlRg4O7rn6QS88sMduIEUGZ
# Qwk5SIHmhWEMqZO1RXj6vuBXMFPstbVbveIT7ZicRf74fOECVODYEJ+xtOpUEKGX
# xjub89AHzlSMgBHhEaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMTgwOTIx
# MzdaMC8GCSqGSIb3DQEJBDEiBCC657VHGX6QGfLHfSrCkjsSFOqfpG9cz7nPamv8
# DVequDANBgkqhkiG9w0BAQEFAASCAgBR/B37GSAzYpJKdkJHDx0T8bE4p3T5N2ru
# FmkLgddsA46LyWxdGJlXDvD9Ql/Wo1XZqOobi3n4nUWRs8N3WRDtC5Mxe91ziR2S
# m8vB8nDw+BE4wTQ8zIeXKLMEvCVCsVfj7o5JMAYkal++6xR19gJkza5FMK1bMBVu
# iRJb6IopERolbNkz4mwa2cZaypf5ENHyAatdftCtGrl08uZP6MTeZskPcIsESA7R
# N4JKt6+uA66lOxxUERNj7GOV8GYXCAr8GAp9IKDNl4vzFPb0ae2z8x2Vu6pOB8+t
# +gpRaAEy41Ev0gOO6I8k9/xbJl60e1EPRGQ6HbEqId4VESG7ukoDeyM+GpC0l8FK
# WTg+Q0PwOzt26Pcf1iTrlxluC5pPtyXXGmzId0Xbt2XtBarfy9THGXUlp1dFAb4e
# fu+ro/oFLjjdDNp81+zZ1DbSy/cJIn6ii2M4Na2Y50laENJV3D0nhf7FTk5qGuf3
# t2pZTRPamuFPQJyxHMkDkK4xEz3Iut7QZ2B3sCmhSGxpH3r2pW/kkq1IvvZ42mY4
# I1MQS7SVKibX8dPKWmaM5FfFXQzWt7WhKHVCEmOy++1maBCCTCCOeIOgljpVr8xj
# 1ONN2IkLFOaAsYQcZBap0a2uPQFbAx+PWlHUww3oTRN4/dI6xAt5tJ5oI1sdRda6
# 8iFkERFdiw==
# SIG # End signature block
