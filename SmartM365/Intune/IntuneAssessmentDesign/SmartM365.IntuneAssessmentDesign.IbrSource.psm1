#Requires -Version 7.5
<#
.SYNOPSIS
    Optional: converts a backup of Smart Intune Backup & Recovery into a collection of this tool.

.DESCRIPTION
    Works offline, on a folder or an encrypted archive (.ibrenc) of backup format 1 to 3. The backup
    is only read, and its file of secrets is never opened. An archive is opened in memory: no plaintext
    file is written. The tool works without this file.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>
Set-StrictMode -Version Latest
foreach ($name in 'Core', 'Catalog', 'Protection', 'Config', 'Collect') { Import-Module (Join-Path $PSScriptRoot "SmartM365.IntuneAssessmentDesign.$name.psm1") -Scope Local }

$script:IadBackupMagic = 'IBRENC01'
$script:IadBackupNewestSchema = 3

function Test-IadBackupPath {
    <#
    .SYNOPSIS
        Is it a backup of the other tool? Only the name and the names of the properties are read.
    #>
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][string]$Path)
    if (Test-Path -LiteralPath $Path -PathType Leaf) { return $Path.EndsWith('.ibrenc', [StringComparison]::OrdinalIgnoreCase) }
    $file = Join-Path $Path 'manifest.json'
    if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { return $false }
    try { return $null -ne (Read-IadJsonFile -Path $file).PSObject.Properties['backupSchemaVersion'] } catch { return $false }
}

function Read-IadBackupHeader {
    # Public header of an encrypted backup: which key opens it.
    param([Parameter(Mandatory = $true)][string]$Path)
    return (Read-IadArchiveHeader -Path $Path -Magic $script:IadBackupMagic)
}

function Get-IadBackupTenant {
    # The backup does not say if its tenant is a production tenant: only a profile of this tool does.
    param([Parameter(Mandatory = $true)]$Manifest)
    $id = Get-IadPropertyText -InputObject $Manifest -Path 'tenantId'
    $known = @(if ($id -and (Test-Path -LiteralPath (Get-IadConfigPath))) { foreach ($entry in (Get-IadConfiguration).tenants.PSObject.Properties) { $candidate = Get-IadTenantProfile -Name $entry.Name; if ($candidate.TenantId -eq $id) { $candidate } } })
    $strict = @($known | Where-Object { $_.Environment -ne 'Test' -or $_.RequireEncryption })
    $environment = if ($known.Count -eq 0) { 'Unknown' } elseif (@($known | Where-Object Environment -NE 'Test').Count -gt 0) { 'Production' } else { 'Test' }
    $name = Get-IadPropertyText -InputObject $Manifest -Path 'tenantDisplayName'
    if (-not $name) { $name = if ($known.Count -gt 0) { $known[0].Name } else { 'Unknown' } }
    return [pscustomobject]@{ Tenant = [pscustomobject]@{ id = $id; displayName = $name; environment = $environment }; Strict = ($known.Count -eq 0 -or $strict.Count -gt 0) }
}

function Read-IadBackupObject {
    # One object of the backup, in the shape of a collection. Throws a short cause, without any value.
    param([Parameter(Mandatory = $true)]$Content, [Parameter(Mandatory = $true)][string]$File, [Parameter(Mandatory = $true)]$Type, [Parameter(Mandatory = $true)][Collections.Generic.HashSet[string]]$Trusted)
    if (-not $Trusted.Contains($File)) { throw 'file missing or changed' }
    $envelope = Read-IadContentJson -Content $Content -RelativePath $File
    $object = Get-IadObjectPropertyOrDefault -Object $envelope -Name 'object' -Default $null
    $id = Get-IadPropertyText -InputObject $envelope -Path 'ibr.sourceId'
    if ($null -eq $object -or -not $id -or (Get-IadPropertyText -InputObject $envelope -Path 'ibr.typeKey') -cne $Type.key) { throw 'not the expected object' }
    if (-not (Get-IadPropertyText -InputObject $object -Path 'id')) { $object | Add-Member -NotePropertyName id -NotePropertyValue $id -Force }
    if ((Get-IadPropertyText -InputObject $object -Path 'id') -cne $id) { throw 'not the expected id' }
    $assignments = Get-IadPropertyText -InputObject $envelope -Path 'ibr.assignmentsFile'
    if ($assignments) {
        $path = $File.Substring(0, $File.LastIndexOf('/') + 1) + $assignments
        if (-not $Trusted.Contains($path)) { throw 'assignments missing or changed' }
        $list = Read-IadContentJson -Content $Content -RelativePath $path
        if ((Get-IadPropertyText -InputObject $list -Path 'sourceId') -cne $id -or $null -eq $list.PSObject.Properties['assignments']) { throw 'not the expected assignments' }
        $object | Add-Member -NotePropertyName assignments -NotePropertyValue @($list.assignments | Where-Object { $null -ne $_ }) -Force
    }
    elseif ('assignments' -in $Type.requiredLists) { throw 'assignments missing' }
    if (-not (Get-IadPropertyText -InputObject $object -Path '@odata.type')) {
        $kind = Get-IadPropertyText -InputObject $envelope -Path 'ibr.odataType'
        if (-not $kind) { $kind = [string]($Type.endpoints | Where-Object path -EQ (Get-IadPropertyText -InputObject $envelope -Path 'ibr.endpoint') | ForEach-Object { Get-IadObjectPropertyOrDefault -Object $_ -Name 'odataType' -Default '' } | Select-Object -First 1) }
        if ($kind) { $object | Add-Member -NotePropertyName '@odata.type' -NotePropertyValue $kind -Force }
    }
    return $object
}

function ConvertTo-IadBackupType {
    # State and objects of one type of the backup.
    param([Parameter(Mandatory = $true)]$Type, [AllowNull()]$Result, [Parameter(Mandatory = $true)]$Content, [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$File, [Parameter(Mandatory = $true)]$Trusted)
    if ($null -eq $Result) { return [pscustomobject]@{ key = $Type.key; state = 'NotInSource'; reason = 'not in the backup'; objects = @() } }
    $objects = [Collections.Generic.List[object]]::new()
    $damaged = 0
    foreach ($name in $File) {
        try { $objects.Add((Read-IadBackupObject -Content $Content -File $name -Type $Type -Trusted $Trusted)) }
        catch { $damaged++; Write-IadLog -Level WARN ('{0}: one object of the backup is not used: {1}' -f $Type.key, $_.Exception.Message) }
    }
    $status = Get-IadPropertyText -InputObject $Result -Path 'status'
    $declared = 0
    $counted = [int]::TryParse((Get-IadPropertyText -InputObject $Result -Path 'count'), [ref]$declared) -and $declared -eq $objects.Count + $damaged
    $reasons = @(
        if ($status -cne 'Exported') { 'the backup did not read this type completely' }
        if ($damaged -gt 0) { "$damaged object(s) of the backup are damaged" }
        elseif (-not $counted) { 'the number of objects is not the one of the backup' })
    $state = if ($reasons.Count -gt 0) { 'Failed' } elseif ($objects.Count -gt 0) { 'Read' } else { 'Empty' }
    return [pscustomobject]@{ key = $Type.key; state = $state; reason = ($reasons -join '; '); objects = $objects.ToArray() }
}

function Read-IadBackupSource {
    <#
    .SYNOPSIS
        Reads a backup. Returns the source of New-IadCollection, and Strict: the result must be encrypted.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    if (-not (Test-Path -LiteralPath $Path)) { throw (New-IadException -ExitCode 4 -Message "Backup not found: $Path") }
    $full = (Resolve-Path -LiteralPath $Path).ProviderPath
    if ($full.TrimEnd('\').EndsWith('.partial', [StringComparison]::OrdinalIgnoreCase)) { throw (New-IadException -ExitCode 4 -Message 'This backup was interrupted: use a complete one.') }
    $content = if (Test-Path -LiteralPath $full -PathType Leaf) { Open-IadArchiveContent -Path $full -Protection $Protection -Magic $script:IadBackupMagic } else { Get-IadFolderContent -Path $full }
    try {
        if ($null -eq (Get-IadContentFile -Content $content -RelativePath 'manifest.json')) { throw (New-IadException -ExitCode 4 -Message 'This is not a backup: manifest.json is missing.') }
        try { $manifest = Read-IadContentJson -Content $content -RelativePath 'manifest.json' } catch { throw (New-IadException -ExitCode 4 -Message 'The manifest of the backup is damaged.') }
        $schema = 0
        if (-not [int]::TryParse((Get-IadPropertyText -InputObject $manifest -Path 'backupSchemaVersion'), [ref]$schema) -or $schema -lt 1) { throw (New-IadException -ExitCode 4 -Message 'This is not a backup of Smart Intune Backup & Recovery.') }
        if ($schema -gt $script:IadBackupNewestSchema) { throw (New-IadException -ExitCode 4 -Message "The backup uses format $schema, unknown to this tool (up to $($script:IadBackupNewestSchema)): update the tool.") }
        foreach ($name in 'createdUtc', 'types', 'files') { if ($null -eq (Get-IadObjectPropertyOrDefault -Object $manifest -Name $name -Default $null)) { throw (New-IadException -ExitCode 4 -Message "The manifest of the backup is damaged: '$name' is missing.") } }

        $catalog = Get-IadCatalog
        # Only the files that are needed are opened: never the file of secrets, nor the copies of the contents.
        $wanted = [ordered]@{}
        foreach ($file in @($manifest.files)) { $name = (Get-IadPropertyText -InputObject $file -Path 'path').Replace('\', '/'); if ($name -eq 'references.json' -or ($name -cmatch '^(\w+)/[^/]+\.json$' -and $Matches[1] -cin $catalog.types.key)) { $wanted[$name] = Get-IadPropertyText -InputObject $file -Path 'sha256' } }
        $hashes = Get-IadContentSha256 -Content $content -RelativePath ([string[]]@($wanted.Keys)) -KeepJson
        $trusted = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($name in $wanted.Keys) { if ($hashes.ContainsKey($name) -and $hashes[$name] -and $hashes[$name] -eq $wanted[$name]) { [void]$trusted.Add($name) } }
        $types = foreach ($type in $catalog.types) {
            $result = @($manifest.types | Where-Object { (Get-IadPropertyText -InputObject $_ -Path 'key') -ceq $type.key }) | Select-Object -First 1
            ConvertTo-IadBackupType -Type $type -Result $result -Content $content -Trusted $trusted -File ([string[]]@($wanted.Keys | Where-Object { $_.StartsWith($type.key + '/', [StringComparison]::Ordinal) -and $_ -notlike '*.assignments.json' }))
        }
        $others = @(Get-IadObjectPropertyOrDefault -Object $manifest -Name 'unclassified' -Default @()).Count
        if ($others -gt 0) { Write-IadLog -Level WARN "$others object(s) of the backup have no type: they are not used." }
        $groups = @(if ($trusted.Contains('references.json')) {
                $list = Get-IadObjectPropertyOrDefault -Object (Read-IadContentJson -Content $content -RelativePath 'references.json') -Name 'Group' -Default $null
                if ($null -ne $list) { foreach ($entry in $list.PSObject.Properties) { if ((Get-IadPropertyText -InputObject $entry.Value -Path 'resolved') -eq 'True') { [ordered]@{ id = $entry.Name; displayName = (Get-IadPropertyText -InputObject $entry.Value -Path 'displayName'); membershipRule = (Get-IadPropertyText -InputObject $entry.Value -Path 'membershipRule') } } } }
            }
            else { Write-IadLog -Level WARN 'The names of the groups are not usable in this backup.' })
        $version = Get-IadPropertyText -InputObject $manifest -Path 'toolVersion'
        $owner = Get-IadBackupTenant -Manifest $manifest
        return [pscustomobject]@{
            Strict = $owner.Strict
            Source = [pscustomobject]@{
                createdAt = (Get-IadPropertyText -InputObject $manifest -Path 'createdUtc'); fictitious = $false; tenant = $owner.Tenant; groups = $groups; types = @($types)
                importedFrom = ('Smart Intune Backup & Recovery ' + $(if ($version -match '^\d+(\.\d+){1,3}$') { $version })).Trim()
            }
        }
    }
    finally { Close-IadCollectionContent -Content $content }
}

function Import-IadBackup {
    <#
    .SYNOPSIS
        Converts a backup and writes the collection. An encrypted backup always gives an encrypted collection.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection, [Parameter(Mandatory = $true)][string]$DataRoot)
    $read = Read-IadBackupSource -Path $Path -Protection $Protection
    if ($null -eq $Protection -and $read.Strict) { throw (New-IadException -ExitCode 5 -Message 'The collection of this backup must be encrypted, because no Test profile of this tool names its tenant: give a password (-ArchivePassword) or a certificate (-CertificateThumbprint).') }
    $target = Join-Path $DataRoot ('Collections\{0}-backup-{1:yyyyMMdd-HHmmss}{2}' -f (Get-IadSafeFileName -Name $read.Source.tenant.displayName), (Get-Date), $(if ($null -ne $Protection) { '.iadenc' } else { '' }))
    [void][IO.Directory]::CreateDirectory((Split-Path $target -Parent))
    [void](New-IadCollection -Source $read.Source -Path $target -Protection $Protection)
    foreach ($type in $read.Source.types) { if ($type.state -eq 'Failed') { Write-IadLog -Level WARN ('{0}: {1}' -f $type.key, $type.reason) } }
    Write-IadLog ('Collection written: {0}. {1} types of this tool are not in the backup.' -f $target, @($read.Source.types | Where-Object state -EQ 'NotInSource').Count)
    return [pscustomobject]@{ Path = $target; NotRead = @($read.Source.types | Where-Object state -EQ 'Failed').Count }
}

Export-ModuleMember -Function 'Test-IadBackupPath', 'Read-IadBackupHeader', 'Read-IadBackupSource', 'Import-IadBackup'
