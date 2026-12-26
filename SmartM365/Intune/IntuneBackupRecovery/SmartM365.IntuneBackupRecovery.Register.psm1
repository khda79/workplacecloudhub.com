#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - portable restore register.

.DESCRIPTION
    The restore journals of a computer say which objects the restores created in a tenant. The
    register carries that knowledge to another computer or another Windows account, so that a next
    restore does not create the same objects again:
      - Export-IbrRestoreRegister writes one file (.ibrreg) for one target tenant, from the restore
        runs of this computer and from the registers already imported;
      - Import-IbrRestoreRegister checks the file and keeps it with the runs of the same tenant. The
        reference map and the backup then read it like the journals (Read-IbrJournalCreateEvidence).

    The file is an archive of the Protection module, always with a password (AES-256-GCM): it cannot be
    read nor changed without it. A certificate is refused: its public key is enough to write a false one.
    It holds types, ids, names, dates and outcomes; no setting value, no assignment and no secret.
    A register never resumes nor rolls back a run: that needs the run folder.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
foreach ($module in @('Core', 'Catalog', 'Seal', 'Mapping', 'Protection')) { Import-Module (Join-Path -Path $PSScriptRoot -ChildPath ('SmartM365.IntuneBackupRecovery.{0}.psm1' -f $module)) -Scope Local }

$script:IbrRegisterKind = 'IBR-RESTORE-REGISTER'
$script:IbrRegisterSchema = 1
$script:IbrRegisterFile = 'register.json'
$script:IbrRegisterExtension = '.ibrreg'
$script:IbrRegisterMaxSize = 64MB

function Assert-IbrRegisterTenant {
    param([Parameter(Mandatory = $true)][string]$TenantId)
    if ($TenantId -notmatch '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$') { throw ("A register is for one tenant id (GUID); '{0}' is not one." -f $TenantId) }
}

function Get-IbrRegisterText {
    # Text of a field of the file, refused when it has not the expected form.
    param([AllowNull()]$Object, [Parameter(Mandatory = $true)][string]$Name, [string]$Pattern = '', [int]$MaxLength = 2000)
    $property = if ($null -ne $Object) { $Object.PSObject.Properties[$Name] } else { $null }
    $value = if ($null -ne $property) { [string]$property.Value } else { '' }
    if ($value.Length -gt $MaxLength -or ($Pattern -and $value -cnotmatch $Pattern) -or $value -match '[\x00-\x1F]') { throw ("The register is refused: the field '{0}' has an unexpected value." -f $Name) }
    return $value
}

function ConvertTo-IbrRegisterRecord {
    <#
    .SYNOPSIS
        Runs of a register, rebuilt field by field: every type, address, id, date and state is checked, and
        anything else is dropped.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Run, [Parameter(Mandatory = $true)][psobject]$Catalog)
    $date = '^(\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(\.\d+)?Z)?$'
    $guid = '^([0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12})?$'
    $types = @{}
    foreach ($type in $Catalog.types) { $types[[string]$type.key] = $type }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $Run) {
        $runId = Get-IbrRegisterText $entry 'runId' '^[A-Za-z0-9_-]{1,100}$'
        if (-not $seen.Add($runId)) { throw ('The register is refused: the run {0} is in it twice.' -f $runId) }
        $items = foreach ($item in @($entry.items | Where-Object { $null -ne $_ })) {
            $key = Get-IbrRegisterText $item 'key' '^[A-Za-z0-9]+\|[A-Za-z0-9_.\-]+$'
            $typeKey = $key.Split('|', 2)[0]
            if (-not $types.ContainsKey($typeKey)) { throw ("The register is refused: this version does not know the type '{0}'." -f $typeKey) }
            $state = Get-IbrRegisterText $item 'state' '^(Created|Unknown|Untrusted)$'
            $endpoint = Get-IbrRegisterText $item 'endpoint'
            # The address and the id are used in a request: only an address of the catalog.
            if ($endpoint) { Assert-IbrTypeEndpoint -Type $types[$typeKey] -Endpoint $endpoint }
            [pscustomobject][ordered]@{
                key = $key; state = $state; message = Get-IbrRegisterText $item 'message' -MaxLength 20000
                seq = [int](Get-IbrRegisterText $item 'seq' '^\d{1,9}$')
                targetId = Get-IbrRegisterText $item 'targetId' $(if ($state -eq 'Created') { '^[A-Za-z0-9_.\-]+$' } else { '^$' })
                displayName = Get-IbrRegisterText $item 'displayName'
                rollback = Get-IbrRegisterText $item 'rollback' $(if ($state -eq 'Created') { '^(None|Deleted|Failed|Unknown)$' } else { '^$' })
                createdUtc = Get-IbrRegisterText $item 'createdUtc' $date
                copySuffix = Get-IbrRegisterText $item 'copySuffix'
                endpoint = $endpoint
            }
        }
        [pscustomobject][ordered]@{
            runId = $runId; sourceTenantId = Get-IbrRegisterText $entry 'sourceTenantId' $guid; copy = (Get-IbrRegisterText $entry 'copy' '^(True|False)$') -eq 'True'
            stateUtc = Get-IbrRegisterText $entry 'stateUtc' $date; items = @($items)
        }
    }
}

function Export-IbrRestoreRegister {
    <#
    .SYNOPSIS
        Writes the register of one target tenant into a new file protected by a password. A run that is
        damaged or that changed after the tool wrote it is exported as not trusted: the other computer then
        never creates its objects again before a check. Returns Path, Runs, Objects and Problems.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][string]$RunRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][psobject]$Protection
    )
    Assert-IbrRegisterTenant -TenantId $TenantId
    if ($Protection.Kind -ne 'Password') { throw 'A register is always protected by a password.' }
    if (-not $Path.EndsWith($script:IbrRegisterExtension, [StringComparison]::OrdinalIgnoreCase)) { $Path += $script:IbrRegisterExtension }
    if (Test-Path -LiteralPath $Path) { throw ('The file {0} already exists: choose another name.' -f $Path) }
    $records = [Collections.Generic.List[object]]::new()
    [void](Read-IbrJournalCreateEvidence -RunRoot $RunRoot -TargetTenantId $TenantId -IncludeCopy -RecordSink $records)
    $kept = @($records | Where-Object { @($_.items).Count -gt 0 })
    if ($kept.Count -eq 0) { throw ('No restore of this computer created an object in tenant {0}: there is nothing to export.' -f $TenantId) }
    if (-not $PSCmdlet.ShouldProcess($Path, 'Write the restore register')) { return $null }
    $register = [pscustomobject][ordered]@{
        kind = $script:IbrRegisterKind; schema = $script:IbrRegisterSchema; registerId = [guid]::NewGuid().ToString(); toolVersion = (Get-IbrToolInfo).ToolVersion
        createdUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture); targetTenantId = $TenantId; runs = $kept
    }
    $work = Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IBR-Register-' + [guid]::NewGuid().ToString('N'))
    try {
        Save-IbrJsonFile -Path (Join-Path $work $script:IbrRegisterFile) -InputObject $register -Confirm:$false
        [void](Protect-IbrBackupFolder -Path $work -Protection $Protection -DestinationPath $Path -Metadata @{ kind = $script:IbrRegisterKind } -Confirm:$false)
    }
    finally { Remove-IbrPlainFolder -Path $work }
    $items = @($kept | ForEach-Object { $_.items })
    return [pscustomobject]@{ Path = $Path; Runs = $kept.Count; Objects = @($items | Where-Object state -eq 'Created').Count; Problems = @($items | Where-Object state -ne 'Created').Count }
}

function Import-IbrRestoreRegister {
    <#
    .SYNOPSIS
        Checks a register and keeps it with the restore runs of its tenant, sealed for this Windows account.
        Refused: wrong password, changed or damaged file, another tenant, a type or an address that is not in
        the catalog. Writes nothing to the tenant. Returns Path, Runs, Objects and Problems.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$RunRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $true)][psobject]$Catalog,
        [Parameter(Mandatory = $true)][psobject]$Protection
    )
    Assert-IbrRegisterTenant -TenantId $TenantId
    $header = Read-IbrArchiveHeader -Path $Path
    if ([string]$header.protection.kind -ne 'Password' -or [string](Get-IbrRegisterText $header.metadata 'kind') -ne $script:IbrRegisterKind) { throw 'This file is not a restore register protected by a password.' }
    $content = Open-IbrArchiveContent -Path $Path -Protection $Protection
    if ($null -eq $content) { throw 'The register is too large.' }
    try {
        if (-not $content.Files.ContainsKey($script:IbrRegisterFile) -or $content.Sizes[$script:IbrRegisterFile] -gt $script:IbrRegisterMaxSize) { throw 'This file holds no usable restore register.' }
        $reader = [IO.StreamReader]::new($content.Files[$script:IbrRegisterFile].Open(), [Text.Encoding]::UTF8)
        try { $document = ConvertFrom-IbrJson -Json $reader.ReadToEnd() } finally { $reader.Dispose() }
    }
    finally { Close-IbrBackupContent -Content $content }
    [void](Get-IbrRegisterText $document 'kind' ('^{0}$' -f $script:IbrRegisterKind))
    if ([int](Get-IbrRegisterText $document 'schema' '^\d{1,4}$') -gt $script:IbrRegisterSchema) { throw 'The register was made by a later version: update the application on this computer.' }
    $registerTenant = Get-IbrRegisterText $document 'targetTenantId'
    if ($registerTenant -ne $TenantId) { throw ('The register is for tenant {0}, not for tenant {1}. Nothing was imported.' -f $registerTenant, $TenantId) }
    $registerId = Get-IbrRegisterText $document 'registerId' '^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$'
    $runs = @(ConvertTo-IbrRegisterRecord -Run @($document.runs | Where-Object { $null -ne $_ }) -Catalog $Catalog)
    $clean = ConvertTo-IbrJson -Compress -InputObject ([pscustomobject][ordered]@{ registerId = $registerId; createdUtc = Get-IbrRegisterText $document 'createdUtc' '^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ$'; targetTenantId = $TenantId; runs = $runs })
    $seal = Protect-IbrSealedText -Name ('register|{0}|{1}' -f $TenantId.ToLowerInvariant(), $registerId) -Text $clean
    $target = Join-Path (Get-IbrImportedRegisterFolder -RunRoot $RunRoot -TargetTenantId $TenantId) ('{0}.{1}.json' -f $registerId, $seal.KeyId)
    if (-not $PSCmdlet.ShouldProcess($target, 'Import the restore register')) { return $null }
    Save-IbrJsonFile -Path $target -Confirm:$false -InputObject ([pscustomobject][ordered]@{
            registerId = $registerId; importedUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture); keyId = $seal.KeyId; seal = $seal.Seal; register = $clean
        })
    $items = @($runs | ForEach-Object { $_.items })
    return [pscustomobject]@{ Path = $target; Runs = $runs.Count; Objects = @($items | Where-Object state -eq 'Created').Count; Problems = @($items | Where-Object state -ne 'Created').Count }
}

Export-ModuleMember -Function @('Export-IbrRestoreRegister', 'Import-IbrRestoreRegister')
