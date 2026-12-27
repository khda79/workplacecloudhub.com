#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - original files of the line-of-business apps (MSI, MSIX, APPX).

.DESCRIPTION
    These apps are published from their original file. The Intune portal encrypts that file with a key
    it does not keep readable, so the published content can never be compared byte for byte. The file is
    recognized by what it says about itself and by its exact size:

    - MSI: product code, product version, and upgrade code when Intune returns it.
    - MSIX, APPX and their bundles: identity name, publisher, version, architecture, bundle or not.

    This module reads that identity, and gives an original file the same shape as an open .intunewin
    package, encrypted in memory while it is read, with a new key each time. Nothing is written to the
    disk. An installer is only read, never run.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:IbrInstallerExtensions = @{ Msi = @('.msi'); Msix = @('.msix', '.appx', '.msixbundle', '.appxbundle') }

class IbrEncryptedReader {
    # Content as Intune wants it, made while it is read: HMAC (32 bytes), initialization vector (16 bytes), AES-256-CBC data.
    hidden [byte[]]$Prefix
    hidden [int]$Offset = 0
    hidden [Security.Cryptography.CryptoStream]$Data
    hidden [Security.Cryptography.ICryptoTransform]$Transform
    hidden [Security.Cryptography.Aes]$Aes

    IbrEncryptedReader([IO.Stream]$Source, [byte[]]$Key, [byte[]]$Vector, [byte[]]$Mac) {
        $Source.Position = 0
        $this.Prefix = [byte[]]($Mac + $Vector)
        $this.Aes = [Security.Cryptography.Aes]::Create()
        $this.Aes.Mode = [Security.Cryptography.CipherMode]::CBC
        $this.Aes.Padding = [Security.Cryptography.PaddingMode]::PKCS7
        $this.Transform = $this.Aes.CreateEncryptor($Key, $Vector)
        # The source stays open: it belongs to the package.
        $this.Data = [Security.Cryptography.CryptoStream]::new($Source, $this.Transform, [Security.Cryptography.CryptoStreamMode]::Read, $true)
    }

    [int] Read([byte[]]$Buffer, [int]$Start, [int]$Count) {
        if ($this.Offset -lt $this.Prefix.Length) {
            $size = [Math]::Min($Count, $this.Prefix.Length - $this.Offset)
            [Array]::Copy($this.Prefix, $this.Offset, $Buffer, $Start, $size)
            $this.Offset += $size
            return $size
        }
        return $this.Data.Read($Buffer, $Start, $Count)
    }

    [void] Dispose() { $this.Data.Dispose(); $this.Transform.Dispose(); $this.Aes.Dispose() }
}

function Get-IbrInstallerKind {
    # Msi, Msix or nothing, from the extension of a file.
    param([AllowEmptyString()][string]$Path)
    $extension = [IO.Path]::GetExtension($Path)
    foreach ($kind in $script:IbrInstallerExtensions.Keys) { if ($extension -in $script:IbrInstallerExtensions[$kind]) { return $kind } }
}

function Get-IbrPublisherHash {
    # Publisher id of Windows (the end of a package family name): 13 characters.
    param([Parameter(Mandatory = $true)][string]$Publisher)
    $bytes = [Security.Cryptography.SHA256]::HashData([Text.Encoding]::Unicode.GetBytes($Publisher))
    $bits = -join @($bytes[0..7] | ForEach-Object { [Convert]::ToString($_, 2).PadLeft(8, '0') }) + '0'
    return -join @(for ($index = 0; $index -lt 65; $index += 5) { '0123456789abcdefghjkmnpqrstvwxyz'[[Convert]::ToInt32($bits.Substring($index, 5), 2)] })
}

function Invoke-IbrComMember {
    param([Parameter(Mandatory = $true)]$Object, [Parameter(Mandatory = $true)][string]$Name, [object[]]$Argument = @(), [switch]$Property)
    return $Object.GetType().InvokeMember($Name, $(if ($Property) { [Reflection.BindingFlags]::GetProperty } else { [Reflection.BindingFlags]::InvokeMethod }), $null, $Object, $Argument)
}

function Read-IbrMsiTable {
    # Rows of a query on an open Windows Installer database. Every object is released: the file stays locked otherwise.
    param([Parameter(Mandatory = $true)]$Database, [Parameter(Mandatory = $true)][string]$Query, [int]$Columns = 1, [int]$First = [int]::MaxValue)
    $view = $null
    try {
        $view = Invoke-IbrComMember $Database 'OpenView' @($Query)
        [void](Invoke-IbrComMember $view 'Execute')
        for ($row = 0; $row -lt $First; $row++) {
            $record = Invoke-IbrComMember $view 'Fetch'
            if ($null -eq $record) { break }
            try { , @(for ($column = 1; $column -le $Columns; $column++) { [string](Invoke-IbrComMember $record 'StringData' @($column) -Property) }) }
            finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($record) }
        }
    }
    finally { if ($null -ne $view) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($view) } }
}

function Read-IbrMsiIdentity {
    param([Parameter(Mandatory = $true)][string]$Path)
    $installer = $null
    $database = $null
    try {
        try {
            $installer = New-Object -ComObject WindowsInstaller.Installer
            $database = Invoke-IbrComMember $installer 'OpenDatabase' @($Path, 0)
        }
        catch { throw 'the file is not a readable MSI database.' }
        $values = @{}
        foreach ($row in @(Read-IbrMsiTable -Database $database -Query 'SELECT `Property`, `Value` FROM `Property`' -Columns 2)) { $values[$row[0]] = $row[1] }
        if (-not $values['ProductCode'] -or -not $values['ProductVersion']) { throw 'the MSI file has no product code or no version.' }
        # The table is absent from an MSI that installs no service.
        $services = $false
        try { $services = @(Read-IbrMsiTable -Database $database -Query 'SELECT `ServiceInstall` FROM `ServiceInstall`' -First 1).Count -gt 0 } catch { Write-Verbose 'No ServiceInstall table.' }
        $allUsers = [string]$values['ALLUSERS']
        $context = switch ($allUsers) { '1' { 'System' } '2' { 'Any' } default { 'User' } }
        $text = { param([bool]$Value) $Value.ToString().ToLowerInvariant() }
        $manifest = '<MobileMsiData MsiExecutionContext="{0}" MsiRequiresReboot="{1}" MsiUpgradeCode="{2}" MsiIsMachineInstall="{3}" MsiIsUserInstall="{4}" MsiIncludesServices="{5}" MsiContainsSystemRegistryKeys="false" MsiContainsSystemFolders="false"></MobileMsiData>' -f $context, (& $text ([string]$values['REBOOT'] -like 'F*')), [Security.SecurityElement]::Escape([string]$values['UpgradeCode']), (& $text ($context -ne 'User')), (& $text ($context -ne 'System')), (& $text $services)
        return [pscustomobject][ordered]@{
            Kind = 'Msi'; Name = [string]$values['ProductName']; Version = [string]$values['ProductVersion']; ProductCode = [string]$values['ProductCode']; UpgradeCode = [string]$values['UpgradeCode']
            Manifest = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($manifest))
        }
    }
    finally { foreach ($object in $database, $installer) { if ($null -ne $object) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($object) } } }
}

function Read-IbrMsixIdentity {
    param([Parameter(Mandatory = $true)][string]$Path)
    $archive = $null
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try {
        try { $archive = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read, $true) } catch { throw 'the file is not an MSIX or APPX package (not a zip file).' }
        $bundle = $archive.GetEntry('AppxMetadata/AppxBundleManifest.xml')
        $entry = if ($null -ne $bundle) { $bundle } else { $archive.GetEntry('AppxManifest.xml') }
        if ($null -eq $entry) { throw 'the package has no manifest (AppxManifest.xml).' }
        if ($entry.Length -gt 10MB) { throw 'the manifest of the package is too large.' }
        $settings = [Xml.XmlReaderSettings]::new()
        $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver = $null
        $xml = [Xml.XmlDocument]::new()
        $xml.XmlResolver = $null
        $content = $entry.Open()
        try { $reader = [Xml.XmlReader]::Create($content, $settings); try { $xml.Load($reader) } catch { throw 'the manifest of the package cannot be read.' } finally { $reader.Dispose() } }
        finally { $content.Dispose() }
        $identity = $xml.SelectSingleNode($(if ($null -ne $bundle) { "/*[local-name()='Bundle']/*[local-name()='Identity']" } else { "/*[local-name()='Package']/*[local-name()='Identity']" }))
        if ($null -eq $identity -or -not $identity.GetAttribute('Name') -or -not $identity.GetAttribute('Publisher') -or -not $identity.GetAttribute('Version')) { throw 'the manifest of the package has no usable identity.' }
        $architectures = if ($null -ne $bundle) { @($xml.SelectNodes("/*[local-name()='Bundle']/*[local-name()='Packages']/*[local-name()='Package']") | Where-Object { $_.GetAttribute('Type') -ne 'resource' } | ForEach-Object { $_.GetAttribute('Architecture') }) } else { @($identity.GetAttribute('ProcessorArchitecture')) }
        return [pscustomobject][ordered]@{
            Kind = 'Msix'; Name = $identity.GetAttribute('Name'); Version = $identity.GetAttribute('Version'); PublisherHash = (Get-IbrPublisherHash -Publisher $identity.GetAttribute('Publisher'))
            Architectures = (@($architectures | ForEach-Object { if ($_) { $_.ToLowerInvariant() } else { 'neutral' } } | Sort-Object -Unique) -join ','); IsBundle = ($null -ne $bundle)
            # The Microsoft sample sends the name of the file, nothing more.
            Manifest = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes([IO.Path]::GetFileName($Path)))
        }
    }
    finally { if ($null -ne $archive) { $archive.Dispose() }; $stream.Dispose() }
}

function Read-IbrInstallerIdentity {
    <#
    .SYNOPSIS
        Identity that an MSI, MSIX or APPX file gives of itself, with its manifest for Intune (base64).
        The file is only read, never run.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    switch (Get-IbrInstallerKind -Path $Path) {
        'Msi' { return (Read-IbrMsiIdentity -Path $Path) }
        'Msix' { return (Read-IbrMsixIdentity -Path $Path) }
        default { throw 'the file is not an MSI, MSIX or APPX file.' }
    }
}

function Test-IbrInstallerIdentity {
    <#
    .SYNOPSIS
        True when an identity (Read-IbrInstallerIdentity) is the one of an app of Intune. Manifest: the
        one that Intune returns for the published file, when it does; its upgrade code is then compared.
        The caller has already compared the exact size.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][psobject]$Identity, [Parameter(Mandatory = $true)][psobject]$App, [AllowEmptyString()][string]$Manifest = '')
    $value = { param($Object, [string]$Name) $property = $Object.PSObject.Properties[$Name]; if ($null -ne $property) { [string]$property.Value } else { '' } }
    if ((& $value $Identity 'Kind') -eq 'Msi') {
        $code = & $value $App 'productCode'
        if (-not $code -or (& $value $Identity 'ProductCode').Trim('{}') -ne $code.Trim('{}') -or (& $value $Identity 'Version') -ne (& $value $App 'productVersion')) { return $false }
        $upgrade = ''
        if ($Manifest) { try { $upgrade = [regex]::Match([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Manifest)), 'MsiUpgradeCode="([^"]*)"').Groups[1].Value } catch { $upgrade = '' } }
        return (-not $upgrade -or $upgrade.Trim('{}') -eq (& $value $Identity 'UpgradeCode').Trim('{}'))
    }
    $name = & $value $App 'identityName'
    if (-not $name -or (& $value $Identity 'Name') -ne $name -or (& $value $Identity 'PublisherHash') -ne (& $value $App 'identityPublisherHash') -or (& $value $Identity 'Version') -ne (& $value $App 'identityVersion')) { return $false }
    if ((& $value $App 'isBundle') -and (& $value $Identity 'IsBundle') -ne (& $value $App 'isBundle')) { return $false }
    $wanted = @((& $value $App 'applicableArchitectures') -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -and $_ -ne 'none' })
    return ($wanted.Count -eq 0 -or @((& $value $Identity 'Architectures') -split ',' | Where-Object { $_ -notin $wanted }).Count -eq 0)
}

function Test-IbrDualModeManifest {
    <#
    .SYNOPSIS
        True when the manifest of an MSI (base64) says that it installs for a user or for the computer.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowEmptyString()][string]$Manifest = '')
    try { return [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Manifest)) -match 'MsiExecutionContext="Any"' } catch { return $false }
}

function Open-IbrInstaller {
    <#
    .SYNOPSIS
        Gives an original file, open as a stream, the shape of an open .intunewin package: Content is its
        encrypted form, made in memory with a new key. The key is never kept: two openings give two
        different contents. The file is read completely. Close-IbrIntuneWin closes it.
        Sha256: the SHA-256 of the file, already computed by the caller.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][IO.Stream]$Stream, [Parameter(Mandatory = $true)][ValidateSet('Msi', 'Msix')][string]$Kind,
        [Parameter(Mandatory = $true)][string]$Sha256, [string]$FileName = '', [string]$Manifest = ''
    )
    $magic = [byte[]]::new(8)
    $Stream.Position = 0
    $Stream.ReadExactly($magic, 0, 8)
    $wanted = if ($Kind -eq 'Msi') { 'D0CF11E0A1B11AE1' } else { '504B0304' }
    if (-not [Convert]::ToHexString($magic).StartsWith($wanted, [StringComparison]::Ordinal)) { throw ('the file is not {0} file.' -f $(if ($Kind -eq 'Msi') { 'an MSI' } else { 'an MSIX or APPX' })) }
    $random = [Security.Cryptography.RandomNumberGenerator]
    $values = @{ EncryptionKey = $random::GetBytes(32); MacKey = $random::GetBytes(32); InitializationVector = $random::GetBytes(16); Mac = [byte[]]::new(32); FileDigest = [Convert]::FromHexString($Sha256) }
    # Content that starts with the HMAC needs it first: the file is encrypted once for it, and nothing is kept.
    $hmac = [Security.Cryptography.IncrementalHash]::CreateHMAC([Security.Cryptography.HashAlgorithmName]::SHA256, $values.MacKey)
    $reader = [IbrEncryptedReader]::new($Stream, $values.EncryptionKey, $values.InitializationVector, $values.Mac)
    try {
        $buffer = [byte[]]::new(1048576)
        $length = [int64]0
        while (($read = $reader.Read($buffer, 0, $buffer.Length)) -gt 0) {
            # The first read gives the 48 bytes of the start alone: the vector is covered by the HMAC, the empty HMAC is not.
            if ($length -eq 0) { $hmac.AppendData($buffer, 32, $read - 32) } else { $hmac.AppendData($buffer, 0, $read) }
            $length += $read
        }
        $values.Mac = $hmac.GetHashAndReset()
    }
    finally { $reader.Dispose(); $hmac.Dispose() }
    if ($length -ne 48 + 16 * ([Math]::Floor([decimal]$Stream.Length / 16) + 1)) { throw 'the file could not be encrypted completely.' }
    $content = [pscustomobject]@{ Length = $length; Source = $Stream; Values = $values }
    $content | Add-Member -MemberType ScriptMethod -Name Open -Value { [IbrEncryptedReader]::new($this.Source, $this.Values.EncryptionKey, $this.Values.InitializationVector, $this.Values.Mac) }
    return [pscustomobject]@{ Stream = $Stream; Archive = $null; Content = $content; Values = $values; FileName = $FileName; SetupFile = $FileName; Size = [int64]$Stream.Length; Profile = 'ProfileVersion1'; Kind = $Kind; Manifest = $Manifest }
}

Export-ModuleMember -Function @('Get-IbrInstallerKind', 'Get-IbrPublisherHash', 'Read-IbrInstallerIdentity', 'Test-IbrInstallerIdentity', 'Open-IbrInstaller', 'Test-IbrDualModeManifest')
