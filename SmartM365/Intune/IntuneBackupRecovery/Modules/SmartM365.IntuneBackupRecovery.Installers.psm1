#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - original files of the line-of-business apps (MSI, MSIX, APPX, PKG, DMG, IPA, APK).

.DESCRIPTION
    These apps are published from their original file. The Intune portal encrypts that file with a key
    it does not keep readable, so the published content can never be compared byte for byte. The file is
    recognized by what it says about itself and by its exact size:

    - MSI: product code, product version, and upgrade code when Intune returns it.
    - MSIX, APPX and their bundles: identity name, publisher, version, architecture, bundle or not.
    - IPA (iOS): bundle id, version and build of its Info.plist.
    - APK (Android): package name, version code and version name of its manifest.
    - PKG (macOS): bundle and package ids with their versions, from its Distribution and PackageInfo.
    - DMG (macOS): nothing readable without mounting it. Its name and its exact size are the only signs.

    This module reads that identity, and gives an original file the same shape as an open .intunewin
    package, encrypted in memory while it is read, with a new key each time. Nothing is written to the
    disk. An installer is only read, never run.

.VERSION
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:IbrInstallerExtensions = @{ Msi = @('.msi'); Msix = @('.msix', '.appx', '.msixbundle', '.appxbundle'); Pkg = @('.pkg'); Dmg = @('.dmg'); Ipa = @('.ipa'); Apk = @('.apk') }
$script:IbrInstallerNames = @{ Msi = 'an MSI'; Msix = 'an MSIX or APPX'; Pkg = 'a PKG'; Dmg = 'a DMG'; Ipa = 'an IPA'; Apk = 'an APK' }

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
    # Msi, Msix, Pkg, Dmg, Ipa, Apk or nothing, from the extension of a file.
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
        # A package of a bundle without a type is a resource package (default of the format).
        $architectures = if ($null -ne $bundle) { @($xml.SelectNodes("/*[local-name()='Bundle']/*[local-name()='Packages']/*[local-name()='Package']") | Where-Object { $_.GetAttribute('Type') -eq 'application' } | ForEach-Object { $_.GetAttribute('Architecture') }) } else { @($identity.GetAttribute('ProcessorArchitecture')) }
        return [pscustomobject][ordered]@{
            Kind = 'Msix'; Name = $identity.GetAttribute('Name'); Version = $identity.GetAttribute('Version'); PublisherHash = (Get-IbrPublisherHash -Publisher $identity.GetAttribute('Publisher'))
            Architectures = (@($architectures | ForEach-Object { if ($_) { $_.ToLowerInvariant() } else { 'neutral' } } | Sort-Object -Unique) -join ','); IsBundle = ($null -ne $bundle)
            # The Microsoft sample sends the name of the file, nothing more.
            Manifest = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes([IO.Path]::GetFileName($Path)))
        }
    }
    finally { if ($null -ne $archive) { $archive.Dispose() }; $stream.Dispose() }
}

function Read-IbrZipEntry {
    # Bytes of one entry of a zip file, with a limit: a small file can hold a huge entry.
    param([Parameter(Mandatory = $true)][IO.Compression.ZipArchiveEntry]$Entry, [int]$Limit = 20971520)
    if ($Entry.Length -gt $Limit) { throw 'the manifest of the package is too large.' }
    $bytes = [byte[]]::new([int]$Entry.Length)
    $content = $Entry.Open()
    try { $content.ReadExactly($bytes, 0, $bytes.Length) } finally { $content.Dispose() }
    return , $bytes
}

function ConvertTo-IbrSafeXml {
    # Xml document of a file that is not trusted: a DOCTYPE is ignored, nothing outside the file is read.
    param([Parameter(Mandatory = $true)][byte[]]$Bytes)
    $settings = [Xml.XmlReaderSettings]::new()
    $settings.DtdProcessing = [Xml.DtdProcessing]::Ignore
    $settings.XmlResolver = $null
    $xml = [Xml.XmlDocument]::new()
    $xml.XmlResolver = $null
    $reader = [Xml.XmlReader]::Create([IO.MemoryStream]::new($Bytes), $settings)
    try { $xml.Load($reader) } finally { $reader.Dispose() }
    return , $xml
}

function Get-IbrBigEndian {
    # Unsigned number written with its high byte first. Outside the data: throws.
    param([Parameter(Mandatory = $true)][byte[]]$Bytes, [Parameter(Mandatory = $true)][int64]$Offset, [Parameter(Mandatory = $true)][int]$Size)
    if ($Offset -lt 0 -or $Offset + $Size -gt $Bytes.Length) { throw 'the data is damaged.' }
    $value = [int64]0
    for ($index = 0; $index -lt $Size; $index++) { $value = $value * 256 + $Bytes[$Offset + $index] }
    return $value
}

function Read-IbrPropertyList {
    # Texts of the first level of an Info.plist, in its binary or its XML form.
    param([Parameter(Mandatory = $true)][byte[]]$Bytes)
    $values = @{}
    if ($Bytes.Length -lt 8 -or [Text.Encoding]::ASCII.GetString($Bytes, 0, 6) -cne 'bplist') {
        $xml = ConvertTo-IbrSafeXml -Bytes $Bytes
        foreach ($key in @($xml.SelectNodes('/plist/dict/key'))) { if ($null -ne $key.NextSibling -and $key.NextSibling.Name -in 'string', 'integer') { $values[$key.InnerText] = $key.NextSibling.InnerText } }
        return $values
    }
    $end = $Bytes.Length - 32
    $offsetSize = Get-IbrBigEndian $Bytes ($end + 6) 1
    $refSize = Get-IbrBigEndian $Bytes ($end + 7) 1
    $count = Get-IbrBigEndian $Bytes ($end + 8) 8
    $top = Get-IbrBigEndian $Bytes ($end + 16) 8
    $table = Get-IbrBigEndian $Bytes ($end + 24) 8
    if ($offsetSize -notin 1..8 -or $refSize -notin 1..8) { throw 'the data is damaged.' }
    # Place of an object: its type, its length and where its data starts.
    $locate = {
        param([int64]$Number)
        if ($Number -lt 0 -or $Number -ge $count) { throw 'the data is damaged.' }
        $at = Get-IbrBigEndian $Bytes ($table + $Number * $offsetSize) $offsetSize
        $mark = Get-IbrBigEndian $Bytes $at 1
        $length = $mark -band 15; $at++
        if ($length -eq 15) { $size = [int][Math]::Pow(2, (Get-IbrBigEndian $Bytes $at 1) -band 3); $length = Get-IbrBigEndian $Bytes ($at + 1) $size; $at += 1 + $size }
        [pscustomobject]@{ Type = $mark -shr 4; Length = $length; At = $at }
    }
    $text = {
        param([int64]$Number)
        $object = & $locate $Number
        $size = if ($object.Type -eq 6) { 2 * $object.Length } else { $object.Length }
        if ($object.Type -notin 5, 6) { return }
        if ($object.At + $size -gt $Bytes.Length) { throw 'the data is damaged.' }
        if ($object.Type -eq 5) { [Text.Encoding]::ASCII.GetString($Bytes, $object.At, $size) } else { [Text.Encoding]::BigEndianUnicode.GetString($Bytes, $object.At, $size) }
    }
    $root = & $locate $top
    if ($root.Type -ne 13 -or $root.Length -gt 5000) { throw 'the data is damaged.' }
    for ($index = 0; $index -lt $root.Length; $index++) {
        $name = & $text (Get-IbrBigEndian $Bytes ($root.At + $index * $refSize) $refSize)
        $value = & $text (Get-IbrBigEndian $Bytes ($root.At + ($root.Length + $index) * $refSize) $refSize)
        if ($name -and $null -ne $value) { $values[$name] = $value }
    }
    return $values
}

function Read-IbrIpaIdentity {
    param([Parameter(Mandatory = $true)][string]$Path)
    $archive = $null
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try {
        try { $archive = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read, $true) } catch { throw 'the file is not an IPA file (not a zip file).' }
        $entries = @($archive.Entries | Where-Object { $_.FullName -match '^Payload/[^/]+\.app/Info\.plist$' })
        if ($entries.Count -ne 1) { throw 'the IPA file has no Info.plist, or several.' }
        try { $list = Read-IbrPropertyList -Bytes (Read-IbrZipEntry -Entry $entries[0]) } catch { throw ('the Info.plist of the IPA file cannot be read: ' + $_.Exception.Message) }
        if (-not $list['CFBundleIdentifier']) { throw 'the IPA file has no bundle id.' }
        return [pscustomobject][ordered]@{
            Kind = 'Ipa'; Name = [string]$list['CFBundleIdentifier']; Version = [string]$list['CFBundleShortVersionString']; Build = [string]$list['CFBundleVersion']
            Manifest = (New-IbrIosManifest -BundleId ([string]$list['CFBundleIdentifier']) -Version ([string]$list['CFBundleVersion']) -Title ([string]$(if ($list['CFBundleDisplayName']) { $list['CFBundleDisplayName'] } else { $list['CFBundleName'] })) -MinimumVersion ([string]$list['MinimumOSVersion']))
        }
    }
    finally { if ($null -ne $archive) { $archive.Dispose() }; $stream.Dispose() }
}

function New-IbrIosManifest {
    # Manifest that Intune wants with an IPA file (form of the Microsoft sample). Intune puts the address itself.
    param([string]$BundleId, [string]$Version, [string]$Title, [string]$MinimumVersion)
    $safe = { param([string]$Text) [Security.SecurityElement]::Escape($Text) }
    $xml = '<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd"><plist version="1.0"><dict><key>items</key><array><dict><key>assets</key><array><dict><key>kind</key><string>software-package</string><key>url</key><string>{UrlPlaceHolder}</string></dict></array><key>metadata</key><dict><key>AppRestrictionPolicyTemplate</key><string>http://management.microsoft.com/PolicyTemplates/AppRestrictions/iOS/v1</string><key>AppRestrictionTechnology</key><string>Windows Intune Application Restrictions Technology for iOS</string><key>IntuneMAMVersion</key><string></string><key>CFBundleSupportedPlatforms</key><array><string>iPhoneOS</string></array><key>MinimumOSVersion</key><string>' + (& $safe $(if ($MinimumVersion) { $MinimumVersion } else { '9.0' })) + '</string><key>bundle-identifier</key><string>' + (& $safe $BundleId) + '</string><key>bundle-version</key><string>' + (& $safe $Version) + '</string><key>kind</key><string>software</string><key>subtitle</key><string>LaunchMeSubtitle</string><key>title</key><string>' + (& $safe $(if ($Title) { $Title } else { $BundleId })) + '</string></dict></dict></array></dict></plist>'
    return [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($xml))
}

function Read-IbrAndroidManifest {
    # Package, versions and minimum SDK of a compiled AndroidManifest.xml. Reads its texts, then its first elements.
    param([Parameter(Mandatory = $true)][byte[]]$Bytes)
    $number = { param([int64]$At, [int]$Size) if ($At -lt 0 -or $At + $Size -gt $Bytes.Length) { throw 'the data is damaged.' }; if ($Size -eq 2) { [int64][BitConverter]::ToUInt16($Bytes, $At) } elseif ($Size -eq 4) { [int64][BitConverter]::ToUInt32($Bytes, $At) } else { [int64]$Bytes[$At] } }
    if ((& $number 0 2) -ne 3) { throw 'the data is damaged.' }
    $names = @{ 0x0101021b = 'versionCode'; 0x0101021c = 'versionName'; 0x0101020c = 'minSdkVersion' }
    $values = @{}
    $pool = $null
    $map = $null
    $text = {
        param([int64]$Index)
        if ($null -eq $pool -or $Index -lt 0 -or $Index -ge $pool.Count) { return '' }
        $at = $pool.Data + (& $number ($pool.Offsets + 4 * $Index) 4)
        if ($pool.Utf8) {
            # Two lengths, in characters then in bytes, on one or two bytes each.
            if ((& $number $at 1) -band 128) { $at += 2 } else { $at++ }
            $length = & $number $at 1; $at++
            if ($length -band 128) { $length = (($length -band 127) -shl 8) + (& $number $at 1); $at++ }
            if ($at + $length -gt $Bytes.Length) { throw 'the data is damaged.' }
            return [Text.Encoding]::UTF8.GetString($Bytes, $at, $length)
        }
        $length = & $number $at 2; $at += 2
        if ($length -band 32768) { $length = (($length -band 32767) -shl 16) + (& $number $at 2); $at += 2 }
        if ($at + 2 * $length -gt $Bytes.Length) { throw 'the data is damaged.' }
        return [Text.Encoding]::Unicode.GetString($Bytes, $at, 2 * $length)
    }
    $chunk = & $number 2 2
    while ($chunk + 8 -le $Bytes.Length) {
        $type = & $number $chunk 2
        $header = & $number ($chunk + 2) 2
        $size = & $number ($chunk + 4) 4
        if ($size -lt 8) { throw 'the data is damaged.' }
        if ($type -eq 1 -and $null -eq $pool) { $pool = @{ Count = (& $number ($chunk + 8) 4); Utf8 = [bool]((& $number ($chunk + 16) 4) -band 256); Data = $chunk + (& $number ($chunk + 20) 4); Offsets = $chunk + $header } }
        elseif ($type -eq 0x180) { $map = @{ At = $chunk + $header; Count = [Math]::Floor(($size - $header) / 4) } }
        elseif ($type -eq 0x102) {
            $body = $chunk + $header
            $element = & $text (& $number ($body + 4) 4)
            if ($element -in 'manifest', 'uses-sdk') {
                $first = $body + (& $number ($body + 8) 2)
                $step = & $number ($body + 10) 2
                $total = & $number ($body + 12) 2
                for ($index = 0; $index -lt $total; $index++) {
                    $at = $first + $index * $step
                    $nameIndex = & $number ($at + 4) 4
                    # The number of the attribute counts before its name, which a build tool can remove.
                    $id = if ($null -ne $map -and $nameIndex -lt $map.Count) { [int](& $number ($map.At + 4 * $nameIndex) 4) } else { 0 }
                    $name = if ($names.ContainsKey($id)) { $names[$id] } else { & $text $nameIndex }
                    $wanted = if ($element -eq 'manifest') { @('package', 'versionCode', 'versionName') } else { @('minSdkVersion') }
                    if ($name -cnotin $wanted -or $values.ContainsKey($name)) { continue }
                    $kind = & $number ($at + 15) 1
                    $data = & $number ($at + 16) 4
                    # 3: a text. 16 and 17: a number. Anything else is a reference, which is not resolved.
                    if ($kind -eq 3) { $values[$name] = & $text $data } elseif ($kind -in 16, 17) { $values[$name] = [string]$data }
                }
                if ($element -eq 'uses-sdk') { break }
            }
            elseif (-not $values.ContainsKey('package')) { throw 'the data is damaged.' }
        }
        $chunk += $size
    }
    return $values
}

function Read-IbrApkIdentity {
    param([Parameter(Mandatory = $true)][string]$Path)
    $archive = $null
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try {
        try { $archive = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read, $true) } catch { throw 'the file is not an APK file (not a zip file).' }
        $entry = $archive.GetEntry('AndroidManifest.xml')
        if ($null -eq $entry) { throw 'the APK file has no AndroidManifest.xml.' }
        try { $values = Read-IbrAndroidManifest -Bytes (Read-IbrZipEntry -Entry $entry) } catch { throw ('the manifest of the APK file cannot be read: ' + $_.Exception.Message) }
        if (-not $values['package'] -or -not $values['versionCode']) { throw 'the APK file has no package name or no version code.' }
        $safe = { param([string]$Text) [Security.SecurityElement]::Escape($Text) }
        # Form of the Microsoft sample.
        $xml = '<?xml version="1.0" encoding="utf-8"?><AndroidManifestProperties xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Package>{0}</Package><PackageVersionCode>{1}</PackageVersionCode><PackageVersionName>{2}</PackageVersionName><ApplicationName>{3}</ApplicationName><MinSdkVersion>{4}</MinSdkVersion><AWTVersion></AWTVersion></AndroidManifestProperties>' -f (& $safe $values['package']), $values['versionCode'], (& $safe ([string]$values['versionName'])), (& $safe ([IO.Path]::GetFileName($Path))), $(if ($values['minSdkVersion'] -match '^\d+$') { $values['minSdkVersion'] } else { '1' })
        return [pscustomobject][ordered]@{ Kind = 'Apk'; Name = [string]$values['package']; Version = [string]$values['versionName']; Build = [string]$values['versionCode']; Manifest = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($xml)) }
    }
    finally { if ($null -ne $archive) { $archive.Dispose() }; $stream.Dispose() }
}

function Read-IbrPkgIdentity {
    # A PKG file is a xar archive: a compressed XML index, then the files. Only Distribution and PackageInfo are read.
    param([Parameter(Mandatory = $true)][string]$Path)
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try {
        $inflate = {
            param([byte[]]$Bytes, [int64]$Size)
            $plain = [byte[]]::new($Size)
            $zlib = [IO.Compression.ZLibStream]::new([IO.MemoryStream]::new($Bytes), [IO.Compression.CompressionMode]::Decompress)
            try { $zlib.ReadExactly($plain, 0, $plain.Length) } finally { $zlib.Dispose() }
            , $plain
        }
        $header = [byte[]]::new(28)
        if ($stream.Length -lt 28) { throw 'the file is not a PKG file.' }
        $stream.ReadExactly($header, 0, 28)
        if ([Text.Encoding]::ASCII.GetString($header, 0, 4) -cne 'xar!') { throw 'the file is not a PKG file.' }
        try {
            $start = Get-IbrBigEndian $header 4 2
            $packed = Get-IbrBigEndian $header 8 8
            $size = Get-IbrBigEndian $header 16 8
            if ($packed -lt 1 -or $packed -gt 20971520 -or $size -lt 1 -or $size -gt 104857600 -or $start + $packed -gt $stream.Length) { throw 'the data is damaged.' }
            $bytes = [byte[]]::new($packed)
            $stream.Position = $start
            $stream.ReadExactly($bytes, 0, $bytes.Length)
            $index = ConvertTo-IbrSafeXml -Bytes (& $inflate $bytes $size)
            $found = [Collections.Generic.HashSet[string]]::new()
            $apps = [Collections.Generic.HashSet[string]]::new()
            foreach ($file in @($index.SelectNodes("//file[name='Distribution' or name='PackageInfo']") | Select-Object -First 200)) {
                $data = $file.SelectSingleNode('data')
                if ($null -eq $data) { continue }
                $length = [int64]$data.SelectSingleNode('length').InnerText
                $plainSize = [int64]$data.SelectSingleNode('size').InnerText
                $at = $start + $packed + [int64]$data.SelectSingleNode('offset').InnerText
                if ($length -lt 1 -or $length -gt 20971520 -or $plainSize -lt 1 -or $plainSize -gt 104857600 -or $at -lt 0 -or $at + $length -gt $stream.Length) { throw 'the data is damaged.' }
                $bytes = [byte[]]::new($length)
                $stream.Position = $at
                $stream.ReadExactly($bytes, 0, $bytes.Length)
                $encoding = $data.SelectSingleNode('encoding')
                switch ([string]$(if ($null -ne $encoding) { $encoding.GetAttribute('style') })) {
                    'application/x-gzip' { $bytes = & $inflate $bytes $plainSize }
                    { $_ -in '', 'application/octet-stream' } { }
                    default { throw "compression $_ is not supported." }
                }
                $xml = ConvertTo-IbrSafeXml -Bytes $bytes
                foreach ($node in @($xml.SelectNodes('//bundle | //pkg-ref | //product | /pkg-info'))) {
                    $id = if ($node.Name -eq 'pkg-info') { $node.GetAttribute('identifier') } else { $node.GetAttribute('id') }
                    foreach ($name in 'CFBundleShortVersionString', 'CFBundleVersion', 'version') {
                        if (-not $id -or -not $node.GetAttribute($name)) { continue }
                        [void]$found.Add($id + '|' + $node.GetAttribute($name))
                        # Only a bundle gives the version of an app; the others give the one of the installer.
                        if ($node.Name -eq 'bundle') { [void]$apps.Add($id) }
                    }
                }
            }
        }
        catch { throw ('the content list of the PKG file cannot be read: ' + $_.Exception.Message) }
        return [pscustomobject][ordered]@{ Kind = 'Pkg'; Name = ''; Version = ''; Packages = @($found | Sort-Object); Apps = @($apps | Sort-Object); FileName = [IO.Path]::GetFileName($Path); Manifest = '' }
    }
    finally { $stream.Dispose() }
}

function Read-IbrDmgIdentity {
    # The disk image is not mounted: only its end mark is checked.
    param([Parameter(Mandatory = $true)][string]$Path)
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try { Assert-IbrInstallerMark -Stream $stream -Kind Dmg } finally { $stream.Dispose() }
    return [pscustomobject][ordered]@{ Kind = 'Dmg'; Name = ''; Version = ''; FileName = [IO.Path]::GetFileName($Path); Manifest = '' }
}

function Assert-IbrInstallerMark {
    # First bytes of the file, or its last 512 for a disk image.
    param([Parameter(Mandatory = $true)][IO.Stream]$Stream, [Parameter(Mandatory = $true)][string]$Kind)
    $wanted = switch ($Kind) { 'Msi' { 'D0CF11E0A1B11AE1' } 'Pkg' { '78617221' } 'Dmg' { '6B6F6C79' } default { '504B0304' } }
    $magic = [byte[]]::new($wanted.Length / 2)
    $at = if ($Kind -eq 'Dmg') { $Stream.Length - 512 } else { 0 }
    if ($at -ge 0 -and $Stream.Length -ge $magic.Length) { $Stream.Position = $at; $Stream.ReadExactly($magic, 0, $magic.Length) }
    if ([Convert]::ToHexString($magic) -cne $wanted) { throw ('the file is not {0} file.' -f $script:IbrInstallerNames[$Kind]) }
}

function Read-IbrInstallerIdentity {
    <#
    .SYNOPSIS
        Identity that an original file gives of itself, with its manifest for Intune (base64).
        The file is only read, never run.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    switch (Get-IbrInstallerKind -Path $Path) {
        'Msi' { return (Read-IbrMsiIdentity -Path $Path) }
        'Msix' { return (Read-IbrMsixIdentity -Path $Path) }
        'Pkg' { return (Read-IbrPkgIdentity -Path $Path) }
        'Dmg' { return (Read-IbrDmgIdentity -Path $Path) }
        'Ipa' { return (Read-IbrIpaIdentity -Path $Path) }
        'Apk' { return (Read-IbrApkIdentity -Path $Path) }
        default { throw 'the file is not an app file of a known type.' }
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
    $kind = & $value $Identity 'Kind'
    if ($kind -eq 'Dmg') { return $false }
    if ($kind -eq 'Pkg') {
        # The main app must be in the file with its version, and no other app with another version than the one of Intune.
        $state = @(Get-IbrMacAppState -Identity $Identity -App $App)
        return ($state.Count -gt 0 -and $state[0].State -eq 'Same' -and @($state | Where-Object State -EQ 'Other').Count -eq 0)
    }
    if ($kind -in 'Ipa', 'Apk') {
        # name and versions: every version that both sides give is compared, one at least.
        $fields = if ($kind -eq 'Ipa') { @('bundleId', 'versionNumber', 'buildNumber') } else { @('packageId', 'versionName', 'versionCode') }
        $id = & $value $App $fields[0]
        if (-not $id -or $id -cne (& $value $Identity 'Name')) { return $false }
        $compared = 0
        foreach ($pair in @(@($fields[1], 'Version'), @($fields[2], 'Build'))) {
            $theirs = & $value $App $pair[0]; $ours = & $value $Identity $pair[1]
            if (-not $theirs -or -not $ours) { continue }
            if ($theirs -cne $ours) { return $false }
            $compared++
        }
        return ($compared -gt 0)
    }
    $name = & $value $App 'identityName'
    if (-not $name -or (& $value $Identity 'Name') -ne $name -or (& $value $Identity 'PublisherHash') -ne (& $value $App 'identityPublisherHash') -or (& $value $Identity 'Version') -ne (& $value $App 'identityVersion')) { return $false }
    if ((& $value $App 'isBundle') -and (& $value $Identity 'IsBundle') -ne (& $value $App 'isBundle')) { return $false }
    $wanted = @((& $value $App 'applicableArchitectures') -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -and $_ -ne 'none' })
    return ($wanted.Count -eq 0 -or @((& $value $Identity 'Architectures') -split ',' | Where-Object { $_ -notin $wanted }).Count -eq 0)
}

function Get-IbrMacAppId {
    # Ids of a macOS app of Intune with the versions that Intune gives for each: Id, Versions.
    param([Parameter(Mandatory = $true)][psobject]$App)
    $value = { param($Object, [string]$Name) $property = $Object.PSObject.Properties[$Name]; if ($null -ne $property) { [string]$property.Value } else { '' } }
    $line = { param($Object, [string]$IdName, [string[]]$VersionName) $id = & $value $Object $IdName; if ($id) { [pscustomobject]@{ Id = $id; Versions = @($VersionName | ForEach-Object { & $value $Object $_ } | Where-Object { $_ }) } } }
    & $line $App 'primaryBundleId' @('primaryBundleVersion')
    & $line $App 'bundleId' @('versionNumber', 'buildNumber')
    foreach ($list in 'includedApps', 'childApps') { if ($App.PSObject.Properties[$list]) { foreach ($child in @($App.$list | Where-Object { $null -ne $_ })) { & $line $child 'bundleId' @('bundleVersion', 'versionNumber', 'buildNumber') } } }
}

function Get-IbrMacAppState {
    # What a PKG says of each app that Intune gives, the main one first: Same (this version), Other (another version) or Absent.
    # The version of the installer can prove the app, never contradict it: it is often 0 or its own number.
    param([Parameter(Mandatory = $true)][psobject]$Identity, [Parameter(Mandatory = $true)][psobject]$App)
    $pairs = @($Identity.Packages)
    $ids = @($pairs | ForEach-Object { ([string]$_).Split('|')[0] })
    # A library file saved without the list of the apps: every id counts as one.
    $apps = if ($Identity.PSObject.Properties['Apps']) { @($Identity.Apps) } else { $ids }
    foreach ($wanted in @(Get-IbrMacAppId -App $App)) {
        $state = if (@($wanted.Versions | Where-Object { ($wanted.Id + '|' + $_) -cin $pairs }).Count -gt 0) { 'Same' } elseif ($wanted.Id -cin $apps) { 'Other' } else { 'Absent' }
        [pscustomobject]@{ Id = $wanted.Id; State = $state }
    }
}

function Get-IbrInstallerMatch {
    <#
    .SYNOPSIS
        How an original file is recognized as the one of an app: 'Identity' (Test-IbrInstallerIdentity),
        'Name' (its name only), or '' when it is not this file. The caller has already compared the exact
        size. 'Name' is accepted for a DMG, which says nothing of itself, and for a PKG that does not name
        the main app: an app found with another version is another file.
        FileName: the names that Intune gives for the published file.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][psobject]$Identity, [Parameter(Mandatory = $true)][psobject]$App, [AllowEmptyString()][string]$Manifest = '', [AllowEmptyCollection()][AllowEmptyString()][string[]]$FileName = @())
    if (Test-IbrInstallerIdentity -Identity $Identity -App $App -Manifest $Manifest) { return 'Identity' }
    if ([string]$Identity.Kind -notin 'Pkg', 'Dmg' -or -not $Identity.FileName -or $Identity.FileName -notin @($FileName | Where-Object { $_ })) { return '' }
    if ($Identity.Kind -eq 'Pkg' -and @(Get-IbrMacAppState -Identity $Identity -App $App | Where-Object State -EQ 'Other').Count -gt 0) { return '' }
    return 'Name'
}

function Get-IbrInstallerSigner {
    <#
    .SYNOPSIS
        Signature of an original file: Status (Trusted, NotTrusted, None, NotChecked) and Name. Windows checks
        an MSI and an MSIX; the signature of the other files is not checked. The name is a proof only when the
        status is Trusted. Throws when the file was changed after it was signed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    if ((Get-IbrInstallerKind -Path $Path) -notin 'Msi', 'Msix') { return [pscustomobject]@{ Status = 'NotChecked'; Name = '' } }
    $signature = Get-AuthenticodeSignature -LiteralPath $Path
    if ([string]$signature.Status -eq 'HashMismatch') { throw 'the file was changed after it was signed.' }
    if ($null -eq $signature.SignerCertificate) { return [pscustomobject]@{ Status = 'None'; Name = '' } }
    return [pscustomobject]@{ Status = $(if ([string]$signature.Status -eq 'Valid') { 'Trusted' } else { 'NotTrusted' }); Name = $signature.SignerCertificate.GetNameInfo([Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false) }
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
        [Parameter(Mandatory = $true)][IO.Stream]$Stream, [Parameter(Mandatory = $true)][ValidateSet('Msi', 'Msix', 'Pkg', 'Dmg', 'Ipa', 'Apk')][string]$Kind,
        [Parameter(Mandatory = $true)][string]$Sha256, [string]$FileName = '', [string]$Manifest = ''
    )
    Assert-IbrInstallerMark -Stream $Stream -Kind $Kind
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

Export-ModuleMember -Function @('Get-IbrInstallerKind', 'Get-IbrPublisherHash', 'Read-IbrInstallerIdentity', 'Test-IbrInstallerIdentity', 'Get-IbrInstallerMatch', 'Get-IbrInstallerSigner', 'Get-IbrMacAppId', 'Open-IbrInstaller', 'Test-IbrDualModeManifest')

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCA2pNgSA4TLb/nv
# cMIE3fqfvDCUQEkVuN+WRRrW+QeZyaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEILr31mQ4lYbCV86POA4kOtqrnA4Wk8YwX+fx5OviUrQCMA0GCSqG
# SIb3DQEBAQUABIIBgG7uG0TrG/K+BKWhmUoBKkQ+NE2yE1mIn1Xe70JFkl7pW8IU
# d1j0zz9WWr9vBRJzvoEbMtTzlJETaVsqHB22VM7cA8jOzQYHYq8Ri9Tnde+/1UXf
# 012SaDKy28/IxCAeFQLUC+Sm90IgccLcV73/pH6Ep31nLpTrTCrgXt/Mn/VJRuxH
# yQloqYrM0uaNdjDGhDK+1JC8B9Yg2YGI5fPw7RQmxYcLVMtfmmMytj5NJUQTm3uC
# qYZjGeqj0sfao0aCT/FSysw/jl4zFDQ7EiImwHQJ6pzpnI3MMqruqco2CYa3Lx5Q
# /DVeLwRmB+X3qAtIGBdcBHuvKWfA8YddklYfdggvOYz3rY5K0RFI73xiIT3g/04u
# H9WwDlddr2M6abaCAwoQcRphygUqpWQLmtCh4uTsDInTjNMz1xOjasuiGg6Qlmy4
# BmS3cFHy13grEJq4/mfFaFdFGZuYnASF9KQAWcH5f8b6VDwkzf/cn8CymnVzHFzU
# pn65tsOhevllG08igaGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTU1
# MjVaMC8GCSqGSIb3DQEJBDEiBCCX7GlPJQfMj8Y35++XLda+P5+D1WRnWn0hBdmv
# h3Ad1TANBgkqhkiG9w0BAQEFAASCAgAkkYZc5C38eGwMAjrI8dRQ7hluyR7+IYkk
# FI6jXLMn368lAPRg7kRx00PrLDeM3H6yXSreRaFHwgSssGx3m6IUBlJuaf7OsOYb
# A+XuE/6IwbR+9FTjBt4pyoBIkukcR+9VCtzZM2m9dRUDO6vWomfXCL1JL75e3/BZ
# u0MSaLL/pPrSmU3jwkUDF0iD+FZ5ADZwE9vnLcC0MK0nkGDE2rUiGFbEm9Oi4jFL
# LuzBPHCu0L3RiH9SDMdZb/VXCELirxGGlb2JWBAkAm0RBBrLRekBJO70BcO+LzED
# mPEkvIN12aHcRzfyrnwvjfO0o3JkNK9kqGT1MMRdlv21ong5i1b71XXf5TOKqQET
# IXpUkuyKzot8Nucscu0o8TnijidRN3gyz1xCMIqEXHHvDAnnuZUtzi6pVrnk1oMf
# xJRYjAvhvKtGIp3mc+gSnkErIWJjmtEc2q+r5pyt5hH6PfdwePvZjN5/lFyacT/z
# JFPAFgL0bOZ+7zmqp6dJLkDSX+osvVoJr8PBWA9ZjhlKOXrq15o29CV8L4JNFLS3
# 9qc9vZ1JctKVqb6gKdtTY3Z4Amfa+05CxzbRag4Yi7HHFO+PXg+YsPyDr2KiR9BV
# Gzi0siFsGWnHRy595clZw26NMy1yvP8jH/hV5nWAlD6j2SzoG2JVxzMUfVotmwvE
# D/8bA2nk0w==
# SIG # End signature block
