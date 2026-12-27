#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - package library: keeps the packages of the apps (Win32, MSI, MSIX, macOS, iOS, Android).

.DESCRIPTION
    Microsoft Graph returns the content of a Win32 app encrypted and does not return its key. The
    key is only in the .intunewin file that was published. This module finds that file in a folder
    given by the user, proves that it is the published one, and keeps it once.

    - Proof: the encrypted content starts with its HMAC-SHA256 (32 bytes) and its initialization
      vector (16 bytes). These 48 bytes are read from Intune (GET only) and compared with those of the
      .intunewin file. The name of a file is never a proof.
    - Line-of-business apps (MSI, MSIX, PKG, DMG, IPA, APK): their original file is kept. Intune encrypts it with a key that
      nobody can read again, so the proof is the identity written in the file (product code, publisher,
      version...) and its exact size (Installers module). The entry of the backup says it: match 'Identity'. A DMG, and a PKG that does
      not name the app, only have their name and their exact size: match 'Name'.
    - Before a file is kept, its whole content is checked: HMAC, decryption, SHA-256 of the content.
    - Library: <PackageStore>\<tenant id>\<package id>.ibrpkg, one file per package, encrypted like a
      backup (AES-256-GCM). The package id is the HMAC of the content, in hexadecimal; for an original
      file, its SHA-256.
    - A package that the password or the certificate of the backup cannot open is saved again under
      another name (<package id>-2.ibrpkg): a backup never depends on an older password.
    - A package of the library is declared saved only after it was read completely: authentication,
      SHA-256, HMAC, decryption with its key, and a real zip file inside.
    - Restore (Publish-IbrAppContent): the encrypted content of the package is sent to Azure in blocks,
      then committed with the key of the package, for an app that the restore has just created. An
      original file is encrypted with a new key while it is sent. The package is never written in clear text to the disk.
    - A backup writes nothing to Intune, and nothing is ever removed from the library.
    - The address of the content in Intune is never written to a log, a message or a backup.

.VERSION
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Graph.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Protection.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Installers.psm1') -Scope Local

$script:IbrPackageExtension = '.ibrpkg'
# Apps whose package can be kept and sent again, and the kind of file each one is published from.
$script:IbrPackageKinds = @{ '#microsoft.graph.win32LobApp' = 'IntuneWin'; '#microsoft.graph.windowsMobileMSI' = 'Msi'; '#microsoft.graph.windowsUniversalAppX' = 'Msix'; '#microsoft.graph.macOSPkgApp' = 'Pkg'; '#microsoft.graph.macOSLobApp' = 'Pkg'; '#microsoft.graph.macOSDmgApp' = 'Dmg'; '#microsoft.graph.iosLobApp' = 'Ipa'; '#microsoft.graph.androidLobApp' = 'Apk' }
$script:IbrContentPrefixLength = 48
# Servers of the Azure storage where Intune keeps the content of the apps (public and national clouds).
$script:IbrContentHostPattern = '^[a-z0-9-]+(\.[a-z0-9-]+)?\.blob\.(core\.windows\.net|core\.usgovcloudapi\.net|core\.chinacloudapi\.cn|storage\.azure\.net)$'
# Test hooks: replace the only requests that do not go to Microsoft Graph.
$script:IbrContentTransport = $null
$script:IbrUploadTransport = $null
# Blocks of the upload, and waits for Intune (30 minutes for each step).
$script:IbrUploadBlockSize = 8388608
$script:IbrPollSeconds = 5
$script:IbrPollCount = 360

function Get-IbrPackageKind {
    <#
    .SYNOPSIS
        Kind of file an app is published from (IntuneWin, Msi, Msix, Pkg, Dmg, Ipa or Apk), or nothing when this version
        cannot keep its package.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()][AllowEmptyString()][string]$ODataType)
    if ($ODataType -and $script:IbrPackageKinds.ContainsKey($ODataType)) { return $script:IbrPackageKinds[$ODataType] }
}

function Get-IbrContentVersionPath {
    <#
    .SYNOPSIS
        Address of the content versions of an app, for its type.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$AppPath, [Parameter(Mandatory = $true)][string]$ODataType)
    if (-not (Get-IbrPackageKind -ODataType $ODataType)) { throw 'the package of this type of app is not supported.' }
    return ('{0}/{1}/contentVersions' -f $AppPath, $ODataType.TrimStart('#'))
}

#region .intunewin files

function Get-IbrXmlChildText {
    param([AllowNull()][Xml.XmlNode]$Node, [string]$Name)
    if ($null -eq $Node) { return '' }
    $child = $Node.SelectSingleNode("*[local-name()='$Name']")
    if ($null -eq $child) { return '' }
    return ([string]$child.InnerText).Trim()
}

function Open-IbrIntuneWin {
    <#
    .SYNOPSIS
        Opens a .intunewin file: its Detection.xml and its encrypted content. The file cannot be
        changed by another program until Close-IbrIntuneWin. The result holds the key: internal use.
        Stream: an open file instead of a path; it is closed with the package, or when this fails.
    #>
    param([Parameter(Mandatory = $true, ParameterSetName = 'Path')][string]$Path, [Parameter(Mandatory = $true, ParameterSetName = 'Stream')][IO.Stream]$Stream)
    if ($PSCmdlet.ParameterSetName -eq 'Path') { $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read) }
    $archive = $null
    try {
        try { $archive = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read, $true) }
        catch { throw 'the file is not an .intunewin package (not a zip file).' }
        $detection = @($archive.Entries | Where-Object { $_.FullName -match '(^|[/\\])Metadata[/\\]Detection\.xml$' })
        if ($detection.Count -ne 1) { throw 'the package has no Detection.xml.' }
        if ($detection[0].Length -gt 1MB) { throw 'the Detection.xml of the package is too large.' }
        $settings = [Xml.XmlReaderSettings]::new()
        $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver = $null
        $xml = [Xml.XmlDocument]::new()
        $xml.XmlResolver = $null
        $entryStream = $detection[0].Open()
        try {
            $reader = [Xml.XmlReader]::Create($entryStream, $settings)
            try { $xml.Load($reader) } catch { throw 'the Detection.xml of the package cannot be read.' } finally { $reader.Dispose() }
        }
        finally { $entryStream.Dispose() }
        $root = $xml.SelectSingleNode("/*[local-name()='ApplicationInfo']")
        $encryption = if ($null -ne $root) { $root.SelectSingleNode("*[local-name()='EncryptionInfo']") } else { $null }
        if ($null -eq $encryption) { throw 'the Detection.xml of the package has no encryption information.' }

        $values = @{}
        foreach ($field in @(@('EncryptionKey', 32), @('MacKey', 32), @('InitializationVector', 16), @('Mac', 32), @('FileDigest', 32))) {
            $bytes = $null
            try { $bytes = [Convert]::FromBase64String((Get-IbrXmlChildText $encryption $field[0])) } catch { $bytes = $null }
            if ($null -eq $bytes -or $bytes.Length -ne $field[1]) { throw ('the Detection.xml of the package has no usable {0}.' -f $field[0]) }
            $values[$field[0]] = $bytes
        }
        $algorithm = Get-IbrXmlChildText $encryption 'FileDigestAlgorithm'
        if ($algorithm -and $algorithm -ne 'SHA256') { throw ('the digest {0} of the package is not supported.' -f $algorithm) }
        $size = [int64]0
        if (-not [int64]::TryParse((Get-IbrXmlChildText $root 'UnencryptedContentSize'), [ref]$size) -or $size -lt 0) { throw 'the Detection.xml of the package has no usable content size.' }
        $fileName = Get-IbrXmlChildText $root 'FileName'
        $content = @($archive.Entries | Where-Object { $_.FullName -match '(^|[/\\])Contents[/\\][^/\\]+$' -and $_.Name -eq $fileName })
        if ($content.Count -ne 1) { throw 'the package has no encrypted content.' }
        if ($content[0].Length -lt 64) { throw 'the encrypted content of the package is too short.' }
        return [pscustomobject]@{
            Stream = $stream; Archive = $archive; Content = $content[0]; Values = $values; Kind = 'IntuneWin'; Manifest = ''
            FileName = $fileName; SetupFile = (Get-IbrXmlChildText $root 'SetupFile'); Size = $size
            Profile = $(if (Get-IbrXmlChildText $encryption 'ProfileIdentifier') { Get-IbrXmlChildText $encryption 'ProfileIdentifier' } else { 'ProfileVersion1' })
        }
    }
    catch {
        if ($null -ne $archive) { $archive.Dispose() }
        $stream.Dispose()
        throw
    }
}

function Close-IbrIntuneWin {
    param([AllowNull()][psobject]$Package)
    if ($null -eq $Package) { return }
    foreach ($name in @('EncryptionKey', 'MacKey')) { [Security.Cryptography.CryptographicOperations]::ZeroMemory($Package.Values[$name]) }
    if ($null -ne $Package.Archive) { $Package.Archive.Dispose() }
    $Package.Stream.Dispose()
}

function Read-IbrBlock {
    # Fills the buffer from the stream; returns the number of bytes read (less only at the end).
    param($Stream, [byte[]]$Buffer, [int]$Count)
    $offset = 0
    while ($offset -lt $Count) {
        $read = $Stream.Read($Buffer, $offset, $Count - $offset)
        if ($read -le 0) { break }
        $offset += $read
    }
    return $offset
}

function Read-IbrIntuneWinInfo {
    <#
    .SYNOPSIS
        Identity of a .intunewin file, without its key: PackageId, ContentPrefix (the 48 first bytes
        of the encrypted content, in hexadecimal), setup file and sizes. Quick: the content is not read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    $package = Open-IbrIntuneWin -Path $Path
    try {
        $prefix = [byte[]]::new($script:IbrContentPrefixLength)
        $content = $package.Content.Open()
        try { $read = Read-IbrBlock -Stream $content -Buffer $prefix -Count $prefix.Length } finally { $content.Dispose() }
        $expected = [Convert]::ToHexString($package.Values.Mac) + [Convert]::ToHexString($package.Values.InitializationVector)
        if ($read -ne $prefix.Length -or [Convert]::ToHexString($prefix) -cne $expected) { throw 'the content of the package does not match its Detection.xml.' }
        return [pscustomobject][ordered]@{
            Path = $Path; PackageId = [Convert]::ToHexString($package.Values.Mac).ToLowerInvariant(); ContentPrefix = $expected
            FileName = $package.FileName; SetupFile = $package.SetupFile; Size = $package.Size; SizeEncrypted = [int64]$package.Content.Length
        }
    }
    finally { Close-IbrIntuneWin -Package $package }
}

function Assert-IbrIntuneWinContent {
    <#
    .SYNOPSIS
        Reads the whole content of an open package and throws when it could not be installed: HMAC of
        the encrypted content, decryption with the key of the package, size and SHA-256 of the result,
        and a zip file inside: the key and the digest of Detection.xml alone would only prove each other.
        Nothing is written.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Package)
    $values = $Package.Values
    $hmac = [Security.Cryptography.IncrementalHash]::CreateHMAC([Security.Cryptography.HashAlgorithmName]::SHA256, $values.MacKey)
    $digest = [Security.Cryptography.IncrementalHash]::CreateHash([Security.Cryptography.HashAlgorithmName]::SHA256)
    $aes = [Security.Cryptography.Aes]::Create()
    $aes.Mode = [Security.Cryptography.CipherMode]::CBC
    $aes.Padding = [Security.Cryptography.PaddingMode]::PKCS7
    $decryptor = $aes.CreateDecryptor($values.EncryptionKey, $values.InitializationVector)
    $content = $Package.Content.Open()
    try {
        $prefix = [byte[]]::new($script:IbrContentPrefixLength)
        if ((Read-IbrBlock -Stream $content -Buffer $prefix -Count $prefix.Length) -ne $prefix.Length) { throw 'the content of the package is damaged (too short).' }
        # The HMAC covers the initialization vector and the encrypted data.
        $hmac.AppendData($prefix, 32, 16)
        $remaining = [int64]$Package.Content.Length - $prefix.Length
        if ($remaining -le 0 -or $remaining % 16 -ne 0) { throw 'the content of the package is damaged (length).' }
        $buffer = [byte[]]::new(1048576)
        $plain = [byte[]]::new(1048576 + 16)
        $size = [int64]0
        $isZip = $false
        while ($remaining -gt 0) {
            $count = [int][Math]::Min([int64]$buffer.Length, $remaining)
            if ((Read-IbrBlock -Stream $content -Buffer $buffer -Count $count) -ne $count) { throw 'the content of the package is damaged (too short).' }
            $remaining -= $count
            $hmac.AppendData($buffer, 0, $count)
            if ($remaining -gt 0) {
                $written = $decryptor.TransformBlock($buffer, 0, $count, $plain, 0)
                $digest.AppendData($plain, 0, $written)
                if ($size -eq 0) { $isZip = $written -ge 4 -and [BitConverter]::ToUInt32($plain, 0) -eq 0x04034B50 }
            }
            else {
                try { $last = $decryptor.TransformFinalBlock($buffer, 0, $count) } catch { throw 'the content of the package cannot be decrypted with its key.' }
                $written = $last.Length
                $digest.AppendData($last)
                if ($size -eq 0) { $isZip = $written -ge 4 -and [BitConverter]::ToUInt32($last, 0) -eq 0x04034B50 }
                [Security.Cryptography.CryptographicOperations]::ZeroMemory($last)
            }
            $size += $written
        }
        [Security.Cryptography.CryptographicOperations]::ZeroMemory($plain)
        if ([Convert]::ToHexString($hmac.GetHashAndReset()) -cne [Convert]::ToHexString($values.Mac)) { throw 'the content of the package is damaged (HMAC).' }
        if ([Convert]::ToHexString($digest.GetHashAndReset()) -cne [Convert]::ToHexString($values.FileDigest)) { throw 'the content of the package is not the one of its Detection.xml (digest).' }
        if ($size -ne $Package.Size) { throw 'the content of the package is not the one of its Detection.xml (size).' }
        if (-not $isZip) { throw 'the content of the package cannot be decrypted with its key (no zip file inside).' }
    }
    finally { $content.Dispose(); $decryptor.Dispose(); $aes.Dispose(); $hmac.Dispose(); $digest.Dispose() }
}

function Get-IbrPackageSourceIndex {
    <#
    .SYNOPSIS
        Reads the identity of every .intunewin file of a folder and its subfolders. Returns Packages
        (package id -> list), Count, Installers (the original files, by kind and size: only a
        file that has the size of a published one is read later) and Problems (files or folders that
        cannot be read).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Folder)
    $index = [pscustomobject]@{ Packages = @{}; Count = 0; Installers = @{}; InstallerCount = 0; Problems = [Collections.Generic.List[string]]::new() }
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { $index.Problems.Add("The package folder cannot be reached: $Folder"); return $index }
    $denied = @()
    $files = @(Get-ChildItem -LiteralPath $Folder -Recurse -File -ErrorAction SilentlyContinue -ErrorVariable denied | Where-Object { $_.Extension -eq '.intunewin' -or (Get-IbrInstallerKind -Path $_.Name) } | Sort-Object FullName)
    foreach ($item in @($denied)) { $index.Problems.Add('Folder not read: ' + $item.Exception.Message) }
    foreach ($file in $files) {
        if ($file.Extension -ne '.intunewin') {
            $key = '{0}|{1}' -f (Get-IbrInstallerKind -Path $file.Name), $file.Length
            if (-not $index.Installers.ContainsKey($key)) { $index.Installers[$key] = [Collections.Generic.List[string]]::new() }
            $index.Installers[$key].Add($file.FullName)
            $index.InstallerCount++
            continue
        }
        try { $info = Read-IbrIntuneWinInfo -Path $file.FullName }
        catch { $index.Problems.Add(('File ignored, {0}: {1}' -f $file.FullName, $_.Exception.Message)); continue }
        if (-not $index.Packages.ContainsKey($info.PackageId)) { $index.Packages[$info.PackageId] = [Collections.Generic.List[object]]::new() }
        $index.Packages[$info.PackageId].Add($info)
        $index.Count++
    }
    return $index
}

#endregion

#region Content published in Intune

function Set-IbrContentTransport {
    <#
    .SYNOPSIS
        Replaces the requests to the Azure storage (offline tests): the read of the first bytes of the
        published content, and the upload (Uri, Bytes; returns the HTTP status). The address is checked
        before. $null restores the real requests.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([AllowNull()][scriptblock]$Transport, [AllowNull()][scriptblock]$UploadTransport)
    if ($PSCmdlet.ShouldProcess('Content requests', 'Set the transport')) { $script:IbrContentTransport = $Transport; $script:IbrUploadTransport = $UploadTransport }
}

function New-IbrContentHttpHandler {
    # Requests to the Azure storage: no redirection, no cookie. A proxy that asks for a sign-in gets the one of Windows.
    $handler = [Net.Http.HttpClientHandler]::new()
    $handler.AllowAutoRedirect = $false
    $handler.UseCookies = $false
    $handler.DefaultProxyCredentials = [Net.CredentialCache]::DefaultCredentials
    return $handler
}

function Resolve-IbrContentAddress {
    # Address of a content given by Intune: https and the Azure storage servers only. The message never shows it.
    param([AllowEmptyString()][string]$Uri)
    $parsed = $null
    if (-not [Uri]::TryCreate($Uri, [UriKind]::Absolute, [ref]$parsed) -or $parsed.Scheme -cne 'https' -or -not $parsed.IsDefaultPort -or $parsed.UserInfo -or $parsed.Host -cnotmatch $script:IbrContentHostPattern) {
        throw 'the address of the content given by Intune is not a known Azure storage address; nothing was sent.'
    }
    return $parsed
}

function Read-IbrContentPrefix {
    <#
    .SYNOPSIS
        First 48 bytes of the encrypted content of an app, from the Azure storage of Intune. The
        address comes from Graph: https and the storage servers only, no redirection, and the sign-in
        token is never sent. An error never shows the address, which can give access to the content.
    #>
    param([Parameter(Mandatory = $true)][string]$Uri)
    $parsed = Resolve-IbrContentAddress -Uri $Uri
    if ($null -ne $script:IbrContentTransport) { $bytes = [byte[]](& $script:IbrContentTransport $Uri $script:IbrContentPrefixLength) }
    else {
        $handler = New-IbrContentHttpHandler
        $client = [Net.Http.HttpClient]::new($handler)
        $client.Timeout = [TimeSpan]::FromSeconds(60)
        try {
            $bytes = $null
            for ($attempt = 1; $null -eq $bytes; $attempt++) {
                $request = [Net.Http.HttpRequestMessage]::new([Net.Http.HttpMethod]::Get, $parsed)
                $request.Headers.Range = [Net.Http.Headers.RangeHeaderValue]::new(0, $script:IbrContentPrefixLength - 1)
                $response = $null
                $problem = ''
                $retry = $true
                try {
                    $response = $client.Send($request, [Net.Http.HttpCompletionOption]::ResponseHeadersRead)
                    $status = [int]$response.StatusCode
                    if ($status -in 200, 206) {
                        $buffer = [byte[]]::new($script:IbrContentPrefixLength)
                        $body = $response.Content.ReadAsStream()
                        try { $read = Read-IbrBlock -Stream $body -Buffer $buffer -Count $buffer.Length } finally { $body.Dispose() }
                        $bytes = [byte[]]::new($read)
                        [Array]::Copy($buffer, $bytes, $read)
                    }
                    else { $problem = "HTTP $status"; $retry = $status -in 408, 429 -or $status -ge 500 }
                }
                catch { $problem = $_.Exception.GetBaseException().GetType().Name }
                finally { if ($null -ne $response) { $response.Dispose() }; $request.Dispose() }
                if ($problem -and (-not $retry -or $attempt -ge 3)) { throw "the content published in Intune could not be read from the Azure storage ($problem)." }
                if ($problem) { Start-Sleep -Seconds (2 * $attempt) }
            }
        }
        finally { $client.Dispose(); $handler.Dispose() }
    }
    if ($null -eq $bytes -or $bytes.Length -ne $script:IbrContentPrefixLength) { throw 'the content published in Intune is too short to be identified.' }
    return [Convert]::ToHexString($bytes)
}

function Get-IbrPublishedContent {
    <#
    .SYNOPSIS
        Identity of the content that Intune delivers for an app (GET only): ContentVersion, FileName,
        Size, SizeEncrypted, Manifest, Dependencies (number of files the app needs beside its own) and
        ContentPrefix. Returns nothing when the app has no published content.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$App)
    $id = Get-IbrPropertyText -InputObject $App -Path 'id'
    $version = Get-IbrPropertyText -InputObject $App -Path 'committedContentVersion'
    if (-not $version -or $version -eq '0') { return $null }
    foreach ($value in @($id, $version)) { if ($value -notmatch '^[A-Za-z0-9-]+$') { throw 'the app id or the content version is not usable.' } }
    $root = '{0}/{1}/files' -f (Get-IbrContentVersionPath -AppPath "/deviceAppManagement/mobileApps/$id" -ODataType (Get-IbrPropertyText $App '@odata.type')), $version
    $committed = @(Get-IbrGraphCollection -Uri $root -Step "Content files $id" | Where-Object { (Get-IbrPropertyText $_ 'isCommitted') -eq 'True' })
    $files = @($committed | Where-Object { (Get-IbrPropertyText $_ 'isDependency') -ne 'True' })
    if ($files.Count -ne 1) { throw ('Intune gives {0} published files for this app, one is expected.' -f $files.Count) }
    $fileId = Get-IbrPropertyText $files[0] 'id'
    if ($fileId -notmatch '^[A-Za-z0-9-]+$') { throw 'the id of the content file is not usable.' }
    $file = Read-IbrContentFile -Uri "$root/$fileId" -Step "Content file $id"
    return [pscustomobject][ordered]@{
        ContentVersion = $version; FileName = $file.Name; Size = $file.Size; SizeEncrypted = $file.SizeEncrypted
        Manifest = $file.Manifest; Dependencies = $committed.Count - $files.Count; ContentPrefix = $file.ContentPrefix
    }
}

#endregion

#region Library

function Get-IbrPackageFolder {
    param([Parameter(Mandatory = $true)][string]$StoreRoot, [Parameter(Mandatory = $true)][string]$TenantId)
    return (Join-Path $StoreRoot (Get-IbrSafeFileName -Name $TenantId -MaxLength 120))
}

function Get-IbrStoredPackageFile {
    <#
    .SYNOPSIS
        Files of the library for one package id, whatever the password or the certificate.
    #>
    param([Parameter(Mandatory = $true)][string]$Folder, [Parameter(Mandatory = $true)][string]$PackageId)
    if ($PackageId -cnotmatch '^[0-9a-f]{64}$') { throw 'The package id is not valid.' }
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { return }
    return @(Get-ChildItem -LiteralPath $Folder -File -Filter ($PackageId + '*' + $script:IbrPackageExtension) | Where-Object { $_.Name -match ('^' + $PackageId + '(-\d+)?\.ibrpkg$') } | Sort-Object { $_.Name.Length }, Name)
}

function Open-IbrStoredPackage {
    <#
    .SYNOPSIS
        Opens a package of the library after a complete check: every chunk authenticated, SHA-256 of the
        file (the one of the backup when Sha256 is given), package id, and the content itself
        (Assert-IbrIntuneWinContent, or Open-IbrInstaller for an original file). Same result as
        Open-IbrIntuneWin, with Sha256. No plaintext is written. The caller closes it with
        Close-IbrIntuneWin.
    #>
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][string]$PackageId, [AllowNull()][psobject]$Protection, [AllowEmptyString()][string]$Sha256 = '', [ValidateSet('IntuneWin', 'Msi', 'Msix', 'Pkg', 'Dmg', 'Ipa', 'Apk')][string]$Kind = 'IntuneWin', [string]$FileName = '', [string]$Manifest = '')
    $file = Open-IbrProtectedFile -Path $Path -Protection $Protection
    $package = $null
    $checked = $false
    try {
        $actual = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([IO.Stream]$file.Stream))
        if ($Sha256 -and $actual -ne $Sha256) { throw 'The file is not the package of the backup (SHA-256).' }
        if ($Kind -eq 'IntuneWin') {
            $file.Stream.Position = 0
            $package = Open-IbrIntuneWin -Stream $file.Stream
            if ([Convert]::ToHexString($package.Values.Mac).ToLowerInvariant() -cne $PackageId) { throw 'The file holds another package.' }
            Assert-IbrIntuneWinContent -Package $package
        }
        else {
            if ($actual.ToLowerInvariant() -cne $PackageId) { throw 'The file holds another package.' }
            $package = Open-IbrInstaller -Stream $file.Stream -Kind $Kind -Sha256 $actual -FileName $FileName -Manifest $Manifest
        }
        $package | Add-Member -NotePropertyName Sha256 -NotePropertyValue $actual
        $checked = $true
        return $package
    }
    finally { if (-not $checked) { Close-IbrIntuneWin -Package $package; $file.Stream.Dispose() } }
}

function Open-IbrBackupPackage {
    <#
    .SYNOPSIS
        Opens the package that a backup says it saved for an app (one entry of packages.json), after the
        complete check of Open-IbrStoredPackage. Throws when no file of the library is this package.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$Entry, [Parameter(Mandatory = $true)][string]$StoreRoot, [Parameter(Mandatory = $true)][string]$TenantId, [AllowNull()][psobject]$Protection)
    $packageId = Get-IbrPropertyText $Entry 'packageId'
    $sha256 = Get-IbrPropertyText $Entry 'sha256'
    if ((Get-IbrPropertyText $Entry 'status') -ne 'Saved' -or $sha256 -notmatch '^[0-9A-Fa-f]{64}$') { throw 'The backup has no saved package for this app.' }
    $kind = Get-IbrPackageKind -ODataType (Get-IbrPropertyText $Entry 'odataType')
    $details = if ($kind -and $kind -ne 'IntuneWin') { @{ Kind = $kind; FileName = (Get-IbrPropertyText $Entry 'fileName'); Manifest = (Get-IbrPropertyText $Entry 'manifest') } } else { @{} }
    $problem = 'The package is not in the library.'
    foreach ($file in @(Get-IbrStoredPackageFile -Folder (Get-IbrPackageFolder -StoreRoot $StoreRoot -TenantId $TenantId) -PackageId $packageId)) {
        try {
            $package = Open-IbrStoredPackage -Path $file.FullName -PackageId $packageId -Protection $Protection -Sha256 $sha256 @details
            $package | Add-Member -NotePropertyName Path -NotePropertyValue $file.FullName
            return $package
        }
        catch { $problem = $_.Exception.Message }
    }
    throw $problem
}

function Find-IbrStoredPackage {
    <#
    .SYNOPSIS
        First file of the library that holds the package and that the protection opens, or nothing. The
        file is read completely (Open-IbrStoredPackage): its readable header alone proves nothing.
    #>
    param([Parameter(Mandatory = $true)][string]$Folder, [Parameter(Mandatory = $true)][string]$PackageId, [AllowNull()][psobject]$Protection, [string]$Kind = 'IntuneWin')
    foreach ($file in @(Get-IbrStoredPackageFile -Folder $Folder -PackageId $PackageId)) {
        $check = Test-IbrProtectedFile -Path $file.FullName -Protection $Protection -Quick
        $problem = $check.Error
        if ($check.Valid) {
            $package = $null
            try {
                $package = Open-IbrStoredPackage -Path $file.FullName -PackageId $PackageId -Protection $Protection -Kind $Kind
                return [pscustomobject]@{ Path = $file.FullName; Sha256 = $package.Sha256 }
            }
            catch { $problem = $_.Exception.Message }
            finally { Close-IbrIntuneWin -Package $package }
        }
        if ($check.Reason -notin @('WrongKey', 'NoKey')) { Write-IbrLog ('Package library: {0} is damaged and is not used: {1}' -f $file.FullName, $problem) -Level WARN }
    }
    return $null
}

function New-IbrStoredPackagePath {
    # First free name of the library for a package: nothing is ever written over.
    param([Parameter(Mandatory = $true)][string]$Folder, [Parameter(Mandatory = $true)][string]$PackageId)
    $path = Join-Path $Folder ($PackageId + $script:IbrPackageExtension)
    for ($number = 2; Test-Path -LiteralPath $path; $number++) { $path = Join-Path $Folder ('{0}-{1}{2}' -f $PackageId, $number, $script:IbrPackageExtension) }
    return $path
}

function New-IbrStoredPackageMetadata {
    # The header can be read without the key: nothing secret in it. It is authenticated with the content.
    param([string]$PackageId, [string]$Sha256, [string]$AppId, [string]$SetupFile)
    return [ordered]@{ kind = 'IntunePackage'; packageId = $PackageId; sha256 = $Sha256; appId = $AppId; setupFile = $SetupFile; savedUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture) }
}

function Save-IbrPackage {
    <#
    .SYNOPSIS
        Checks a .intunewin file completely, then writes it encrypted to the library. The file stays
        open, protected against changes, from the check to the end of the copy.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Info, [Parameter(Mandatory = $true)][string]$Folder, [Parameter(Mandatory = $true)][psobject]$Protection, [string]$AppId = '')
    $package = Open-IbrIntuneWin -Path $Info.Path
    try {
        if ([Convert]::ToHexString($package.Values.Mac).ToLowerInvariant() -cne $Info.PackageId) { throw 'the file changed since it was listed.' }
        try { Assert-IbrIntuneWinContent -Package $package }
        catch { $_.Exception.Data['IbrPackageDamaged'] = $true; throw }
        $package.Stream.Position = 0
        $sha256 = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($package.Stream))
        [void][IO.Directory]::CreateDirectory($Folder)
        $path = New-IbrStoredPackagePath -Folder $Folder -PackageId $Info.PackageId
        $metadata = New-IbrStoredPackageMetadata -PackageId $Info.PackageId -Sha256 $sha256 -AppId $AppId -SetupFile $Info.SetupFile
        Protect-IbrFile -InputStream $package.Stream -Protection $Protection -DestinationPath $path -Metadata $metadata -Confirm:$false
        return [pscustomobject]@{ Path = $path; Sha256 = $sha256 }
    }
    finally { Close-IbrIntuneWin -Package $package }
}

function Get-IbrStoredPackageHeader {
    # Readable headers of the library: package id, app, identity. Only used to choose which file to open and
    # for a message: what a header says counts once its file was opened (Open-IbrStoredPackage).
    param([Parameter(Mandatory = $true)][string]$Folder)
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { return }
    foreach ($file in @(Get-ChildItem -LiteralPath $Folder -File -Filter ('*' + $script:IbrPackageExtension) | Sort-Object Name)) {
        try { $metadata = (Read-IbrArchiveHeader -Path $file.FullName).metadata } catch { Write-Verbose ('Header not read: ' + $file.Name); continue }
        [pscustomobject]@{ PackageId = (Get-IbrPropertyText $metadata 'packageId'); AppId = (Get-IbrPropertyText $metadata 'appId'); Size = (Get-IbrPropertyText $metadata 'plainLength'); Identity = $(if ($metadata.PSObject.Properties['identity']) { $metadata.identity }) }
    }
}

function Find-IbrInstallerPackage {
    <#
    .SYNOPSIS
        File of the library that is the original file of an app, or nothing. The identity in the header is
        authenticated when the file is opened. Different files that match are never chosen between: throws.
    #>
    param([Parameter(Mandatory = $true)][psobject]$App, [Parameter(Mandatory = $true)][psobject]$Published, [Parameter(Mandatory = $true)][string]$Kind, [Parameter(Mandatory = $true)][string]$Folder, [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Header, [AllowNull()][psobject]$Protection,
        # Receives the matching files that this password or certificate does not open: never used, only compared with a file of the package folder.
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][Collections.Generic.List[object]]$Unopened)
    $names = @($Published.FileName, (Get-IbrPropertyText $App 'fileName'))
    $matching = @{ Identity = [Collections.Generic.List[string]]::new(); Name = [Collections.Generic.List[string]]::new() }
    foreach ($line in $Header) {
        if ($null -eq $line.Identity -or $line.PackageId -cnotmatch '^[0-9a-f]{64}$' -or $line.Size -ne [string]$Published.Size -or (Get-IbrPropertyText $line.Identity 'Kind') -ne $Kind) { continue }
        $match = Get-IbrInstallerMatch -Identity $line.Identity -App $App -Manifest $Published.Manifest -FileName $names
        if ($match -and $line.PackageId -notin $matching[$match]) { $matching[$match].Add($line.PackageId) }
    }
    # A file that carries the name of the published one counts too, even when another one names the app.
    $good = @(foreach ($id in @(@($matching.Identity) + @($matching.Name) | Select-Object -Unique)) {
            $match = if ($id -in $matching.Identity) { 'Identity' } else { 'Name' }
            $stored = Find-IbrStoredPackage -Folder $Folder -PackageId $id -Protection $Protection -Kind $Kind
            if ($null -ne $stored) { [pscustomobject]@{ PackageId = $id; Path = $stored.Path; Sha256 = $stored.Sha256; Match = $match; Signer = (Get-IbrPropertyText (Read-IbrArchiveHeader -Path $stored.Path).metadata 'identity.Signer'); Signature = (Get-IbrPropertyText (Read-IbrArchiveHeader -Path $stored.Path).metadata 'identity.Signature'); Manifest = (Get-IbrPropertyText (Read-IbrArchiveHeader -Path $stored.Path).metadata 'identity.Manifest') } }
            else {
                $identity = @($Header | Where-Object { $_.PackageId -ceq $id })[0].Identity
                $Unopened.Add([pscustomobject]@{ PackageId = $id; Path = ($id + $script:IbrPackageExtension); Match = $match; Signer = (Get-IbrPropertyText $identity 'Signer'); Signature = (Get-IbrPropertyText $identity 'Signature') })
            }
        })
    if ($good.Count -gt 1) {
        # The candidates go with the error: the file of the package folder is compared with them.
        $problem = [InvalidOperationException]::new(('{0} different files of the library match this app: {1}. The published one cannot be told: put it in the package folder, which decides.' -f $good.Count, (@($good | ForEach-Object { Split-Path $_.Path -Leaf }) -join ', ')))
        $problem.Data['IbrLibraryFiles'] = $good
        throw $problem
    }
    if ($good.Count -eq 1) { return $good[0] }
}

function Find-IbrInstallerFile {
    <#
    .SYNOPSIS
        Finds the original file of an app among the files of the package folder that have its
        exact size: PackageId, Sha256, Path, Identity and Match. Returns nothing when no file is this app.
        Different files that match are never chosen between: throws.
    #>
    param([Parameter(Mandatory = $true)][psobject]$App, [Parameter(Mandatory = $true)][psobject]$Published, [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Path)
    $names = @($Published.FileName, (Get-IbrPropertyText $App 'fileName'))
    $matching = @{ Identity = [ordered]@{}; Name = [ordered]@{} }
    foreach ($candidate in $Path) {
        $stream = $null
        try {
            # Kept open: nobody changes the file between its identity and its copy.
            $stream = [IO.File]::Open($candidate, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
            $identity = Read-IbrInstallerIdentity -Path $candidate
            if ($stream.Length -ne $Published.Size) { continue }
            $match = Get-IbrInstallerMatch -Identity $identity -App $App -Manifest $Published.Manifest -FileName $names
            if (-not $match) { continue }
            # A file changed after its signature is refused.
            $signature = Get-IbrInstallerSigner -Path $candidate
            $identity | Add-Member -NotePropertyMembers @{ Signer = $signature.Name; Signature = $signature.Status }
            $matching[$match][[Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([IO.Stream]$stream))] = [pscustomobject]@{ Path = $candidate; Identity = $identity }
        }
        catch { Write-IbrLog ('Packages: file ignored, {0}: {1}' -f $candidate, $_.Exception.Message) -Level WARN }
        finally { if ($null -ne $stream) { $stream.Dispose() } }
    }
    # Two different files are never chosen between, even when only one of them names the app.
    $found = [ordered]@{}
    foreach ($way in 'Identity', 'Name') { foreach ($hash in $matching[$way].Keys) { if (-not $found.Contains($hash)) { $found[$hash] = $matching[$way][$hash] } } }
    if ($found.Count -eq 0) { return }
    if ($found.Count -gt 1) { throw ('{0} different files match this app and have its exact size: {1}. Keep only the published one in the package folder.' -f $found.Count, (@($found.Values | ForEach-Object Path) -join ', ')) }
    $sha256 = @($found.Keys)[0]
    $file = $found[$sha256]
    return [pscustomobject]@{ PackageId = $sha256.ToLowerInvariant(); Sha256 = $sha256; Path = $file.Path; Identity = $file.Identity; Match = $(if ($matching.Identity.Contains($sha256)) { 'Identity' } else { 'Name' }) }
}

function Save-IbrInstaller {
    <#
    .SYNOPSIS
        Writes the original file of an app (Find-IbrInstallerFile) encrypted to the library, or finds it
        there again.
    #>
    param([Parameter(Mandatory = $true)][psobject]$App, [Parameter(Mandatory = $true)][psobject]$Published, [Parameter(Mandatory = $true)][string]$Kind, [Parameter(Mandatory = $true)][psobject]$File, [Parameter(Mandatory = $true)][string]$Folder, [Parameter(Mandatory = $true)][psobject]$Protection)
    $sha256 = $File.Sha256
    $packageId = $File.PackageId
    $result = [pscustomobject]@{ PackageId = $packageId; Path = ''; Sha256 = $sha256; Match = $File.Match; Signer = $File.Identity.Signer; Signature = $File.Identity.Signature; Manifest = $File.Identity.Manifest; Added = $false }
    $kept = Find-IbrStoredPackage -Folder $Folder -PackageId $packageId -Protection $Protection -Kind $Kind
    if ($null -ne $kept) { $result.Path = $kept.Path; return $result }
    $stream = [IO.File]::Open($file.Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try {
        if ([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([IO.Stream]$stream)) -cne $sha256) { throw 'the file changed while it was read.' }
        Write-IbrLog ('Packages: {0}: saving {1} ({2:N0} bytes).' -f (Get-IbrObjectDisplayName $App), $file.Path, $stream.Length)
        [void][IO.Directory]::CreateDirectory($Folder)
        $target = New-IbrStoredPackagePath -Folder $Folder -PackageId $packageId
        $metadata = New-IbrStoredPackageMetadata -PackageId $packageId -Sha256 $sha256 -AppId (Get-IbrPropertyText $App 'id') -SetupFile $Published.FileName
        if ($Kind -eq 'Pkg') {
            # The header has a limited size: the ids of this app first.
            $ids = @(Get-IbrMacAppId -App $App | ForEach-Object Id)
            $file.Identity.Packages = @(@($file.Identity.Packages | Sort-Object { ([string]$_).Split('|')[0] -cnotin $ids }) | Select-Object -First 100)
            $file.Identity.Apps = @(@($file.Identity.Apps | Sort-Object { $_ -cnotin $ids }) | Select-Object -First 100)
        }
        $metadata['identity'] = $file.Identity
        Protect-IbrFile -InputStream $stream -Protection $Protection -DestinationPath $target -Metadata $metadata -Confirm:$false
    }
    finally { $stream.Dispose() }
    $result.Path = $target
    $result.Added = $true
    return $result
}

function Assert-IbrInstallerReplacement {
    # The file of the package folder is used instead of the ones of the library only when it is recognized and signed at least as well.
    param([Parameter(Mandatory = $true)][psobject]$File, [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Library)
    foreach ($kept in $Library) {
        $problem = if ($File.Match -eq 'Name' -and $kept.Match -eq 'Identity') { 'it is recognized by its name only' }
        elseif ($kept.Signature -eq 'Trusted' -and $File.Identity.Signature -ne 'Trusted') { 'it has no trusted signature' }
        elseif ($kept.Signature -eq 'Trusted' -and $File.Identity.Signer -cne $kept.Signer) { 'another publisher signed it ({0} instead of {1})' -f $File.Identity.Signer, $kept.Signer }
        else { '' }
        if ($problem) { throw ('{0} matches this app, but {1}, and the library keeps another file that matches: {2}. Nothing was chosen. Check the file; if it is the published one, move the other one out of the library.' -f $File.Path, $problem, (Split-Path $kept.Path -Leaf)) }
    }
}

function Save-IbrAppPackage {
    <#
    .SYNOPSIS
        Saves the packages of the apps of a backup in the library and returns one entry per app, with
        its status:
          Saved         the published package is in the library, and the key of the backup opens it
          Missing       no file of the package folder is the published package
          Outdated      same, but the library keeps an older package of this app
          Damaged       the published package was found, but its content is damaged
          NotSaved      the published package was found, but the library could not be written
          NotChecked    the published content could not be identified
          NoContent     the app has no published content
          NotSupported  a type of app whose file this version cannot keep, or an MSIX app with dependency
                        packages
        match says how the file was recognized: Content (proof on the published content), Identity
        (identity written in the original file and exact size) or Name (DMG, and PKG that does not name
        the app: file name and exact size only).
        A problem with one app never stops the others.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$App,
        [Parameter(Mandatory = $true)][string]$StoreRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $true)][psobject]$Protection,
        # Folder with the .intunewin and original files; '' uses only the library.
        [AllowEmptyString()][string]$SourceFolder = '',
        # Called with a short text before each app.
        [AllowNull()][scriptblock]$Progress = $null
    )
    $folder = Get-IbrPackageFolder -StoreRoot $StoreRoot -TenantId $TenantId
    $entries = [Collections.Generic.List[object]]::new()
    $problems = [Collections.Generic.List[string]]::new()
    $index = $null
    $headers = $null
    if ($SourceFolder -and $null -ne $Progress) { & $Progress 'reading the folder of the package files' }
    if ($SourceFolder -and @($App | Where-Object { Get-IbrPackageKind -ODataType (Get-IbrPropertyText $_ '@odata.type') }).Count -gt 0) {
        $index = Get-IbrPackageSourceIndex -Folder $SourceFolder
        foreach ($problem in $index.Problems) { $problems.Add($problem); Write-IbrLog ('Packages: ' + $problem) -Level WARN }
        Write-IbrLog ('Packages: {0} .intunewin file(s) read in {1}, {2} other app file(s) listed.' -f $index.Count, $SourceFolder, $index.InstallerCount)
    }
    foreach ($item in @($App)) {
        $appId = Get-IbrPropertyText $item 'id'
        $entry = [pscustomobject][ordered]@{
            appId = $appId; displayName = (Get-IbrObjectDisplayName $item); odataType = (Get-IbrPropertyText $item '@odata.type'); displayVersion = (Get-IbrPropertyText $item 'displayVersion')
            contentVersion = ''; fileName = (Get-IbrPropertyText $item 'fileName'); setupFile = (Get-IbrPropertyText $item 'setupFilePath'); sizeEncrypted = [int64]0
            status = ''; packageId = ''; packageFile = ''; sha256 = ''; match = ''; signature = ''; manifest = ''; message = ''
        }
        $entries.Add($entry)
        if ($null -ne $Progress) { & $Progress ('app {0} of {1}: {2}' -f $entries.Count, @($App).Count, $entry.displayName) }
        $kind = Get-IbrPackageKind -ODataType $entry.odataType
        if (-not $kind) {
            $entry.status = 'NotSupported'; $entry.message = 'This type of app is not supported: keep its original file yourself.'
            continue
        }
        try {
            $content = Get-IbrPublishedContent -App $item
            if ($null -eq $content) { $entry.status = 'NoContent'; $entry.message = 'The app has no published content.'; continue }
            $entry.contentVersion = $content.ContentVersion
            $entry.sizeEncrypted = $content.SizeEncrypted
            if ($content.FileName) { $entry.fileName = $content.FileName }
            if ($kind -eq 'IntuneWin') { $packageId = $content.ContentPrefix.Substring(0, 64).ToLowerInvariant(); $entry.packageId = $packageId }
            else {
                if ($content.Dependencies -gt 0) { $entry.status = 'NotSupported'; $entry.message = ('The app has {0} dependency package(s), which this version does not keep: keep the original files yourself.' -f $content.Dependencies); continue }
                if ($content.Size -le 0) { throw 'Intune does not give the size of the published file.' }
                if (-not $entry.setupFile) { $entry.setupFile = $entry.fileName }
            }
        }
        catch { $entry.status = 'NotChecked'; $entry.message = 'Not checked: ' + $_.Exception.Message; Write-IbrLog ('Packages: {0}: {1}' -f $entry.displayName, $entry.message) -Level WARN; continue }

        $stored = $null
        $failure = ''
        $library = @()
        $unopened = [Collections.Generic.List[object]]::new()
        try {
            if ($kind -ne 'IntuneWin') {
                if ($null -eq $headers) { $headers = @(Get-IbrStoredPackageHeader -Folder $folder) }
                $stored = Find-IbrInstallerPackage -App $item -Published $content -Kind $kind -Folder $folder -Header $headers -Protection $Protection -Unopened $unopened
            }
            else { $stored = Find-IbrStoredPackage -Folder $folder -PackageId $packageId -Protection $Protection }
            if ($null -ne $stored) { $entry.message = 'Already in the library.'; $library = @($stored) }
        }
        catch { $failure = $_.Exception.Message; if ($_.Exception.Data.Contains('IbrLibraryFiles')) { $library = @($_.Exception.Data['IbrLibraryFiles']) } }
        if ($kind -ne 'IntuneWin') {
            $sizeKey = '{0}|{1}' -f $kind, $content.Size
            # The package folder decides: an older file of the library can have the same version and the same size.
            # A library that cannot be read is not replaced.
            if ($null -ne $index -and $index.Installers.ContainsKey($sizeKey) -and (-not $failure -or $library.Count -gt 0)) {
                try {
                    $file = Find-IbrInstallerFile -App $item -Published $content -Path $index.Installers[$sizeKey].ToArray()
                    if ($null -ne $file -and ($null -eq $stored -or $stored.PackageId -cne $file.PackageId)) {
                        $other = @(@($library) + $unopened.ToArray() | Where-Object { $_.PackageId -cne $file.PackageId })
                        Assert-IbrInstallerReplacement -File $file -Library $other
                        $stored = Save-IbrInstaller -App $item -Published $content -Kind $kind -File $file -Folder $folder -Protection $Protection
                        if ($stored.Added) { $headers = $null }
                        $entry.message = if ($stored.Added) { 'Saved from the package folder.' } else { 'Already in the library.' }
                        if ($other.Count -gt 0) { $entry.message += ' The library also keeps another file that matches this app: the one of the package folder is used, check that it is the published file.'; Write-IbrLog ('Packages: {0}: {1}' -f $entry.displayName, $entry.message) -Level WARN }
                    }
                }
                catch { $stored = $null; $entry.status = 'NotSaved'; $entry.message = $_.Exception.Message; Write-IbrLog ('Packages: {0}: {1}' -f $entry.displayName, $entry.message) -Level WARN }
            }
            if ($null -ne $stored) {
                $entry.message += $(if ($stored.Match -eq 'Name') { ' Recognized by its name and its exact size only: check that it is the published file.' } elseif ($kind -eq 'Msi') { ' Recognized by its product code, its version and its exact size.' } elseif ($kind -eq 'Msix') { ' Recognized by its identity, its publisher, its version and its exact size.' } else { ' Recognized by its app id, its version and its exact size.' })
                $entry.signature = $stored.Signature
                $entry.message += switch ($stored.Signature) {
                    'Trusted' { ' Signed by {0}.' -f $stored.Signer }
                    'NotTrusted' { ' This computer does not trust its signature (name given: {0}): check the file.' -f $stored.Signer }
                    'None' { ' Not signed.' }
                    default { ' Its signature is not checked by the tool.' }
                }
                if ($stored.Match -eq 'Name' -or $stored.Signature -eq 'NotTrusted') { Write-IbrLog ('Packages: {0}: {1}' -f $entry.displayName, $entry.message) -Level WARN }
                $entry.packageId = $stored.PackageId
                # The manifest given by Intune first: it is the one of the published file.
                $entry.manifest = if ($content.Manifest) { $content.Manifest } else { $stored.Manifest }
            }
        }
        elseif ($null -eq $stored -and $null -ne $index -and $index.Packages.ContainsKey($packageId)) {
            # Same HMAC and same initialization vector as the content published in Intune.
            foreach ($candidate in @($index.Packages[$packageId] | Where-Object { $_.ContentPrefix -ceq $content.ContentPrefix })) {
                try {
                    Write-IbrLog ('Packages: {0}: saving {1} ({2:N0} bytes).' -f $entry.displayName, $candidate.Path, $candidate.SizeEncrypted)
                    $stored = Save-IbrPackage -Info $candidate -Folder $folder -Protection $Protection -AppId $appId
                    $entry.message = 'Saved from the package folder.'
                    break
                }
                catch {
                    $damaged = $_.Exception.Data.Contains('IbrPackageDamaged')
                    $entry.status = if ($damaged) { 'Damaged' } else { 'NotSaved' }
                    $entry.message = ('{0}: {1}' -f $candidate.Path, $_.Exception.Message)
                    Write-IbrLog ('Packages: {0}: {1}' -f $entry.displayName, $entry.message) -Level WARN
                }
            }
        }
        if ($null -ne $stored) {
            $entry.status = 'Saved'
            $entry.match = if ($kind -eq 'IntuneWin') { 'Content' } else { $stored.Match }
            $entry.packageFile = Split-Path -Path $stored.Path -Leaf
            $entry.sha256 = $stored.Sha256
            continue
        }
        if ($entry.status) { continue }
        if ($failure) {
            $entry.status = 'NotChecked'
            # Two matching files: the library was read, the message gives the cause itself.
            $entry.message = if ($library.Count -gt 0) { $failure } else { 'The library cannot be read: ' + $failure }
            continue
        }
        if ($null -eq $headers) { $headers = @(Get-IbrStoredPackageHeader -Folder $folder) }
        $wanted = if ($kind -eq 'IntuneWin') { 'Find the .intunewin file published for this app (setup file {0}, {1:N0} bytes encrypted) and put it in the package folder.' -f $(if ($entry.setupFile) { $entry.setupFile } else { 'unknown' }), $entry.sizeEncrypted }
        else { 'Find the original file published for this app ({0}, version {1}, exactly {2:N0} bytes) and put it in the package folder.' -f $entry.fileName, $(foreach ($name in 'productVersion', 'primaryBundleVersion', 'versionName', 'versionNumber', 'buildNumber', 'identityVersion') { $text = Get-IbrPropertyText $item $name; if ($text) { $text; break } }), $content.Size }
        if ($appId -in @($headers | ForEach-Object AppId)) { $entry.status = 'Outdated'; $entry.message = 'The library keeps an older package of this app, not the published one. ' + $wanted }
        else { $entry.status = 'Missing'; $entry.message = $wanted }
    }
    return [pscustomobject]@{ Entries = $entries.ToArray(); Problems = $problems.ToArray() }
}

function Test-IbrPackageLibrary {
    <#
    .SYNOPSIS
        Checks that every package a backup says it saved is still in the library: each file is read and
        checked completely (Open-IbrStoredPackage) and compared with the SHA-256 of the backup.
        Returns one line per package: PackageId, Apps, Valid, Path and Error.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Entry,
        [Parameter(Mandatory = $true)][string]$StoreRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [AllowNull()][psobject]$Protection
    )
    foreach ($group in @($Entry | Where-Object { (Get-IbrPropertyText $_ 'status') -eq 'Saved' } | Group-Object { Get-IbrPropertyText $_ 'packageId' })) {
        $line = [pscustomobject][ordered]@{ PackageId = $group.Name; Apps = @($group.Group | ForEach-Object { Get-IbrPropertyText $_ 'displayName' }); Valid = $false; Path = ''; Error = 'The package is not in the library.' }
        $package = $null
        try {
            $package = Open-IbrBackupPackage -Entry $group.Group[0] -StoreRoot $StoreRoot -TenantId $TenantId -Protection $Protection
            $line.Valid = $true; $line.Path = $package.Path; $line.Error = ''
        }
        catch { $line.Error = $_.Exception.Message }
        finally { Close-IbrIntuneWin -Package $package }
        $line
    }
}

#endregion

#region Upload

function Read-IbrContentFile {
    # One content file of an app, with the first bytes of its content (GET only). Only this read returns the address.
    param([Parameter(Mandatory = $true)][string]$Uri, [Parameter(Mandatory = $true)][string]$Step)
    $file = Invoke-IbrGraphRequest -Method GET -Uri $Uri -Step $Step
    $address = Get-IbrPropertyText $file 'azureStorageUri'
    if (-not $address) { throw 'Intune does not give the address of the content.' }
    return [pscustomobject]@{ Name = (Get-IbrPropertyText $file 'name'); Size = [int64]('0' + (Get-IbrPropertyText $file 'size')); Manifest = (Get-IbrPropertyText $file 'manifest'); SizeEncrypted = [int64]('0' + (Get-IbrPropertyText $file 'sizeEncrypted')); ContentPrefix = (Read-IbrContentPrefix -Uri $address) }
}

function Wait-IbrPoll {
    # Wait between two reads; no wait in the offline tests (SleepMultiplier 0).
    param([double]$Seconds = $script:IbrPollSeconds)
    $milliseconds = [int]($Seconds * 1000 * [double](Get-IbrGraphSettings).SleepMultiplier)
    if ($milliseconds -gt 0) { Start-Sleep -Milliseconds $milliseconds }
}

function Wait-IbrContentFileState {
    # Reads a content file until Intune gives the wanted state. The messages never show the address of the content.
    param([Parameter(Mandatory = $true)][string]$Uri, [Parameter(Mandatory = $true)][string]$Success, [Parameter(Mandatory = $true)][string]$Step)
    $state = ''
    for ($read = 1; $read -le $script:IbrPollCount; $read++) {
        $file = Invoke-IbrGraphRequest -Method GET -Uri $Uri -Step $Step
        $state = Get-IbrPropertyText $file 'uploadState'
        if ($state -eq $Success) { return $file }
        if ($state -match '(Failed|TimedOut)$' -or $state -eq 'error') { throw ('Intune answered {0} ({1}).' -f $state, $Step) }
        Wait-IbrPoll
    }
    throw ('Intune did not answer {0} in time ({1}); last state: {2}.' -f $Success, $Step, $state)
}

function Send-IbrBlobRequest {
    <#
    .SYNOPSIS
        Sends one PUT to the Azure storage of Intune (a block or the list of blocks) and returns its HTTP
        status. Network errors and busy answers are sent again: a block has its own name, so sending it
        twice changes nothing. The sign-in token is never sent; no message shows the address.
    #>
    param([AllowNull()][Net.Http.HttpClient]$Client, [Parameter(Mandatory = $true)][string]$Address, [Parameter(Mandatory = $true)][string]$Query, [Parameter(Mandatory = $true)][byte[]]$Bytes, [Parameter(Mandatory = $true)][string]$Label)
    [void](Resolve-IbrContentAddress -Uri $Address)
    $uri = $Address + $(if ($Address.Contains('?')) { '&' } else { '?' }) + $Query
    for ($attempt = 1; ; $attempt++) {
        $status = 0
        $problem = ''
        try {
            if ($null -ne $script:IbrUploadTransport) { $status = [int](& $script:IbrUploadTransport $uri $Bytes) }
            else {
                $request = [Net.Http.HttpRequestMessage]::new([Net.Http.HttpMethod]::Put, [Uri]$uri)
                $response = $null
                try {
                    $request.Headers.Add('x-ms-version', '2020-10-02')
                    $request.Content = [Net.Http.ByteArrayContent]::new($Bytes)
                    $response = $Client.Send($request, [Net.Http.HttpCompletionOption]::ResponseHeadersRead)
                    $status = [int]$response.StatusCode
                }
                finally { if ($null -ne $response) { $response.Dispose() }; $request.Dispose() }
            }
            if (($status -ge 200 -and $status -lt 300) -or $status -eq 403) { return $status }
            $problem = "HTTP $status"
        }
        catch { $problem = $_.Exception.GetBaseException().GetType().Name }
        if (($status -ne 0 -and $status -notin 408, 429 -and $status -lt 500) -or $attempt -ge 6) { throw ('the package could not be sent to the Azure storage of Intune ({0}, {1}).' -f $Label, $problem) }
        Write-IbrLog ('Package upload: {0}: {1}, attempt {2} of 6.' -f $Label, $problem, $attempt) -Level WARN
        Wait-IbrPoll -Seconds ([Math]::Min(60, 5 * $attempt))
    }
}

function Send-IbrPackageContent {
    # Sends the encrypted content of an open package in blocks, then the list of the blocks.
    param([Parameter(Mandatory = $true)][psobject]$Package, [Parameter(Mandatory = $true)][string]$Address, [Parameter(Mandatory = $true)][string]$FileUri, [Parameter(Mandatory = $true)][string]$Label, [AllowNull()][scriptblock]$Progress)
    $state = @{ Address = $Address }
    $handler = New-IbrContentHttpHandler
    $client = [Net.Http.HttpClient]::new($handler)
    $client.Timeout = [TimeSpan]::FromMinutes(15)
    $send = {
        param([string]$Query, [byte[]]$Bytes, [string]$Part)
        for ($renewal = 0; ; $renewal++) {
            if ((Send-IbrBlobRequest -Client $client -Address $state.Address -Query $Query -Bytes $Bytes -Label $Part) -ne 403) { return }
            if ($renewal -ge 2) { throw ('the Azure storage of Intune refuses the package ({0}, HTTP 403).' -f $Part) }
            # The address is only valid for some minutes: Intune gives a new one and the upload goes on.
            Write-IbrLog ('Package upload: {0}: address no longer valid, a new one is asked to Intune.' -f $Part)
            [void](Invoke-IbrGraphRequest -Method POST -Uri "$FileUri/renewUpload" -Body ([pscustomobject]@{}) -Step 'Renew upload')
            $state.Address = Get-IbrPropertyText (Wait-IbrContentFileState -Uri $FileUri -Success 'azureStorageUriRenewalSuccess' -Step 'Renew upload') 'azureStorageUri'
        }
    }
    $total = [int64]$Package.Content.Length
    $count = [int][Math]::Ceiling([decimal]$total / $script:IbrUploadBlockSize)
    $list = [Text.StringBuilder]::new('<?xml version="1.0" encoding="utf-8"?><BlockList>')
    $content = $Package.Content.Open()
    try {
        $sent = [int64]0
        $shown = 0
        for ($index = 0; $index -lt $count; $index++) {
            $block = [byte[]]::new([int][Math]::Min([int64]$script:IbrUploadBlockSize, $total - $sent))
            if ((Read-IbrBlock -Stream $content -Buffer $block -Count $block.Length) -ne $block.Length) { throw 'the content of the package is damaged (too short).' }
            $blockId = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes(('block-{0:D8}' -f $index)))
            & $send ('comp=block&blockid=' + [Uri]::EscapeDataString($blockId)) $block ('block {0} of {1}' -f ($index + 1), $count)
            [void]$list.Append("<Latest>$blockId</Latest>")
            $sent += $block.Length
            if ($null -ne $Progress) { & $Progress $sent $total }
            $percent = [int][Math]::Floor([decimal]$sent * 10 / $total) * 10
            if ($percent -gt $shown -and $count -gt 1) { $shown = $percent; Write-IbrLog ('Package upload: {0}: {1} % of {2:N0} bytes.' -f $Label, $percent, $total) }
        }
        [void]$list.Append('</BlockList>')
        & $send 'comp=blocklist' ([Text.Encoding]::UTF8.GetBytes($list.ToString())) 'list of blocks'
    }
    finally { $content.Dispose(); $client.Dispose(); $handler.Dispose() }
}

function Get-IbrPackagePrefix {
    # First 48 bytes of the encrypted content (HMAC, initialization vector): what Intune delivers starts with them. Not secret.
    param([Parameter(Mandatory = $true)][psobject]$Package)
    return [Convert]::ToHexString($Package.Values.Mac) + [Convert]::ToHexString($Package.Values.InitializationVector)
}

function Get-IbrUnfinishedContent {
    <#
    .SYNOPSIS
        Content version that an interrupted upload left in an app (GET only). Intune refuses another
        version until a first one is committed: the resume goes on in this one. Returns VersionId and
        FileId (empty when this package has no file in it yet), or nothing when a new version is possible.
    #>
    param([Parameter(Mandatory = $true)][string]$AppId, [Parameter(Mandatory = $true)][string]$ODataType, [Parameter(Mandatory = $true)][string]$FileName, [Parameter(Mandatory = $true)][int64]$SizeEncrypted)
    $versions = Get-IbrContentVersionPath -AppPath "/deviceAppManagement/mobileApps/$AppId" -ODataType $ODataType
    $found = $null
    foreach ($version in @(Get-IbrGraphCollection -Uri $versions -Step "Content versions $AppId")) {
        $id = Get-IbrPropertyText $version 'id'
        if ($id -notmatch '^[A-Za-z0-9-]+$') { continue }
        $files = @(Get-IbrGraphCollection -Uri "$versions/$id/files" -Step "Content files $AppId")
        if (@($files | Where-Object { (Get-IbrPropertyText $_ 'isCommitted') -eq 'True' }).Count -gt 0) { return }
        $same = @($files | Where-Object { (Get-IbrPropertyText $_ 'isDependency') -ne 'True' -and (Get-IbrPropertyText $_ 'name') -eq $FileName -and (Get-IbrPropertyText $_ 'sizeEncrypted') -eq [string]$SizeEncrypted -and (Get-IbrPropertyText $_ 'id') -match '^[A-Za-z0-9-]+$' })
        $found = [pscustomobject]@{ VersionId = $id; FileId = $(if ($same.Count -gt 0) { Get-IbrPropertyText $same[0] 'id' } else { '' }) }
    }
    return $found
}

function Get-IbrUploadAddress {
    # Address where a content file is sent. For a file of an interrupted upload, a new address is asked when Intune gives none.
    param([Parameter(Mandatory = $true)][string]$FileUri, [switch]$Resume)
    if ($Resume) {
        $file = Invoke-IbrGraphRequest -Method GET -Uri $FileUri -Step 'Upload address'
        $state = Get-IbrPropertyText $file 'uploadState'
        $address = Get-IbrPropertyText $file 'azureStorageUri'
        if ($address -and $state -in 'azureStorageUriRequestSuccess', 'azureStorageUriRenewalSuccess') { return $address }
        if ($state -ne 'azureStorageUriRequestPending') {
            [void](Invoke-IbrGraphRequest -Method POST -Uri "$FileUri/renewUpload" -Body ([pscustomobject]@{}) -Step 'Renew upload')
            return (Get-IbrPropertyText (Wait-IbrContentFileState -Uri $FileUri -Success 'azureStorageUriRenewalSuccess' -Step 'Renew upload') 'azureStorageUri')
        }
    }
    return (Get-IbrPropertyText (Wait-IbrContentFileState -Uri $FileUri -Success 'azureStorageUriRequestSuccess' -Step 'Upload address') 'azureStorageUri')
}

function Publish-IbrAppContent {
    <#
    .SYNOPSIS
        Sends an open package (Open-IbrBackupPackage) to an app that a restore created, and publishes
        it: content version, file, upload in blocks, commit with the key of the package, version of the
        app, then a read that proves that Intune delivers this package. Returns ContentVersion, Verified
        and Reused.
        Resume: the content sent before the interruption is used when Intune holds it completely;
        otherwise the package is sent again, in the content version that the interruption left open. An
        app that already delivers another content is never changed. An original file gets a new key at
        each opening: KnownPrefix gives the first bytes of the contents that the interrupted run sent
        (Get-IbrPackagePrefix, kept in its journal). A name and a size are never enough.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][string]$AppId, [Parameter(Mandatory = $true)][string]$ODataType, [Parameter(Mandatory = $true)][psobject]$Package,
        [string]$Label = '', [switch]$Resume, [AllowEmptyCollection()][string[]]$KnownPrefix = @(), [AllowNull()][scriptblock]$Progress
    )
    if ($AppId -notmatch '^[A-Za-z0-9-]+$') { throw 'the app id is not usable.' }
    if (-not $PSCmdlet.ShouldProcess($AppId, 'Publish the app package')) { return }
    if ((Get-IbrPackageKind -ODataType $ODataType) -ne $Package.Kind) { throw 'the package is not of the type of the app: nothing was sent.' }
    $app = "/deviceAppManagement/mobileApps/$AppId"
    $versions = Get-IbrContentVersionPath -AppPath $app -ODataType $ODataType
    $prefix = Get-IbrPackagePrefix -Package $Package
    $size = [int64]$Package.Content.Length
    # Content sent before an interruption, or by this run.
    $isPackage = {
        param($File, [bool]$SentNow)
        return ($File.ContentPrefix -ceq $prefix -or (-not $SentNow -and $File.ContentPrefix -cin $KnownPrefix -and $File.SizeEncrypted -eq $size))
    }
    # Without -Resume the app was created a moment ago by this run: nothing to read yet.
    $current = if ($Resume) { Invoke-IbrGraphRequest -Method GET -Uri $app -Step "Read app $AppId" } else { [pscustomobject]@{ '@odata.type' = $ODataType } }
    if ((Get-IbrPropertyText $current '@odata.type') -ne $ODataType) { throw 'the app is not of the type of the backup: its content is not changed.' }
    $versionId = ''
    $reused = $false
    $published = Get-IbrPropertyText $current 'committedContentVersion'
    if ($published -and $published -ne '0') {
        if (-not (& $isPackage (Get-IbrPublishedContent -App $current) $false)) { throw 'the app already delivers another content: it is not changed.' }
        $versionId = $published
        $reused = $true
    }
    elseif ($Resume) {
        foreach ($version in @(Get-IbrGraphCollection -Uri $versions -Step "Content versions $AppId")) {
            $candidate = Get-IbrPropertyText $version 'id'
            if ($candidate -notmatch '^[A-Za-z0-9-]+$') { continue }
            $files = @(Get-IbrGraphCollection -Uri "$versions/$candidate/files" -Step "Content files $AppId" | Where-Object { (Get-IbrPropertyText $_ 'isDependency') -ne 'True' })
            if ($files.Count -ne 1 -or (Get-IbrPropertyText $files[0] 'isCommitted') -ne 'True' -or (Get-IbrPropertyText $files[0] 'id') -notmatch '^[A-Za-z0-9-]+$') { continue }
            try { $same = & $isPackage (Read-IbrContentFile -Uri ('{0}/{1}/files/{2}' -f $versions, $candidate, $files[0].id) -Step "Content file $AppId") $false } catch { $same = $false }
            if ($same) { $versionId = $candidate; $reused = $true; Write-IbrLog ('Package upload: {0}: the content sent before the interruption is complete, it is used.' -f $Label); break }
        }
    }
    if (-not $versionId) {
        $left = if ($Resume) { Get-IbrUnfinishedContent -AppId $AppId -ODataType $ODataType -FileName $Package.FileName -SizeEncrypted $size } else { $null }
        if ($null -ne $left) { Write-IbrLog ('Package upload: {0}: the content version {1} left by the interruption is used.' -f $Label, $left.VersionId) }
        $versionId = if ($null -ne $left) { $left.VersionId } else { Get-IbrPropertyText (Invoke-IbrGraphRequest -Method POST -Uri $versions -Body ([pscustomobject]@{}) -Step "Content version $AppId") 'id' }
        if ($versionId -notmatch '^[A-Za-z0-9-]+$') { throw 'Intune returned no usable content version.' }
        # Intune writes the manifest of a macOS file itself and refuses the one it is given, even its own (HTTP 400).
        $manifest = if ($Package.Manifest -and $ODataType -notlike '#microsoft.graph.macOS*') { $Package.Manifest } else { $null }
        $body = [pscustomobject][ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppContentFile'; name = $Package.FileName; size = [int64]$Package.Size; sizeEncrypted = $size; manifest = $manifest; isDependency = $false }
        $again = $null -ne $left -and [bool]$left.FileId
        $fileId = if ($again) { $left.FileId } else { Get-IbrPropertyText (Invoke-IbrGraphRequest -Method POST -Uri "$versions/$versionId/files" -Body $body -Step "Content file $AppId") 'id' }
        if ($fileId -notmatch '^[A-Za-z0-9-]+$') { throw 'Intune returned no usable content file.' }
        $fileUri = "$versions/$versionId/files/$fileId"
        $address = Get-IbrUploadAddress -FileUri $fileUri -Resume:$again
        Write-IbrLog ('Package upload: {0}: {1:N0} bytes to send.' -f $Label, $size)
        Send-IbrPackageContent -Package $Package -Address $address -FileUri $fileUri -Label $Label -Progress $Progress
        $text = { param($Name) [Convert]::ToBase64String($Package.Values[$Name]) }
        $commit = [pscustomobject]@{ fileEncryptionInfo = [pscustomobject][ordered]@{
                '@odata.type' = '#microsoft.graph.fileEncryptionInfo'; encryptionKey = (& $text 'EncryptionKey'); macKey = (& $text 'MacKey'); initializationVector = (& $text 'InitializationVector')
                mac = (& $text 'Mac'); profileIdentifier = $Package.Profile; fileDigest = (& $text 'FileDigest'); fileDigestAlgorithm = 'SHA256'
            }
        }
        [void](Invoke-IbrGraphRequest -Method POST -Uri "$fileUri/commit" -Body $commit -Step "Commit content $AppId")
        [void](Wait-IbrContentFileState -Uri $fileUri -Success 'commitFileSuccess' -Step 'Commit content')
    }
    if ($published -ne $versionId) {
        [void](Invoke-IbrGraphRequest -Method PATCH -Uri $app -Body ([pscustomobject][ordered]@{ '@odata.type' = $ODataType; committedContentVersion = $versionId }) -Step "Publish content $AppId")
    }
    # Intune refuses the assignments of an app that is not published yet.
    for ($read = 1; ; $read++) {
        $current = Invoke-IbrGraphRequest -Method GET -Uri $app -Step "Read app $AppId"
        if ((Get-IbrPropertyText $current 'publishingState') -eq 'published' -and (Get-IbrPropertyText $current 'committedContentVersion') -eq $versionId) { break }
        if ($read -ge $script:IbrPollCount) { throw ('Intune did not publish the app in time; last state: {0}.' -f (Get-IbrPropertyText $current 'publishingState')) }
        Wait-IbrPoll
    }
    $verified = $false
    try { $delivered = & $isPackage (Get-IbrPublishedContent -App $current) (-not $reused); $verified = $true }
    catch { Write-IbrLog ('Package upload: {0}: the published content could not be read again: {1}' -f $Label, $_.Exception.Message) -Level WARN }
    if ($verified -and -not $delivered) { throw 'the content that Intune delivers is not the package that was sent.' }
    Write-IbrLog ('Package upload: {0}: published, content version {1}.' -f $Label, $versionId)
    return [pscustomobject]@{ ContentVersion = $versionId; Verified = $verified; Reused = $reused }
}

#endregion

Export-ModuleMember -Function @(
    'Get-IbrPackageKind', 'Get-IbrContentVersionPath', 'Read-IbrIntuneWinInfo', 'Get-IbrPackageSourceIndex', 'Set-IbrContentTransport', 'Get-IbrPublishedContent',
    'Get-IbrPackageFolder', 'Save-IbrAppPackage', 'Test-IbrPackageLibrary',
    'Open-IbrBackupPackage', 'Close-IbrIntuneWin', 'Get-IbrUnfinishedContent', 'Get-IbrPackagePrefix', 'Publish-IbrAppContent'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCApKvYYTmLgv1eD
# JwH6gmfzFp2JFf7OX8B4jezesE3YgKCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIEaiqbg55Np9H00kgYH8b09DUNfzt9/g2vmEskD7e3QRMA0GCSqG
# SIb3DQEBAQUABIIBgAvqxT4JkZcPDheJHN8omPGT1l3xQLkokGf6VbuJ+Hrr0j6L
# Fs2BJtO8lkiRi+ZHyz/uwKzvxQUoYKcjOlsdcBCTYZWgmH+4OK2aQK2TjvaUu628
# Du0RfJX6JSxiQLyo6QlPN8YWhQbRbvbmJYrAE3v7QXHxWjAhDI6rPOsKDgExZXqQ
# W1vwI9bYaZgRaRt0+TZSMq5/dbMb/eDrCuQZUJlA1jsOJ9oKNrgO3YkbiN+lm3gO
# L+aq9xhXIGt5F+f2DKEB3rflkOP5rKUXv8UpPOWBj3IZjaMMpIddTeFqXZcGaG41
# AYA6M4zNTnqlOYAo6wQ8vB8BtfUBC4zgGy/OjT9RoFfXrf06r2cuU0oDbNmwBD2J
# Ej0Z5V3MUb0fTe23Jx0iEhb79Z7sDW7Yd+q2mNRBHrFa/YEqwhmS7+w0944yu6qG
# 7fVnRoLyiCTF+4TKtCOjxWS7IakY7BDo1TbG7jtUOSch2k34xHMmtC+x7ymH25xw
# nxInchdtlIp5CgP4oKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxODQ1
# NTVaMC8GCSqGSIb3DQEJBDEiBCAi/oI4fm2Wx6sOTHcK4G5j5yq3Cri/Bs8rcGzh
# XxPEXTANBgkqhkiG9w0BAQEFAASCAgCN5zH9fs8/rFHbdfUC3PL3zb8YWhcbT27m
# nQK/wnOebIWYIBnGSY9N1xjT6/N0DTRSva6tqhcY3ST1Aut4QTbg9M5V3XV58tFK
# ZWc08BO0yr+u7qRP8jXTVM4JlzfTiPis7XsUfzD1K3zDLQ0/rXKuxD4lS4+45o3x
# 9GgnGJLDlQNGix/NlCNLro1rjFQISNEXq51iGbZyCT+4tYwBcU/3frG/ReA8nyau
# DUIbnrzGiZ1ViPe87JhShUZvoJKxyUNYPBYSMeNOn77+8ov0yW3BElzrj4c1jHC6
# bR4S7CUK1ssL8zlLOPzM8hEy97oaJld3ZXz1s5rLehDcIB596tefs9eNRBsCIeZv
# v6gpOWVA3K+kXNsNKm4nRYdv4WEl5aF9KuZfRZLALSR4xQdEYgaFXqEGy5mtCB98
# LgkP5Bj+svi+zJeg1VwNk0QzlYhjfHY6Oun6ZlchmmnXnCq0Og3G0JxC/hz9fEDm
# PCAccLtm8WJts2sWkfoHDPzuM3nHuqNfRqU0T+tPd77iZ1oomJI7TX7AFHjhxOdq
# J+LMiBkT4fPSqmpF2Ah5854pyx7khbtggmrEWUR6Mhb6p7aP0BUKFVv760cgriaU
# UWttzOVSXpSV1OEVthB52DxMG9lyLi3u4qb+tNSWF/EHkCiliQmKcATv0MzCoXVR
# 8W3dgFGz4A==
# SIG # End signature block
