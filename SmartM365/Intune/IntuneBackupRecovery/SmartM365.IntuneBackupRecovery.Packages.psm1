#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - package library: keeps the .intunewin files of the Win32 apps.

.DESCRIPTION
    Microsoft Graph returns the content of a Win32 app encrypted and does not return its key. The
    key is only in the .intunewin file that was published. This module finds that file in a folder
    given by the user, proves that it is the published one, and keeps it once.

    - Proof: the encrypted content starts with its HMAC-SHA256 (32 bytes) and its initialization
      vector (16 bytes). These 48 bytes are read from Intune (GET only) and compared with those of the
      .intunewin file. The name of a file is never a proof.
    - Before a file is kept, its whole content is checked: HMAC, decryption, SHA-256 of the content.
    - Library: <PackageStore>\<tenant id>\<package id>.ibrpkg, one file per package, encrypted like a
      backup (AES-256-GCM). The package id is the HMAC of the content, in hexadecimal.
    - A package that the password or the certificate of the backup cannot open is saved again under
      another name (<package id>-2.ibrpkg): a backup never depends on an older password.
    - Nothing is written to Intune, and nothing is ever removed from the library.
    - The address of the content in Intune is never written to a log, a message or a backup.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Graph.psm1') -Scope Local
Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Protection.psm1') -Scope Local

$script:IbrPackageExtension = '.ibrpkg'
$script:IbrWin32AppType = '#microsoft.graph.win32LobApp'
$script:IbrContentPrefixLength = 48
# Servers of the Azure storage where Intune keeps the content of the apps (public and national clouds).
$script:IbrContentHostPattern = '^[a-z0-9-]+(\.[a-z0-9-]+)?\.blob\.(core\.windows\.net|core\.usgovcloudapi\.net|core\.chinacloudapi\.cn|storage\.azure\.net)$'
# Test hook: replaces the only request that does not go to Microsoft Graph.
$script:IbrContentTransport = $null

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
    #>
    param([Parameter(Mandatory = $true)][string]$Path)
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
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
            Stream = $stream; Archive = $archive; Content = $content[0]; Values = $values
            FileName = $fileName; SetupFile = (Get-IbrXmlChildText $root 'SetupFile'); Size = $size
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
    $Package.Archive.Dispose()
    $Package.Stream.Dispose()
}

function Read-IbrBlock {
    # Fills the buffer from the stream; returns the number of bytes read (less only at the end).
    param([IO.Stream]$Stream, [byte[]]$Buffer, [int]$Count)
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
        the encrypted content, decryption with the key of the package, size and SHA-256 of the result.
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
        while ($remaining -gt 0) {
            $count = [int][Math]::Min([int64]$buffer.Length, $remaining)
            if ((Read-IbrBlock -Stream $content -Buffer $buffer -Count $count) -ne $count) { throw 'the content of the package is damaged (too short).' }
            $remaining -= $count
            $hmac.AppendData($buffer, 0, $count)
            if ($remaining -gt 0) { $written = $decryptor.TransformBlock($buffer, 0, $count, $plain, 0); $digest.AppendData($plain, 0, $written) }
            else {
                try { $last = $decryptor.TransformFinalBlock($buffer, 0, $count) } catch { throw 'the content of the package cannot be decrypted with its key.' }
                $written = $last.Length
                $digest.AppendData($last)
                [Security.Cryptography.CryptographicOperations]::ZeroMemory($last)
            }
            $size += $written
        }
        [Security.Cryptography.CryptographicOperations]::ZeroMemory($plain)
        if ([Convert]::ToHexString($hmac.GetHashAndReset()) -cne [Convert]::ToHexString($values.Mac)) { throw 'the content of the package is damaged (HMAC).' }
        if ([Convert]::ToHexString($digest.GetHashAndReset()) -cne [Convert]::ToHexString($values.FileDigest)) { throw 'the content of the package is not the one of its Detection.xml (digest).' }
        if ($size -ne $Package.Size) { throw 'the content of the package is not the one of its Detection.xml (size).' }
    }
    finally { $content.Dispose(); $decryptor.Dispose(); $aes.Dispose(); $hmac.Dispose(); $digest.Dispose() }
}

function Get-IbrPackageSourceIndex {
    <#
    .SYNOPSIS
        Reads the identity of every .intunewin file of a folder and its subfolders. Returns Packages
        (package id -> list), Count and Problems (files or folders that cannot be read).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Folder)
    $index = [pscustomobject]@{ Packages = @{}; Count = 0; Problems = [Collections.Generic.List[string]]::new() }
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { $index.Problems.Add("The package folder cannot be reached: $Folder"); return $index }
    $denied = @()
    $files = @(Get-ChildItem -LiteralPath $Folder -Recurse -File -Filter '*.intunewin' -ErrorAction SilentlyContinue -ErrorVariable denied | Where-Object { $_.Extension -eq '.intunewin' } | Sort-Object FullName)
    foreach ($item in @($denied)) { $index.Problems.Add('Folder not read: ' + $item.Exception.Message) }
    foreach ($file in $files) {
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
        Replaces the read of the first bytes of the published content (offline tests). The address is
        checked before. $null restores the real request.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([AllowNull()][scriptblock]$Transport)
    if ($PSCmdlet.ShouldProcess('Content requests', 'Set the transport')) { $script:IbrContentTransport = $Transport }
}

function Read-IbrContentPrefix {
    <#
    .SYNOPSIS
        First 48 bytes of the encrypted content of an app, from the Azure storage of Intune. The
        address comes from Graph: https and the storage servers only, no redirection, and the sign-in
        token is never sent. An error never shows the address, which can give access to the content.
    #>
    param([Parameter(Mandatory = $true)][string]$Uri)
    $parsed = $null
    if (-not [Uri]::TryCreate($Uri, [UriKind]::Absolute, [ref]$parsed) -or $parsed.Scheme -cne 'https' -or -not $parsed.IsDefaultPort -or $parsed.UserInfo -or $parsed.Host -cnotmatch $script:IbrContentHostPattern) {
        throw 'the address of the content given by Intune is not a known Azure storage address; nothing was sent.'
    }
    if ($null -ne $script:IbrContentTransport) { $bytes = [byte[]](& $script:IbrContentTransport $Uri $script:IbrContentPrefixLength) }
    else {
        $handler = [Net.Http.HttpClientHandler]::new()
        $handler.AllowAutoRedirect = $false
        $handler.UseCookies = $false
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
        Identity of the content that Intune delivers for a Win32 app (GET only): ContentVersion,
        FileName, SizeEncrypted, ContentPrefix. Returns nothing when the app has no published content.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][psobject]$App)
    $id = Get-IbrPropertyText -InputObject $App -Path 'id'
    $version = Get-IbrPropertyText -InputObject $App -Path 'committedContentVersion'
    if (-not $version -or $version -eq '0') { return $null }
    foreach ($value in @($id, $version)) { if ($value -notmatch '^[A-Za-z0-9-]+$') { throw 'the app id or the content version is not usable.' } }
    $root = '/deviceAppManagement/mobileApps/{0}/microsoft.graph.win32LobApp/contentVersions/{1}/files' -f $id, $version
    $files = @(Get-IbrGraphCollection -Uri $root -Step "Content files $id" | Where-Object { (Get-IbrPropertyText $_ 'isCommitted') -eq 'True' -and (Get-IbrPropertyText $_ 'isDependency') -ne 'True' })
    if ($files.Count -ne 1) { throw ('Intune gives {0} published files for this app, one is expected.' -f $files.Count) }
    $fileId = Get-IbrPropertyText $files[0] 'id'
    if ($fileId -notmatch '^[A-Za-z0-9-]+$') { throw 'the id of the content file is not usable.' }
    # Only the read of one file returns the address of the content.
    $file = Invoke-IbrGraphRequest -Method GET -Uri "$root/$fileId" -Step "Content file $id"
    $address = Get-IbrPropertyText $file 'azureStorageUri'
    if (-not $address) { throw 'Intune does not give the address of the content.' }
    return [pscustomobject][ordered]@{
        ContentVersion = $version; FileName = (Get-IbrPropertyText $file 'name'); SizeEncrypted = [int64]('0' + (Get-IbrPropertyText $file 'sizeEncrypted'))
        ContentPrefix = (Read-IbrContentPrefix -Uri $address)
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

function Find-IbrStoredPackage {
    <#
    .SYNOPSIS
        First file of the library that holds the package and that the protection opens (quick check:
        key and length), or nothing.
    #>
    param([Parameter(Mandatory = $true)][string]$Folder, [Parameter(Mandatory = $true)][string]$PackageId, [AllowNull()][psobject]$Protection)
    foreach ($file in @(Get-IbrStoredPackageFile -Folder $Folder -PackageId $PackageId)) {
        $check = Test-IbrProtectedFile -Path $file.FullName -Protection $Protection -Quick
        if ($check.Valid -and (Get-IbrPropertyText $check.Metadata 'packageId') -ceq $PackageId) { return [pscustomobject]@{ Path = $file.FullName; Metadata = $check.Metadata } }
        if ($check.Reason -notin @('WrongKey', 'NoKey')) { Write-IbrLog ('Package library: {0} is damaged and is not used: {1}' -f $file.FullName, $check.Error) -Level WARN }
    }
    return $null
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
        $path = Join-Path $Folder ($Info.PackageId + $script:IbrPackageExtension)
        for ($number = 2; Test-Path -LiteralPath $path; $number++) { $path = Join-Path $Folder ('{0}-{1}{2}' -f $Info.PackageId, $number, $script:IbrPackageExtension) }
        # The header can be read without the key: nothing secret in it. It is authenticated with the content.
        $metadata = [ordered]@{ kind = 'IntunePackage'; packageId = $Info.PackageId; sha256 = $sha256; appId = $AppId; setupFile = $Info.SetupFile; savedUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture) }
        Protect-IbrFile -InputStream $package.Stream -Protection $Protection -DestinationPath $path -Metadata $metadata -Confirm:$false
        return [pscustomobject]@{ Path = $path; Metadata = [pscustomobject]$metadata }
    }
    finally { Close-IbrIntuneWin -Package $package }
}

function Get-IbrSavedAppId {
    # Apps that have at least one package in the library, from the readable headers: used for a message only.
    param([Parameter(Mandatory = $true)][string]$Folder)
    $ids = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if (Test-Path -LiteralPath $Folder -PathType Container) {
        foreach ($file in @(Get-ChildItem -LiteralPath $Folder -File -Filter ('*' + $script:IbrPackageExtension))) {
            try { [void]$ids.Add((Get-IbrPropertyText (Read-IbrArchiveHeader -Path $file.FullName).metadata 'appId')) } catch { Write-Verbose ('Header not read: ' + $file.Name) }
        }
    }
    return , $ids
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
          NotSupported  not a Win32 app: its package cannot be kept by this version
        A problem with one app never stops the others.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$App,
        [Parameter(Mandatory = $true)][string]$StoreRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [Parameter(Mandatory = $true)][psobject]$Protection,
        # Folder with the .intunewin files; '' uses only the library.
        [AllowEmptyString()][string]$SourceFolder = ''
    )
    $folder = Get-IbrPackageFolder -StoreRoot $StoreRoot -TenantId $TenantId
    $entries = [Collections.Generic.List[object]]::new()
    $problems = [Collections.Generic.List[string]]::new()
    $index = $null
    $savedApps = $null
    if ($SourceFolder -and @($App | Where-Object { (Get-IbrPropertyText $_ '@odata.type') -eq $script:IbrWin32AppType }).Count -gt 0) {
        $index = Get-IbrPackageSourceIndex -Folder $SourceFolder
        foreach ($problem in $index.Problems) { $problems.Add($problem); Write-IbrLog ('Packages: ' + $problem) -Level WARN }
        Write-IbrLog ('Packages: {0} .intunewin file(s) read in {1}.' -f $index.Count, $SourceFolder)
    }
    foreach ($item in @($App)) {
        $appId = Get-IbrPropertyText $item 'id'
        $entry = [pscustomobject][ordered]@{
            appId = $appId; displayName = (Get-IbrObjectDisplayName $item); odataType = (Get-IbrPropertyText $item '@odata.type'); displayVersion = (Get-IbrPropertyText $item 'displayVersion')
            contentVersion = ''; fileName = (Get-IbrPropertyText $item 'fileName'); setupFile = (Get-IbrPropertyText $item 'setupFilePath'); sizeEncrypted = [int64]0
            status = ''; packageId = ''; packageFile = ''; sha256 = ''; message = ''
        }
        $entries.Add($entry)
        if ($entry.odataType -ne $script:IbrWin32AppType) {
            $entry.status = 'NotSupported'; $entry.message = 'Not a Win32 app: keep its original file yourself.'
            continue
        }
        try {
            $content = Get-IbrPublishedContent -App $item
            if ($null -eq $content) { $entry.status = 'NoContent'; $entry.message = 'The app has no published content.'; continue }
            $entry.contentVersion = $content.ContentVersion
            $entry.sizeEncrypted = $content.SizeEncrypted
            if ($content.FileName) { $entry.fileName = $content.FileName }
            $packageId = $content.ContentPrefix.Substring(0, 64).ToLowerInvariant()
            $entry.packageId = $packageId
        }
        catch { $entry.status = 'NotChecked'; $entry.message = 'Not checked: ' + $_.Exception.Message; Write-IbrLog ('Packages: {0}: {1}' -f $entry.displayName, $entry.message) -Level WARN; continue }

        $stored = $null
        $failure = ''
        try {
            $stored = Find-IbrStoredPackage -Folder $folder -PackageId $packageId -Protection $Protection
            if ($null -ne $stored) { $entry.message = 'Already in the library.' }
        }
        catch { $failure = $_.Exception.Message }
        if ($null -eq $stored -and $null -ne $index -and $index.Packages.ContainsKey($packageId)) {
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
            $entry.packageFile = Split-Path -Path $stored.Path -Leaf
            $entry.sha256 = Get-IbrPropertyText $stored.Metadata 'sha256'
            continue
        }
        if ($entry.status) { continue }
        if ($failure) { $entry.status = 'NotChecked'; $entry.message = 'The library cannot be read: ' + $failure; continue }
        if ($null -eq $savedApps) { $savedApps = Get-IbrSavedAppId -Folder $folder }
        $wanted = 'Find the .intunewin file published for this app (setup file {0}, {1:N0} bytes encrypted) and put it in the package folder.' -f $(if ($entry.setupFile) { $entry.setupFile } else { 'unknown' }), $entry.sizeEncrypted
        if ($savedApps.Contains($appId)) { $entry.status = 'Outdated'; $entry.message = 'The library keeps an older package of this app, not the published one. ' + $wanted }
        else { $entry.status = 'Missing'; $entry.message = $wanted }
    }
    return [pscustomobject]@{ Entries = $entries.ToArray(); Problems = $problems.ToArray() }
}

function Test-IbrPackageLibrary {
    <#
    .SYNOPSIS
        Checks that every package a backup says it saved is still in the library: each file is read and
        authenticated completely and compared with the SHA-256 of the backup. No plaintext is written.
        Returns one line per package: PackageId, Apps, Valid, Path and Error.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Entry,
        [Parameter(Mandatory = $true)][string]$StoreRoot,
        [Parameter(Mandatory = $true)][string]$TenantId,
        [AllowNull()][psobject]$Protection
    )
    $folder = Get-IbrPackageFolder -StoreRoot $StoreRoot -TenantId $TenantId
    foreach ($group in @($Entry | Where-Object { (Get-IbrPropertyText $_ 'status') -eq 'Saved' } | Group-Object { Get-IbrPropertyText $_ 'packageId' })) {
        $line = [pscustomobject][ordered]@{ PackageId = $group.Name; Apps = @($group.Group | ForEach-Object { Get-IbrPropertyText $_ 'displayName' }); Valid = $false; Path = ''; Error = 'The package is not in the library.' }
        $expected = Get-IbrPropertyText $group.Group[0] 'sha256'
        try {
            foreach ($file in @(Get-IbrStoredPackageFile -Folder $folder -PackageId $group.Name)) {
                $check = Test-IbrProtectedFile -Path $file.FullName -Protection $Protection
                if (-not $check.Valid) { $line.Error = $check.Error; continue }
                if (-not $expected -or $check.Sha256 -ne $expected) { $line.Error = 'The file is not the package of the backup (SHA-256).'; continue }
                $line.Valid = $true; $line.Path = $file.FullName; $line.Error = ''
                break
            }
        }
        catch { $line.Error = $_.Exception.Message }
        $line
    }
}

#endregion

Export-ModuleMember -Function @(
    'Read-IbrIntuneWinInfo', 'Get-IbrPackageSourceIndex', 'Set-IbrContentTransport', 'Get-IbrPublishedContent',
    'Get-IbrPackageFolder', 'Save-IbrAppPackage', 'Test-IbrPackageLibrary'
)
