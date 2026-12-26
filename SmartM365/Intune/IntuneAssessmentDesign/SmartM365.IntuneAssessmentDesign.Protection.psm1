#Requires -Version 7.5
<#
.SYNOPSIS
    Encrypted collections of Smart Intune Assessment & Design (.iadenc, AES-256-GCM).

.DESCRIPTION
    The collection folder is zipped, then encrypted in chunks.

      "IADENC01" (8 bytes) | header length (uint32 LE) | header (UTF-8 JSON) | chunks
      chunk = plaintext length (uint32 LE) | ciphertext | GCM tag (16 bytes)

    - Password: PBKDF2-HMAC-SHA256, 600,000 iterations, random 32-byte salt for each archive.
    - Certificate: random key wrapped with RSA-OAEP-SHA256.
    - Each chunk is authenticated with the header hash, its number and a final flag. Nothing is read
      from an archive that fails.
    - An archive is opened in memory only: no plaintext file is written. An archive larger than
      512 MB is refused.

.VERSION
    1.0.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

Import-Module (Join-Path -Path $PSScriptRoot -ChildPath 'SmartM365.IntuneAssessmentDesign.Core.psm1') -Scope Local

$script:IadArchiveMagic = [Text.Encoding]::ASCII.GetBytes('IADENC01')
$script:IadArchiveExtension = '.iadenc'
$script:IadArchiveChunkSize = 1048576
$script:IadArchiveMaxHeader = 65536
$script:IadArchiveMemoryLimit = 512MB
$script:IadDefaultIterations = 600000
function New-IadProtectionException {
    <#
    .SYNOPSIS
        Exception for archive failures. Reason: WrongKey, Corrupted, Unsupported, NoKey.
        The CLI maps every reason to exit code 4.
    #>
    param([Parameter(Mandatory = $true)][string]$Message, [ValidateSet('WrongKey', 'Corrupted', 'Unsupported', 'NoKey')][string]$Reason = 'Corrupted')
    $exception = [Security.Cryptography.CryptographicException]::new($Message)
    $exception.Data['IadProtection'] = $Reason
    $exception.Data['IadExitCode'] = 4
    return $exception
}

function New-IadPasswordProtection {
    <#
    .SYNOPSIS
        Password protection for an archive. The SecureString is used only to derive the key and
        is never written to disk, logs or the archive.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][Security.SecureString]$Password,
        # Lower values are only for the offline tests; 600,000 is the minimum for real archives.
        [ValidateRange(100000, 10000000)][int]$Iterations = $script:IadDefaultIterations
    )
    if ($Password.Length -lt 12) { throw 'The archive password must have at least 12 characters.' }
    return [pscustomobject]@{ Kind = 'Password'; Password = $Password; Iterations = $Iterations }
}

function Test-IadSecureStringEqual {
    <#
    .SYNOPSIS
        Compares two SecureStrings (a password typed twice) without turning them into managed
        strings; the unmanaged copies are zeroed before they are freed. Used by the command
        line and the window.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory = $true)][Security.SecureString]$First, [Parameter(Mandatory = $true)][Security.SecureString]$Second)
    if ($First.Length -ne $Second.Length) { return $false }
    $a = [Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode($First)
    $b = [Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode($Second)
    try {
        $difference = 0
        for ($i = 0; $i -lt $First.Length * 2; $i++) { $difference = $difference -bor ([Runtime.InteropServices.Marshal]::ReadByte($a, $i) -bxor [Runtime.InteropServices.Marshal]::ReadByte($b, $i)) }
        return ($difference -eq 0)
    }
    finally {
        [Runtime.InteropServices.Marshal]::ZeroFreeGlobalAllocUnicode($a)
        [Runtime.InteropServices.Marshal]::ZeroFreeGlobalAllocUnicode($b)
    }
}

function Find-IadCertificate {
    <#
    .SYNOPSIS
        Finds a certificate by thumbprint in CurrentUser\My, then LocalMachine\My.
    #>
    [CmdletBinding()]
    [OutputType([Security.Cryptography.X509Certificates.X509Certificate2])]
    param([Parameter(Mandatory = $true)][string]$Thumbprint)
    $clean = ($Thumbprint -replace '[^0-9A-Fa-f]', '').ToUpperInvariant()
    foreach ($location in @('CurrentUser', 'LocalMachine')) {
        $store = [Security.Cryptography.X509Certificates.X509Store]::new('My', $location)
        try {
            $store.Open([Security.Cryptography.X509Certificates.OpenFlags]::ReadOnly)
            $found = $store.Certificates.Find([Security.Cryptography.X509Certificates.X509FindType]::FindByThumbprint, $clean, $false)
            if ($found.Count -gt 0) { return $found[0] }
        }
        catch { Write-Verbose ("Certificate store {0}\My not readable: {1}" -f $location, $_.Exception.Message) }
        finally { $store.Close() }
    }
    return $null
}

function New-IadCertificateProtection {
    <#
    .SYNOPSIS
        Certificate protection for an archive (RSA key). Writing needs the public key only;
        reading needs the private key.
    #>
    [CmdletBinding(DefaultParameterSetName = 'Thumbprint')]
    param(
        [Parameter(Mandatory = $true, ParameterSetName = 'Thumbprint')][string]$Thumbprint,
        [Parameter(Mandatory = $true, ParameterSetName = 'Certificate')][Security.Cryptography.X509Certificates.X509Certificate2]$Certificate
    )
    if ($PSCmdlet.ParameterSetName -eq 'Thumbprint') {
        $Certificate = Find-IadCertificate -Thumbprint $Thumbprint
        if ($null -eq $Certificate) { throw (New-IadProtectionException -Message "Encryption certificate $Thumbprint not found in CurrentUser\My or LocalMachine\My." -Reason NoKey) }
    }
    $rsa = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($Certificate)
    if ($null -eq $rsa) { throw (New-IadProtectionException -Message ("Certificate {0} has no RSA key: it cannot protect an archive." -f $Certificate.Thumbprint) -Reason Unsupported) }
    $keySize = $rsa.KeySize
    $rsa.Dispose()
    if ($keySize -lt 2048) { throw (New-IadProtectionException -Message ("Certificate {0} has a {1}-bit RSA key: use a key of 2048 bits or more." -f $Certificate.Thumbprint, $keySize) -Reason Unsupported) }
    return [pscustomobject]@{ Kind = 'Certificate'; Certificate = $Certificate }
}

function ConvertTo-IadPasswordUtf8 {
    param([Parameter(Mandatory = $true)][Security.SecureString]$Password)
    $pointer = [Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode($Password)
    try {
        $chars = [char[]]::new($Password.Length)
        [Runtime.InteropServices.Marshal]::Copy($pointer, $chars, 0, $Password.Length)
        try { return , ([Text.Encoding]::UTF8.GetBytes($chars)) }
        finally { [Array]::Clear($chars, 0, $chars.Length) }
    }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeGlobalAllocUnicode($pointer) }
}

function New-IadArchiveKey {
    <#
    .SYNOPSIS
        Creates the key material of a new archive and the protection part of its header.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Protection)
    switch ($Protection.Kind) {
        'Password' {
            $salt = [Security.Cryptography.RandomNumberGenerator]::GetBytes(32)
            $passwordBytes = ConvertTo-IadPasswordUtf8 -Password $Protection.Password
            try { $material = [Security.Cryptography.Rfc2898DeriveBytes]::Pbkdf2($passwordBytes, $salt, [int]$Protection.Iterations, [Security.Cryptography.HashAlgorithmName]::SHA256, 64) }
            finally { [Security.Cryptography.CryptographicOperations]::ZeroMemory($passwordBytes) }
            $header = [ordered]@{ kind = 'Password'; kdf = 'PBKDF2-HMAC-SHA256'; iterations = [int]$Protection.Iterations; salt = [Convert]::ToBase64String($salt) }
        }
        'Certificate' {
            $material = [Security.Cryptography.RandomNumberGenerator]::GetBytes(64)
            $rsa = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($Protection.Certificate)
            try { $wrapped = $rsa.Encrypt($material, [Security.Cryptography.RSAEncryptionPadding]::OaepSHA256) }
            finally { $rsa.Dispose() }
            $header = [ordered]@{ kind = 'Certificate'; keyWrap = 'RSA-OAEP-SHA256'; thumbprint = $Protection.Certificate.Thumbprint; subject = $Protection.Certificate.Subject; wrappedKey = [Convert]::ToBase64String($wrapped) }
        }
        default { throw (New-IadProtectionException -Message "Unknown protection kind '$($Protection.Kind)'." -Reason Unsupported) }
    }
    $header['keyCheck'] = [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData([ArraySegment[byte]]::new($material, 32, 32).ToArray()))
    return [pscustomobject]@{ Material = $material; Header = $header }
}

function Open-IadArchiveKey {
    <#
    .SYNOPSIS
        Rebuilds the key material from the archive header and checks it (wrong password or
        certificate gives a WrongKey or NoKey error, never a silent failure).
    #>
    param([Parameter(Mandatory = $true)]$ProtectionHeader, [AllowNull()][psobject]$Protection)
    $kind = [string]$ProtectionHeader.kind
    $material = $null
    switch ($kind) {
        'Password' {
            if ($null -eq $Protection -or $Protection.Kind -ne 'Password') { throw (New-IadProtectionException -Message 'This archive is protected by a password: give the password.' -Reason NoKey) }
            $iterations = [int]$ProtectionHeader.iterations
            if ($iterations -lt 100000 -or $iterations -gt 10000000) { throw (New-IadProtectionException -Message 'The archive header is damaged (key derivation settings).' -Reason Corrupted) }
            $passwordBytes = ConvertTo-IadPasswordUtf8 -Password $Protection.Password
            try { $material = [Security.Cryptography.Rfc2898DeriveBytes]::Pbkdf2($passwordBytes, [Convert]::FromBase64String([string]$ProtectionHeader.salt), $iterations, [Security.Cryptography.HashAlgorithmName]::SHA256, 64) }
            finally { [Security.Cryptography.CryptographicOperations]::ZeroMemory($passwordBytes) }
        }
        'Certificate' {
            $certificate = if ($null -ne $Protection -and $Protection.Kind -eq 'Certificate') { $Protection.Certificate } else { Find-IadCertificate -Thumbprint ([string]$ProtectionHeader.thumbprint) }
            if ($null -eq $certificate) { throw (New-IadProtectionException -Message ("This archive is protected by certificate {0}, which is not in the certificate store." -f $ProtectionHeader.thumbprint) -Reason NoKey) }
            if (-not $certificate.HasPrivateKey) { throw (New-IadProtectionException -Message ("The private key of certificate {0} is not available." -f $certificate.Thumbprint) -Reason NoKey) }
            $rsa = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($certificate)
            try { $material = $rsa.Decrypt([Convert]::FromBase64String([string]$ProtectionHeader.wrappedKey), [Security.Cryptography.RSAEncryptionPadding]::OaepSHA256) }
            catch { throw (New-IadProtectionException -Message ("The archive key cannot be opened with certificate {0}." -f $certificate.Thumbprint) -Reason WrongKey) }
            finally { if ($rsa) { $rsa.Dispose() } }
        }
        default { throw (New-IadProtectionException -Message "Unsupported protection kind '$kind'." -Reason Unsupported) }
    }
    $check = [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData([ArraySegment[byte]]::new($material, 32, 32).ToArray()))
    if ($check -ne [string]$ProtectionHeader.keyCheck) {
        [Security.Cryptography.CryptographicOperations]::ZeroMemory($material)
        $text = if ($kind -eq 'Password') { 'Wrong password: the archive cannot be opened.' } else { 'Wrong certificate: the archive cannot be opened.' }
        throw (New-IadProtectionException -Message $text -Reason WrongKey)
    }
    return , $material
}

function Get-IadChunkNonce {
    param([byte[]]$Prefix, [uint32]$Counter)
    $nonce = [byte[]]::new(12)
    [Array]::Copy($Prefix, 0, $nonce, 0, 8)
    for ($i = 0; $i -lt 4; $i++) { $nonce[11 - $i] = [byte](($Counter -shr (8 * $i)) -band 0xFF) }
    return , $nonce
}

function Get-IadChunkData {
    param([byte[]]$HeaderHash, [uint64]$Counter, [bool]$Final)
    $data = [byte[]]::new(41)
    [Array]::Copy($HeaderHash, 0, $data, 0, 32)
    for ($i = 0; $i -lt 8; $i++) { $data[39 - $i] = [byte](($Counter -shr (8 * $i)) -band 0xFF) }
    $data[40] = $(if ($Final) { 1 } else { 0 })
    return , $data
}

function Read-IadStreamBlock {
    param([IO.Stream]$Stream, [int]$Count)
    $buffer = [byte[]]::new($Count)
    $offset = 0
    while ($offset -lt $Count) {
        $read = $Stream.Read($buffer, $offset, $Count - $offset)
        if ($read -le 0) { throw (New-IadProtectionException -Message 'The archive is truncated.' -Reason Corrupted) }
        $offset += $read
    }
    return , $buffer
}

function Read-IadArchiveHeaderBlock {
    param([IO.Stream]$Stream, [string]$Magic = 'IADENC01')
    $start = [byte[]]::new(8)
    if ($Stream.Read($start, 0, 8) -ne 8 -or -not [Linq.Enumerable]::SequenceEqual($start, [Text.Encoding]::ASCII.GetBytes($Magic))) { throw (New-IadProtectionException -Message 'This file is not an archive of the expected tool.' -Reason Unsupported) }
    $length = [BitConverter]::ToUInt32((Read-IadStreamBlock -Stream $Stream -Count 4), 0)
    if ($length -lt 2 -or $length -gt $script:IadArchiveMaxHeader) { throw (New-IadProtectionException -Message 'The archive header is damaged.' -Reason Corrupted) }
    $bytes = Read-IadStreamBlock -Stream $Stream -Count ([int]$length)
    try { $header = ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString($bytes)) -DateKind String -Depth 20 }
    catch { throw (New-IadProtectionException -Message 'The archive header is damaged.' -Reason Corrupted) }
    if ([int]$header.format -ne 1 -or [string]$header.cipher -ne 'AES-256-GCM') { throw (New-IadProtectionException -Message ("Archive format {0} / {1} is not supported by this version." -f $header.format, $header.cipher) -Reason Unsupported) }
    return [pscustomobject]@{ Header = $header; Hash = [Security.Cryptography.SHA256]::HashData($bytes) }
}

function Read-IadArchiveHeader {
    <#
    .SYNOPSIS
        Reads the public header of an archive (metadata for lists; no key needed). The header is
        authenticated only when the archive is opened.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [string]$Magic = 'IADENC01')
    $stream = [IO.File]::OpenRead($Path)
    try { return (Read-IadArchiveHeaderBlock -Stream $stream -Magic $Magic).Header }
    finally { $stream.Dispose() }
}

function Test-IadArchivePath {
    param([string]$Path)
    return ($Path -and $Path.EndsWith($script:IadArchiveExtension, [StringComparison]::OrdinalIgnoreCase))
}

function Write-IadArchive {
    <#
    .SYNOPSIS
        Encrypts a zip held in memory into an archive. The destination is replaced only after the
        new archive has been written and authenticated again.
    #>
    param(
        [Parameter(Mandatory = $true)][IO.MemoryStream]$PlainStream,
        [Parameter(Mandatory = $true)][psobject]$Protection,
        [Parameter(Mandatory = $true)][string]$DestinationPath,
        [hashtable]$Metadata = @{}
    )
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($DestinationPath))
    $workPath = $DestinationPath + '.partial'
    $key = New-IadArchiveKey -Protection $Protection
    try {
        $noncePrefix = [Security.Cryptography.RandomNumberGenerator]::GetBytes(8)
        $header = [ordered]@{
            format = 1; cipher = 'AES-256-GCM'; chunkSize = $script:IadArchiveChunkSize; noncePrefix = [Convert]::ToBase64String($noncePrefix)
            protection = $key.Header; metadata = $Metadata
        }
        $headerBytes = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $header -Depth 10 -Compress))
        $headerHash = [Security.Cryptography.SHA256]::HashData($headerBytes)
        $aes = [Security.Cryptography.AesGcm]::new([ArraySegment[byte]]::new($key.Material, 0, 32).ToArray(), 16)
        $PlainStream.Position = 0
        $output = [IO.File]::Create($workPath)
        try {
            $output.Write($script:IadArchiveMagic, 0, 8)
            $output.Write([BitConverter]::GetBytes([uint32]$headerBytes.Length), 0, 4)
            $output.Write($headerBytes, 0, $headerBytes.Length)
            $remaining = $PlainStream.Length
            [uint32]$counter = 0
            $buffer = [byte[]]::new($script:IadArchiveChunkSize)
            do {
                $size = [int][Math]::Min([int64]$script:IadArchiveChunkSize, $remaining)
                $offset = 0
                while ($offset -lt $size) { $offset += $PlainStream.Read($buffer, $offset, $size - $offset) }
                $remaining -= $size
                $final = $remaining -le 0
                $plain = [byte[]]::new($size)
                [Array]::Copy($buffer, $plain, $size)
                $cipher = [byte[]]::new($size)
                $tag = [byte[]]::new(16)
                $aes.Encrypt((Get-IadChunkNonce -Prefix $noncePrefix -Counter $counter), $plain, $cipher, $tag, (Get-IadChunkData -HeaderHash $headerHash -Counter $counter -Final $final))
                [Security.Cryptography.CryptographicOperations]::ZeroMemory($plain)
                $output.Write([BitConverter]::GetBytes([uint32]$size), 0, 4)
                $output.Write($cipher, 0, $size)
                $output.Write($tag, 0, 16)
                $counter++
            } while (-not $final)
            [Security.Cryptography.CryptographicOperations]::ZeroMemory($buffer)
        }
        finally { $output.Dispose(); $aes.Dispose() }
    }
    finally {
        [Security.Cryptography.CryptographicOperations]::ZeroMemory($key.Material)
    }
    $check = Test-IadEncryptedCollection -Path $workPath -Protection $Protection
    if (-not $check.Valid) { Remove-Item -LiteralPath $workPath -Force; throw (New-IadProtectionException -Message ('The archive written could not be read back: ' + $check.Error) -Reason Corrupted) }
    [IO.File]::Move($workPath, $DestinationPath, $true)
    return [pscustomobject]@{ Path = $DestinationPath; Kind = [string]$key.Header.kind }
}

function Clear-IadStream {
    param([Parameter(Mandatory = $true)][IO.MemoryStream]$Stream)
    [Security.Cryptography.CryptographicOperations]::ZeroMemory($Stream.GetBuffer())
    $Stream.Dispose()
}

function Protect-IadCollectionFolder {
    <#
    .SYNOPSIS
        Zips a collection folder in memory and encrypts it. No plaintext copy is written.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][psobject]$Protection,
        [Parameter(Mandatory = $true)][string]$DestinationPath,
        [hashtable]$Metadata = @{}
    )
    $stream = [IO.MemoryStream]::new()
    try {
        [IO.Compression.ZipFile]::CreateFromDirectory($Path, $stream, [IO.Compression.CompressionLevel]::Optimal, $false)
        return (Write-IadArchive -PlainStream $stream -Protection $Protection -DestinationPath $DestinationPath -Metadata $Metadata)
    }
    finally { Clear-IadStream -Stream $stream }
}

function Protect-IadFileSet {
    <#
    .SYNOPSIS
        Encrypts texts (relative path = text) into an archive. No plaintext file is written.
    #>
    param(
        [Parameter(Mandatory = $true)][Collections.IDictionary]$Files,
        [Parameter(Mandatory = $true)][psobject]$Protection,
        [Parameter(Mandatory = $true)][string]$DestinationPath,
        [hashtable]$Metadata = @{}
    )
    $stream = [IO.MemoryStream]::new()
    try {
        $zip = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            foreach ($name in $Files.Keys) {
                $entry = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal).Open()
                try { $bytes = [Text.Encoding]::UTF8.GetBytes([string]$Files[$name]); $entry.Write($bytes, 0, $bytes.Length) } finally { $entry.Dispose() }
            }
        }
        finally { $zip.Dispose() }
        return (Write-IadArchive -PlainStream $stream -Protection $Protection -DestinationPath $DestinationPath -Metadata $Metadata)
    }
    finally { Clear-IadStream -Stream $stream }
}

function Invoke-IadArchiveDecryption {
    <#
    .SYNOPSIS
        Decrypts every chunk of an archive. With -OutputPath the plaintext zip is written there;
        with -OutputStream it is written to that stream, which the caller must not use before this
        function has returned; otherwise the chunks are only authenticated. Throws on the first failure.
    #>
    param([string]$Path, [AllowNull()][psobject]$Protection, [string]$OutputPath = '', [AllowNull()][IO.Stream]$OutputStream, [string]$Magic = 'IADENC01')
    $stream = [IO.File]::OpenRead($Path)
    $output = $OutputStream
    $material = $null
    try {
        $block = Read-IadArchiveHeaderBlock -Stream $stream -Magic $Magic
        $header = $block.Header
        $chunkSize = [int]$header.chunkSize
        if ($chunkSize -lt 1024 -or $chunkSize -gt 67108864) { throw (New-IadProtectionException -Message 'The archive header is damaged (chunk size).' -Reason Corrupted) }
        $noncePrefix = [Convert]::FromBase64String([string]$header.noncePrefix)
        if ($noncePrefix.Length -ne 8) { throw (New-IadProtectionException -Message 'The archive header is damaged (nonce).' -Reason Corrupted) }
        $material = Open-IadArchiveKey -ProtectionHeader $header.protection -Protection $Protection
        $aes = [Security.Cryptography.AesGcm]::new([ArraySegment[byte]]::new($material, 0, 32).ToArray(), 16)
        if ($OutputPath) { $output = [IO.File]::Create($OutputPath) }
        try {
            [uint32]$counter = 0
            $finalSeen = $false
            while (-not $finalSeen) {
                $size = [BitConverter]::ToUInt32((Read-IadStreamBlock -Stream $stream -Count 4), 0)
                if ($size -gt $chunkSize) { throw (New-IadProtectionException -Message 'The archive is damaged (chunk length).' -Reason Corrupted) }
                $cipher = Read-IadStreamBlock -Stream $stream -Count ([int]$size)
                $tag = Read-IadStreamBlock -Stream $stream -Count 16
                $final = $stream.Position -ge $stream.Length
                $plain = [byte[]]::new($size)
                try { $aes.Decrypt((Get-IadChunkNonce -Prefix $noncePrefix -Counter $counter), $cipher, $tag, $plain, (Get-IadChunkData -HeaderHash $block.Hash -Counter $counter -Final $final)) }
                catch { throw (New-IadProtectionException -Message ("The archive is damaged or was changed: chunk {0} fails authentication." -f $counter) -Reason Corrupted) }
                if ($null -ne $output) { $output.Write($plain, 0, $plain.Length) }
                [Security.Cryptography.CryptographicOperations]::ZeroMemory($plain)
                $finalSeen = $final
                $counter++
            }
        }
        finally { $aes.Dispose() }
        return $header
    }
    finally {
        if ($null -ne $material) { [Security.Cryptography.CryptographicOperations]::ZeroMemory($material) }
        if ($null -ne $output -and $null -eq $OutputStream) { $output.Dispose() }
        $stream.Dispose()
    }
}

function Test-IadEncryptedCollection {
    <#
    .SYNOPSIS
        Authenticates every chunk of an archive without writing any plaintext.
        Returns Valid, Reason (WrongKey, NoKey, Corrupted, Unsupported) and Error.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    try {
        $header = Invoke-IadArchiveDecryption -Path $Path -Protection $Protection
        return [pscustomobject]@{ Valid = $true; Reason = ''; Error = ''; Header = $header }
    }
    catch {
        $reason = if ($_.Exception.Data.Contains('IadProtection')) { [string]$_.Exception.Data['IadProtection'] } else { 'Corrupted' }
        return [pscustomobject]@{ Valid = $false; Reason = $reason; Error = $_.Exception.Message; Header = $null }
    }
}

function Open-IadArchiveContent {
    <#
    .SYNOPSIS
        Opens an archive in memory: no plaintext file is written. Every chunk is authenticated
        first, and the zip is read only when the whole archive is authentic. Returns the content:
        the caller closes it with Close-IadCollectionContent.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection, [string]$Magic = 'IADENC01')
    $resolved = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
    $size = [IO.FileInfo]::new($resolved).Length
    if ($size -gt $script:IadArchiveMemoryLimit) { throw (New-IadProtectionException -Message 'This archive is larger than 512 MB: it is refused, so that no plaintext file is written.' -Reason Unsupported) }
    $content = New-IadCollectionContent -Root ([IO.Path]::Combine([IO.Path]::GetDirectoryName($resolved), [IO.Path]::GetFileNameWithoutExtension($resolved)))
    $content.InMemory = $true
    # The plaintext is always shorter than the archive: one buffer, never moved, overwritten at the end.
    $content.Buffer = [byte[]]::new($size)
    $opened = $false
    try {
        $stream = [IO.MemoryStream]::new($content.Buffer)
        [void](Invoke-IadArchiveDecryption -Path $resolved -Protection $Protection -OutputStream $stream -Magic $Magic)
        # Authenticated: only now the zip is opened. The same paths are refused as in an extraction.
        $stream.SetLength($stream.Position)
        $content.Archive = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read)
        $root = [IO.Path]::GetFullPath($content.Root).TrimEnd('\') + '\'
        foreach ($entry in $content.Archive.Entries) {
            $target = [IO.Path]::GetFullPath($root + $entry.FullName)
            if (-not $target.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { throw (New-IadProtectionException -Message 'The archive contains a path outside its folder.' -Reason Corrupted) }
            if ($entry.FullName.EndsWith('/')) { continue }
            $relative = $target.Substring($root.Length).Replace('\', '/')
            if (-not $content.Files.TryAdd($relative, $entry)) { throw (New-IadProtectionException -Message 'The archive contains the same file twice.' -Reason Corrupted) }
            $content.Names.Add($relative)
            $content.Sizes[$relative] = $entry.Length
        }
        $opened = $true
        return $content
    }
    finally { if (-not $opened) { Close-IadCollectionContent -Content $content } }
}

Export-ModuleMember -Function @(
    'New-IadPasswordProtection', 'New-IadCertificateProtection', 'Test-IadSecureStringEqual', 'Read-IadArchiveHeader', 'Test-IadArchivePath',
    'Protect-IadCollectionFolder', 'Protect-IadFileSet', 'Test-IadEncryptedCollection', 'Open-IadArchiveContent'
)
