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

function Test-IadCertificateDecrypt {
    # True when the private key opens what the public key closed.
    param([Parameter(Mandatory = $true)][Security.Cryptography.X509Certificates.X509Certificate2]$Certificate)
    $public = $null; $private = $null
    try {
        $public = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($Certificate)
        $private = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($Certificate)
        $padding = [Security.Cryptography.RSAEncryptionPadding]::OaepSHA256
        return ($private.Decrypt($public.Encrypt([byte[]](1..32), $padding), $padding).Length -eq 32)
    }
    catch { return $false }
    finally { foreach ($key in $public, $private) { if ($null -ne $key) { $key.Dispose() } } }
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
    # A key made for signing only cannot open the archive again: say so now, not after a long collection.
    if ($Certificate.HasPrivateKey -and -not (Test-IadCertificateDecrypt -Certificate $Certificate)) {
        throw (New-IadProtectionException -Message ("The private key of certificate {0} cannot decrypt, for example because it was made for signing only: use another certificate or a password." -f $Certificate.Thumbprint) -Reason Unsupported)
    }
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

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDQ+FxOoEFoLN37
# FcNdvT9yi8JXpqhvNnMmNrM1Uw3pUqCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDGKOc3VksA3xIDr05n4YJy2WyN22OQJegddIinPGCK+MA0GCSqG
# SIb3DQEBAQUABIIBgEunHIiPU4KPBV6l26P0OO+UpaiHeIE4pu34N4xrya+dyibE
# +FdEVgGoAQxlWq1pPNrN4toWhv+TnkOs1HgcorhbtoqJ6IPzgUl7G+D1YGrb2F8g
# TKOsKeRfw5eIwbygw9xLVsbjBmE1hTDDcwcyzPYnViXN/chqbcsfyMZrJSIfDgaj
# fJO2P30InjpJX/68+1/xdkXn5GSb1kygH+qqxhfybDn75k5cgGJK61JI9PJTJHQe
# IquMS5F5fwyY0ysuyHASjuAJoTkj0+CkLpYt7MdZZ3JEy0RMR2j0AI2FzYpvk6Zw
# M5IjwvrbiueICTYufP3dqd79LQFp/cAQCgAlryTwHybpJQlOPWBL33UBPSgit6wW
# 1jfmEO+OSZqPFLOuUAirn2uBvZ2IrqMJvMfu8LHb+hOhMtw9d5TTn0Suj5hODqKa
# Pcw9frAE79R7wRq0P8zDVcnR+MkvRYB190KO/kbLGJtRBYKp9WUXW41aEVn3qKSh
# C7UzSuxXtMjTcrF8haGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjYyMDM5
# NDdaMC8GCSqGSIb3DQEJBDEiBCDjFIaKb2RxC+3fIUrQh/VH3qg43PiBGSaKJ2bV
# bFtgtjANBgkqhkiG9w0BAQEFAASCAgCqA5K88cYwKM475nN85SfZzD9EF4JWKvmR
# I4EOKhzS9Dqwnd93hfFb/reZ/UyoSxhgyjEEojihqxI+vl5k/HidqzZsCpKMYBUZ
# nKeL+WJBGY0r6IHlCSj5P+ylB+6cv7fnqbN3ChGXOHhVGFAlOhpNwr9eXN0R8zAC
# Czv/oUM3N+SJO+icQh4gKl8bfmHSjQgHr/OVlSbRf8iXtR/hTcpwrsHjxcES64/e
# hAJ0LlFj+liSAF+omA1eDRdnqb9VjD8V1lOWROFvmEkV9ioFyxgCkjld1QRiNRsK
# aoaUvDdAwJnv1rnFrq3ZKryj02yew9/Iux17wRjfAfZtkkeL7W/BbmceZAocxYUV
# dmbtj8H101pbAgDoIALaqw+pVoGFiqpGMDfcW4vUls2ijJYLRiikFSZNEunLH0n5
# 1lAfkK86N6sAQmRbkM9XK397yMY8fqpzzMLgAeSJMaNR32UhZPJATQAorD1LrZkK
# wu1sEIIO6HPvcWc4B8CdAELQysDxhVBp/H2UT1TWspSU4Ydrasyz+dTysFPuFqqL
# 4AOMWvxgtbYGMdu6X6bBkFr6grSqSYgnPzgKXIVIXg+S9i1QyQ0hH8MWDxKhXHEY
# DhxyTjFE1BebkWEEJjMUy0ryTf2H/kgu0t7Cb5uSBHu39Z437bEGxu2ximkvnEAT
# GNPLBfFgHw==
# SIG # End signature block
