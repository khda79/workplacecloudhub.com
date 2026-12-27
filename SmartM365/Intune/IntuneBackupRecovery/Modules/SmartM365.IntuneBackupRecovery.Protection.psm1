#Requires -Version 7.5
<#
.SYNOPSIS
    Smart Intune Backup & Recovery - encrypted backup archives (AES-256-GCM).

.DESCRIPTION
    A protected backup is one file (<stamp>.ibrenc): the backup folder is zipped, then encrypted
    in chunks with AES-256-GCM.

    File layout:
      "IBRENC01" (8 bytes) | header length (uint32 LE) | header (UTF-8 JSON) | chunks
      chunk = plaintext length (uint32 LE) | ciphertext | GCM tag (16 bytes)

    - Key: 64 bytes of key material; the first 32 bytes are the AES-256 key, the last 32 bytes
      give the key check stored in the header (SHA-256), which tells a wrong password or
      certificate from a damaged archive.
      * Password: PBKDF2-HMAC-SHA256, 600,000 iterations by default, random 32-byte salt per
        archive. The password is never written anywhere.
      * Certificate: random key material wrapped with RSA-OAEP-SHA256 by the certificate public
        key; the private key is needed to read the archive (scheduled backups, no password).
    - Nonce: 8 random bytes per archive followed by the chunk counter (uint32 big-endian), so
      no nonce is used twice with a key (the key itself is unique to the archive).
    - Associated data of each chunk: SHA-256 of the header, chunk counter (uint64 BE) and a
      final-chunk flag. A changed header, removed, reordered or truncated chunks, and bytes
      after the final chunk are detected.
    - Every chunk is authenticated before the zip is opened: nothing is extracted from an
      archive that fails authentication.

.VERSION
    1.1.0

.NOTES
    Author: https://github.com/khda79/workplacecloudhub.com
#>

Set-StrictMode -Version Latest

$appRoot = $PSScriptRoot
Import-Module (Join-Path -Path $appRoot -ChildPath 'SmartM365.IntuneBackupRecovery.Core.psm1') -Scope Local

$script:IbrArchiveMagic = [Text.Encoding]::ASCII.GetBytes('IBRENC01')
$script:IbrArchiveExtension = '.ibrenc'
$script:IbrArchiveChunkSize = 1048576
$script:IbrArchiveMaxHeader = 65536
# A larger archive is opened from a temporary folder, not in memory.
$script:IbrArchiveMemoryLimit = 512MB
$script:IbrDefaultIterations = 600000

#region Errors

function New-IbrProtectionException {
    <#
    .SYNOPSIS
        Exception for archive failures. Reason: WrongKey, Corrupted, Unsupported, NoKey.
        The CLI maps every reason to exit code 4.
    #>
    param([Parameter(Mandatory = $true)][string]$Message, [ValidateSet('WrongKey', 'Corrupted', 'Unsupported', 'NoKey')][string]$Reason = 'Corrupted')
    $exception = [Security.Cryptography.CryptographicException]::new($Message)
    $exception.Data['IbrProtection'] = $Reason
    $exception.Data['IbrExitCode'] = 4
    return $exception
}

#endregion

#region Protection objects

function New-IbrPasswordProtection {
    <#
    .SYNOPSIS
        Password protection for an archive. The SecureString is used only to derive the key and
        is never written to disk, logs or the archive.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][Security.SecureString]$Password,
        # Lower values are only for the offline tests; 600,000 is the minimum for real archives.
        [ValidateRange(100000, 10000000)][int]$Iterations = $script:IbrDefaultIterations
    )
    if ($Password.Length -lt 12) { throw 'The archive password must have at least 12 characters.' }
    return [pscustomobject]@{ Kind = 'Password'; Password = $Password; Iterations = $Iterations }
}

function Test-IbrSecureStringEqual {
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
function Find-IbrCertificate {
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

function New-IbrCertificateProtection {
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
        $Certificate = Find-IbrCertificate -Thumbprint $Thumbprint
        if ($null -eq $Certificate) { throw (New-IbrProtectionException -Message "Encryption certificate $Thumbprint not found in CurrentUser\My or LocalMachine\My." -Reason NoKey) }
    }
    $rsa = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($Certificate)
    if ($null -eq $rsa) { throw (New-IbrProtectionException -Message ("Certificate {0} has no RSA key: it cannot protect an archive." -f $Certificate.Thumbprint) -Reason Unsupported) }
    $keySize = $rsa.KeySize
    $rsa.Dispose()
    if ($keySize -lt 2048) { throw (New-IbrProtectionException -Message ("Certificate {0} has a {1}-bit RSA key: use a key of 2048 bits or more." -f $Certificate.Thumbprint, $keySize) -Reason Unsupported) }
    return [pscustomobject]@{ Kind = 'Certificate'; Certificate = $Certificate }
}

#endregion

#region Key material

function ConvertTo-IbrPasswordUtf8 {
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

function New-IbrArchiveKey {
    <#
    .SYNOPSIS
        Creates the key material of a new archive and the protection part of its header.
    #>
    param([Parameter(Mandatory = $true)][psobject]$Protection)
    switch ($Protection.Kind) {
        'Password' {
            $salt = [Security.Cryptography.RandomNumberGenerator]::GetBytes(32)
            $passwordBytes = ConvertTo-IbrPasswordUtf8 -Password $Protection.Password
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
        default { throw (New-IbrProtectionException -Message "Unknown protection kind '$($Protection.Kind)'." -Reason Unsupported) }
    }
    $header['keyCheck'] = [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData([ArraySegment[byte]]::new($material, 32, 32).ToArray()))
    return [pscustomobject]@{ Material = $material; Header = $header }
}

function Open-IbrArchiveKey {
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
            if ($null -eq $Protection -or $Protection.Kind -ne 'Password') { throw (New-IbrProtectionException -Message 'This archive is protected by a password: give the password.' -Reason NoKey) }
            $iterations = [int]$ProtectionHeader.iterations
            if ($iterations -lt 100000 -or $iterations -gt 10000000) { throw (New-IbrProtectionException -Message 'The archive header is damaged (key derivation settings).' -Reason Corrupted) }
            $passwordBytes = ConvertTo-IbrPasswordUtf8 -Password $Protection.Password
            try { $material = [Security.Cryptography.Rfc2898DeriveBytes]::Pbkdf2($passwordBytes, [Convert]::FromBase64String([string]$ProtectionHeader.salt), $iterations, [Security.Cryptography.HashAlgorithmName]::SHA256, 64) }
            finally { [Security.Cryptography.CryptographicOperations]::ZeroMemory($passwordBytes) }
        }
        'Certificate' {
            $certificate = if ($null -ne $Protection -and $Protection.Kind -eq 'Certificate') { $Protection.Certificate } else { Find-IbrCertificate -Thumbprint ([string]$ProtectionHeader.thumbprint) }
            if ($null -eq $certificate) { throw (New-IbrProtectionException -Message ("This archive is protected by certificate {0}, which is not in the certificate store." -f $ProtectionHeader.thumbprint) -Reason NoKey) }
            if (-not $certificate.HasPrivateKey) { throw (New-IbrProtectionException -Message ("The private key of certificate {0} is not available." -f $certificate.Thumbprint) -Reason NoKey) }
            $rsa = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($certificate)
            try { $material = $rsa.Decrypt([Convert]::FromBase64String([string]$ProtectionHeader.wrappedKey), [Security.Cryptography.RSAEncryptionPadding]::OaepSHA256) }
            catch { throw (New-IbrProtectionException -Message ("The archive key cannot be opened with certificate {0}." -f $certificate.Thumbprint) -Reason WrongKey) }
            finally { if ($rsa) { $rsa.Dispose() } }
        }
        default { throw (New-IbrProtectionException -Message "Unsupported protection kind '$kind'." -Reason Unsupported) }
    }
    $check = [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData([ArraySegment[byte]]::new($material, 32, 32).ToArray()))
    if ($check -ne [string]$ProtectionHeader.keyCheck) {
        [Security.Cryptography.CryptographicOperations]::ZeroMemory($material)
        $text = if ($kind -eq 'Password') { 'Wrong password: the archive cannot be opened.' } else { 'Wrong certificate: the archive cannot be opened.' }
        throw (New-IbrProtectionException -Message $text -Reason WrongKey)
    }
    return , $material
}

#endregion

#region Chunk primitives

function Get-IbrChunkNonce {
    param([byte[]]$Prefix, [uint32]$Counter)
    $nonce = [byte[]]::new(12)
    [Array]::Copy($Prefix, 0, $nonce, 0, 8)
    for ($i = 0; $i -lt 4; $i++) { $nonce[11 - $i] = [byte](($Counter -shr (8 * $i)) -band 0xFF) }
    return , $nonce
}

function Get-IbrChunkData {
    param([byte[]]$HeaderHash, [uint64]$Counter, [bool]$Final)
    $data = [byte[]]::new(41)
    [Array]::Copy($HeaderHash, 0, $data, 0, 32)
    for ($i = 0; $i -lt 8; $i++) { $data[39 - $i] = [byte](($Counter -shr (8 * $i)) -band 0xFF) }
    $data[40] = $(if ($Final) { 1 } else { 0 })
    return , $data
}

function Read-IbrStreamBlock {
    param([IO.Stream]$Stream, [int]$Count)
    $buffer = [byte[]]::new($Count)
    $offset = 0
    while ($offset -lt $Count) {
        $read = $Stream.Read($buffer, $offset, $Count - $offset)
        if ($read -le 0) { throw (New-IbrProtectionException -Message 'The archive is truncated.' -Reason Corrupted) }
        $offset += $read
    }
    return , $buffer
}

function Read-IbrArchiveHeaderBlock {
    param([IO.Stream]$Stream)
    $magic = [byte[]]::new(8)
    if ($Stream.Read($magic, 0, 8) -ne 8 -or -not [Linq.Enumerable]::SequenceEqual($magic, $script:IbrArchiveMagic)) { throw (New-IbrProtectionException -Message 'This file is not a Smart Intune Backup & Recovery archive.' -Reason Unsupported) }
    $length = [BitConverter]::ToUInt32((Read-IbrStreamBlock -Stream $Stream -Count 4), 0)
    if ($length -lt 2 -or $length -gt $script:IbrArchiveMaxHeader) { throw (New-IbrProtectionException -Message 'The archive header is damaged.' -Reason Corrupted) }
    $bytes = Read-IbrStreamBlock -Stream $Stream -Count ([int]$length)
    try { $header = ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString($bytes)) -DateKind String -Depth 20 }
    catch { throw (New-IbrProtectionException -Message 'The archive header is damaged.' -Reason Corrupted) }
    if ([int]$header.format -ne 1 -or [string]$header.cipher -ne 'AES-256-GCM') { throw (New-IbrProtectionException -Message ("Archive format {0} / {1} is not supported by this version." -f $header.format, $header.cipher) -Reason Unsupported) }
    return [pscustomobject]@{ Header = $header; Hash = [Security.Cryptography.SHA256]::HashData($bytes) }
}

#endregion

#region Archive operations

function Read-IbrArchiveHeader {
    <#
    .SYNOPSIS
        Reads the public header of an archive (metadata for lists; no key needed). The header is
        authenticated only when the archive is opened.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    $stream = [IO.File]::OpenRead($Path)
    try { return (Read-IbrArchiveHeaderBlock -Stream $stream).Header }
    finally { $stream.Dispose() }
}

function Test-IbrArchivePath {
    param([string]$Path)
    return ($Path -and $Path.EndsWith($script:IbrArchiveExtension, [StringComparison]::OrdinalIgnoreCase))
}

function Write-IbrArchive {
    <#
    .SYNOPSIS
        Encrypts a stream, from its position to its end, into a new archive file. The caller checks
        the file written and clears the key.
    #>
    param([Parameter(Mandatory = $true)][IO.Stream]$InputStream, [Parameter(Mandatory = $true)][psobject]$Key, [Parameter(Mandatory = $true)][string]$Path, [Collections.IDictionary]$Metadata = @{})
    $noncePrefix = [Security.Cryptography.RandomNumberGenerator]::GetBytes(8)
    $header = [ordered]@{
        format = 1; cipher = 'AES-256-GCM'; chunkSize = $script:IbrArchiveChunkSize; noncePrefix = [Convert]::ToBase64String($noncePrefix)
        protection = $Key.Header; metadata = $Metadata
    }
    $headerBytes = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $header -Depth 10 -Compress))
    $headerHash = [Security.Cryptography.SHA256]::HashData($headerBytes)
    $aes = [Security.Cryptography.AesGcm]::new([ArraySegment[byte]]::new($Key.Material, 0, 32).ToArray(), 16)
    $output = [IO.File]::Create($Path)
    try {
        $output.Write($script:IbrArchiveMagic, 0, 8)
        $output.Write([BitConverter]::GetBytes([uint32]$headerBytes.Length), 0, 4)
        $output.Write($headerBytes, 0, $headerBytes.Length)
        $remaining = $InputStream.Length - $InputStream.Position
        [uint32]$counter = 0
        $buffer = [byte[]]::new($script:IbrArchiveChunkSize)
        do {
            $size = [int][Math]::Min([int64]$script:IbrArchiveChunkSize, $remaining)
            $offset = 0
            while ($offset -lt $size) {
                $read = $InputStream.Read($buffer, $offset, $size - $offset)
                if ($read -le 0) { throw 'The file to encrypt became shorter while it was read.' }
                $offset += $read
            }
            $remaining -= $size
            $final = $remaining -le 0
            $plain = [byte[]]::new($size)
            [Array]::Copy($buffer, $plain, $size)
            $cipher = [byte[]]::new($size)
            $tag = [byte[]]::new(16)
            $aes.Encrypt((Get-IbrChunkNonce -Prefix $noncePrefix -Counter $counter), $plain, $cipher, $tag, (Get-IbrChunkData -HeaderHash $headerHash -Counter $counter -Final $final))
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

function New-IbrPlainWorkPath {
    # New folder name for clear working files, in the temporary folder of the user: on this computer only.
    # The viewer and the backup retention know this name when a killed program leaves the folder behind.
    return (Join-Path ([IO.Path]::GetTempPath()) ('SmartM365-IBR-Backup-' + [guid]::NewGuid().ToString('N')))
}

function Protect-IbrBackupFolder {
    <#
    .SYNOPSIS
        Zips and encrypts a backup folder into <folder>.ibrenc. The plaintext folder is removed
        only after the archive has been written and authenticated again. The clear zip is written in the
        temporary folder of the user, never beside the archive.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][psobject]$Protection,
        [Parameter(Mandatory = $true)][string]$DestinationPath,
        [hashtable]$Metadata = @{},
        [switch]$RemoveSource
    )
    if (-not $PSCmdlet.ShouldProcess($DestinationPath, 'Write encrypted backup archive')) { return $null }
    $zipFolder = New-IbrPlainWorkPath
    $zipPath = Join-Path $zipFolder 'backup.zip'
    $workPath = $DestinationPath + '.partial'
    $key = New-IbrArchiveKey -Protection $Protection
    try {
        [void][IO.Directory]::CreateDirectory($zipFolder)
        [IO.Compression.ZipFile]::CreateFromDirectory($Path, $zipPath, [IO.Compression.CompressionLevel]::Optimal, $false)
        $plainStream = [IO.File]::OpenRead($zipPath)
        try { Write-IbrArchive -InputStream $plainStream -Key $key -Path $workPath -Metadata $Metadata }
        finally { $plainStream.Dispose() }
    }
    finally {
        [Security.Cryptography.CryptographicOperations]::ZeroMemory($key.Material)
        Remove-IbrPlainFolder -Path $zipFolder
    }
    $check = Test-IbrEncryptedBackup -Path $workPath -Protection $Protection
    if (-not $check.Valid) { Remove-Item -LiteralPath $workPath -Force; throw (New-IbrProtectionException -Message ('The archive written could not be read back: ' + $check.Error) -Reason Corrupted) }
    # Never reports an archive that is not the one just written.
    Move-Item -LiteralPath $workPath -Destination $DestinationPath -ErrorAction Stop
    if ($RemoveSource) { Remove-IbrPlainFolder -Path $Path }
    Write-IbrLog ("Encrypted archive written: {0} ({1}, {2})" -f $DestinationPath, $key.Header.kind, $(if ($key.Header.kind -eq 'Password') { 'PBKDF2-HMAC-SHA256 ' + $key.Header.iterations } else { 'RSA-OAEP-SHA256 ' + $key.Header.thumbprint }))
    return [pscustomobject]@{ Path = $DestinationPath; Kind = [string]$key.Header.kind }
}

function Invoke-IbrArchiveDecryption {
    <#
    .SYNOPSIS
        Decrypts every chunk of an archive. With -OutputPath the plaintext zip is written there;
        with -OutputStream it is written to that stream, which the caller must not use before this
        function has returned; otherwise the chunks are only authenticated. Throws on the first failure.
    #>
    param([string]$Path, [AllowNull()][psobject]$Protection, [string]$OutputPath = '', [AllowNull()][IO.Stream]$OutputStream)
    $stream = [IO.File]::OpenRead($Path)
    $output = $OutputStream
    $material = $null
    try {
        $block = Read-IbrArchiveHeaderBlock -Stream $stream
        $header = $block.Header
        $chunkSize = [int]$header.chunkSize
        if ($chunkSize -lt 1024 -or $chunkSize -gt 67108864) { throw (New-IbrProtectionException -Message 'The archive header is damaged (chunk size).' -Reason Corrupted) }
        $noncePrefix = [Convert]::FromBase64String([string]$header.noncePrefix)
        if ($noncePrefix.Length -ne 8) { throw (New-IbrProtectionException -Message 'The archive header is damaged (nonce).' -Reason Corrupted) }
        $material = Open-IbrArchiveKey -ProtectionHeader $header.protection -Protection $Protection
        $aes = [Security.Cryptography.AesGcm]::new([ArraySegment[byte]]::new($material, 0, 32).ToArray(), 16)
        if ($OutputPath) { $output = [IO.File]::Create($OutputPath) }
        try {
            [uint32]$counter = 0
            $finalSeen = $false
            while (-not $finalSeen) {
                $size = [BitConverter]::ToUInt32((Read-IbrStreamBlock -Stream $stream -Count 4), 0)
                if ($size -gt $chunkSize) { throw (New-IbrProtectionException -Message 'The archive is damaged (chunk length).' -Reason Corrupted) }
                $cipher = Read-IbrStreamBlock -Stream $stream -Count ([int]$size)
                $tag = Read-IbrStreamBlock -Stream $stream -Count 16
                $final = $stream.Position -ge $stream.Length
                $plain = [byte[]]::new($size)
                try { $aes.Decrypt((Get-IbrChunkNonce -Prefix $noncePrefix -Counter $counter), $cipher, $tag, $plain, (Get-IbrChunkData -HeaderHash $block.Hash -Counter $counter -Final $final)) }
                catch { throw (New-IbrProtectionException -Message ("The archive is damaged or was changed: chunk {0} fails authentication." -f $counter) -Reason Corrupted) }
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

function Test-IbrEncryptedBackup {
    <#
    .SYNOPSIS
        Authenticates every chunk of an archive without writing any plaintext.
        Returns Valid, Reason (WrongKey, NoKey, Corrupted, Unsupported) and Error.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    try {
        $header = Invoke-IbrArchiveDecryption -Path $Path -Protection $Protection
        return [pscustomobject]@{ Valid = $true; Reason = ''; Error = ''; Header = $header }
    }
    catch {
        $reason = if ($_.Exception.Data.Contains('IbrProtection')) { [string]$_.Exception.Data['IbrProtection'] } else { 'Corrupted' }
        return [pscustomobject]@{ Valid = $false; Reason = $reason; Error = $_.Exception.Message; Header = $null }
    }
}

function Protect-IbrFile {
    <#
    .SYNOPSIS
        Encrypts one file, given as an open stream, into an archive: same format and same read-back
        check as a backup, without a zip and without a plaintext copy. The metadata gets the plaintext
        length (plainLength). A file that cannot be written or read back is removed.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)][IO.Stream]$InputStream,
        [Parameter(Mandatory = $true)][psobject]$Protection,
        [Parameter(Mandatory = $true)][string]$DestinationPath,
        [Collections.IDictionary]$Metadata = @{}
    )
    if (-not $PSCmdlet.ShouldProcess($DestinationPath, 'Write encrypted file')) { return }
    if (Test-Path -LiteralPath $DestinationPath) { throw "File $DestinationPath already exists." }
    $workPath = $DestinationPath + '.partial'
    $InputStream.Position = 0
    $values = [ordered]@{}
    foreach ($name in $Metadata.Keys) { $values[$name] = $Metadata[$name] }
    $values['plainLength'] = [int64]$InputStream.Length
    $key = New-IbrArchiveKey -Protection $Protection
    # Opened first: the partial file of another run is never removed.
    $mine = $false
    try {
        [IO.File]::Open($workPath, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None).Dispose()
        $mine = $true
        Write-IbrArchive -InputStream $InputStream -Key $key -Path $workPath -Metadata $values
        $check = Test-IbrEncryptedBackup -Path $workPath -Protection $Protection
        if (-not $check.Valid) { throw (New-IbrProtectionException -Message ('The file written could not be read back: ' + $check.Error) -Reason Corrupted) }
        [IO.File]::Move($workPath, $DestinationPath)
        $mine = $false
    }
    finally {
        [Security.Cryptography.CryptographicOperations]::ZeroMemory($key.Material)
        if ($mine) { Remove-Item -LiteralPath $workPath -Force -ErrorAction SilentlyContinue }
    }
}

function Test-IbrProtectedFile {
    <#
    .SYNOPSIS
        Checks a file of Protect-IbrFile. Quick: the key opens it and its length is the expected one.
        Otherwise every chunk is authenticated and the SHA-256 of the plaintext is returned; no
        plaintext is written. Returns Valid, Reason, Error, Metadata and Sha256.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection, [switch]$Quick)
    $result = [pscustomobject]@{ Valid = $false; Reason = ''; Error = ''; Metadata = $null; Sha256 = '' }
    try {
        if ($Quick) {
            $stream = [IO.File]::OpenRead($Path)
            try {
                $header = (Read-IbrArchiveHeaderBlock -Stream $stream).Header
                $start = $stream.Position
                $length = $stream.Length
            }
            finally { $stream.Dispose() }
            $material = Open-IbrArchiveKey -ProtectionHeader $header.protection -Protection $Protection
            [Security.Cryptography.CryptographicOperations]::ZeroMemory($material)
            $plain = [int64]$header.metadata.plainLength
            $chunks = [Math]::Max([int64]1, [int64][Math]::Ceiling([decimal]$plain / [int]$header.chunkSize))
            if ($length -ne $start + $plain + 20 * $chunks) { throw (New-IbrProtectionException -Message 'The file is truncated or has a wrong length.' -Reason Corrupted) }
        }
        else {
            $sha = [Security.Cryptography.SHA256]::Create()
            $output = [Security.Cryptography.CryptoStream]::new([IO.Stream]::Null, $sha, [Security.Cryptography.CryptoStreamMode]::Write)
            try {
                $header = Invoke-IbrArchiveDecryption -Path $Path -Protection $Protection -OutputStream $output
                $output.FlushFinalBlock()
                $result.Sha256 = [Convert]::ToHexString($sha.Hash)
            }
            finally { $output.Dispose(); $sha.Dispose() }
        }
        $result.Metadata = $header.metadata
        $result.Valid = $true
    }
    catch {
        $result.Reason = if ($_.Exception.Data.Contains('IbrProtection')) { [string]$_.Exception.Data['IbrProtection'] } else { 'Corrupted' }
        $result.Error = $_.Exception.Message
    }
    return $result
}

class IbrArchiveStream : IO.Stream {
    # Plaintext of an archive, read only and seekable: one chunk at a time is authenticated, then kept in
    # memory. No plaintext file, whatever the size.
    hidden [IO.Stream]$Source
    hidden [Security.Cryptography.AesGcm]$Aes
    hidden [byte[]]$NoncePrefix
    hidden [byte[]]$HeaderHash
    hidden [int]$ChunkSize
    hidden [int64]$Start
    hidden [int64]$Size
    hidden [int64]$At = 0
    hidden [int64]$Loaded = -1
    hidden [byte[]]$Plain = [byte[]]::new(0)

    IbrArchiveStream([IO.Stream]$source, [Security.Cryptography.AesGcm]$aes, [byte[]]$noncePrefix, [byte[]]$headerHash, [int]$chunkSize, [int64]$start, [int64]$size) {
        $this.Source = $source; $this.Aes = $aes; $this.NoncePrefix = $noncePrefix; $this.HeaderHash = $headerHash
        $this.ChunkSize = $chunkSize; $this.Start = $start; $this.Size = $size
    }
    [bool] get_CanRead() { return $true }
    [bool] get_CanSeek() { return $true }
    [bool] get_CanWrite() { return $false }
    [int64] get_Length() { return $this.Size }
    [int64] get_Position() { return $this.At }
    [void] set_Position([int64]$value) { [void]$this.Seek($value, [IO.SeekOrigin]::Begin) }
    [int64] Seek([int64]$offset, [IO.SeekOrigin]$origin) {
        $wanted = $offset
        if ($origin -eq [IO.SeekOrigin]::Current) { $wanted += $this.At } elseif ($origin -eq [IO.SeekOrigin]::End) { $wanted += $this.Size }
        if ($wanted -lt 0) { throw [IO.IOException]::new('Position before the start of the file.') }
        $this.At = $wanted
        return $wanted
    }
    hidden [void] Load([int64]$index) {
        if ($index -eq $this.Loaded) { return }
        [Security.Cryptography.CryptographicOperations]::ZeroMemory($this.Plain)
        $this.Loaded = -1
        $this.Plain = Read-IbrArchiveChunk -Stream $this.Source -Aes $this.Aes -NoncePrefix $this.NoncePrefix -HeaderHash $this.HeaderHash -ChunkSize $this.ChunkSize -Start $this.Start -Size $this.Size -Index $index
        $this.Loaded = $index
    }
    [int] Read([byte[]]$buffer, [int]$offset, [int]$count) {
        $done = 0
        while ($done -lt $count -and $this.At -lt $this.Size) {
            $index = [int64][Math]::Floor([decimal]$this.At / $this.ChunkSize)
            $this.Load($index)
            $from = [int]($this.At - $index * $this.ChunkSize)
            $copied = [Math]::Min($count - $done, $this.Plain.Length - $from)
            [Array]::Copy($this.Plain, $from, $buffer, $offset + $done, $copied)
            $done += $copied
            $this.At += $copied
        }
        return $done
    }
    [void] Flush() { }
    [void] SetLength([int64]$value) { throw [NotSupportedException]::new() }
    [void] Write([byte[]]$buffer, [int]$offset, [int]$count) { throw [NotSupportedException]::new() }
    [void] Dispose([bool]$disposing) {
        if ($disposing -and $null -ne $this.Source) {
            [Security.Cryptography.CryptographicOperations]::ZeroMemory($this.Plain)
            $this.Aes.Dispose()
            $this.Source.Dispose()
            $this.Source = $null
        }
    }
}

function Read-IbrArchiveChunk {
    # One authenticated chunk of a file of Protect-IbrFile, whose chunks all have the same size but the last one.
    param([IO.Stream]$Stream, [Security.Cryptography.AesGcm]$Aes, [byte[]]$NoncePrefix, [byte[]]$HeaderHash, [int]$ChunkSize, [int64]$Start, [int64]$Size, [int64]$Index)
    $expected = [int][Math]::Min([int64]$ChunkSize, $Size - $Index * $ChunkSize)
    $Stream.Position = $Start + $Index * ([int64]$ChunkSize + 20)
    $length = [BitConverter]::ToUInt32((Read-IbrStreamBlock -Stream $Stream -Count 4), 0)
    if ($length -ne $expected) { throw (New-IbrProtectionException -Message 'The archive is damaged (chunk length).' -Reason Corrupted) }
    $cipher = Read-IbrStreamBlock -Stream $Stream -Count $expected
    $tag = Read-IbrStreamBlock -Stream $Stream -Count 16
    $plain = [byte[]]::new($expected)
    try { $Aes.Decrypt((Get-IbrChunkNonce -Prefix $NoncePrefix -Counter ([uint32]$Index)), $cipher, $tag, $plain, (Get-IbrChunkData -HeaderHash $HeaderHash -Counter ([uint64]$Index) -Final ($Stream.Position -ge $Stream.Length))) }
    catch { throw (New-IbrProtectionException -Message ("The archive is damaged or was changed: chunk {0} fails authentication." -f $Index) -Reason Corrupted) }
    return , $plain
}

function Open-IbrProtectedFile {
    <#
    .SYNOPSIS
        Opens a file of Protect-IbrFile as a read-only stream of its plaintext, without writing any
        plaintext. The file cannot be changed while the stream is open. The caller closes the stream.
        Returns Stream and Metadata; the metadata are authenticated with the first chunk read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    $material = $null
    $opened = $false
    try {
        $block = Read-IbrArchiveHeaderBlock -Stream $stream
        $header = $block.Header
        $start = $stream.Position
        $chunkSize = [int]$header.chunkSize
        $noncePrefix = [Convert]::FromBase64String([string]$header.noncePrefix)
        if ($chunkSize -lt 1024 -or $chunkSize -gt 67108864 -or $noncePrefix.Length -ne 8) { throw (New-IbrProtectionException -Message 'The archive header is damaged.' -Reason Corrupted) }
        if ($null -eq $header.metadata.PSObject.Properties['plainLength']) { throw (New-IbrProtectionException -Message 'This archive does not hold a single file.' -Reason Unsupported) }
        $size = [int64]$header.metadata.plainLength
        $chunks = [Math]::Max([int64]1, [int64][Math]::Ceiling([decimal]$size / $chunkSize))
        if ($size -lt 0 -or $stream.Length -ne $start + $size + 20 * $chunks) { throw (New-IbrProtectionException -Message 'The file is truncated or has a wrong length.' -Reason Corrupted) }
        $material = Open-IbrArchiveKey -ProtectionHeader $header.protection -Protection $Protection
        $aes = [Security.Cryptography.AesGcm]::new([ArraySegment[byte]]::new($material, 0, 32).ToArray(), 16)
        $plain = [IbrArchiveStream]::new($stream, $aes, $noncePrefix, $block.Hash, $chunkSize, $start, $size)
        $opened = $true
        return [pscustomobject]@{ Stream = $plain; Metadata = $header.metadata }
    }
    finally {
        if ($null -ne $material) { [Security.Cryptography.CryptographicOperations]::ZeroMemory($material) }
        if (-not $opened) { $stream.Dispose() }
    }
}

function Expand-IbrEncryptedBackup {
    <#
    .SYNOPSIS
        Opens an archive into a new folder: every chunk is authenticated first, and the zip is
        extracted only when the whole archive is authentic. Returns the folder path; the caller
        removes it with Remove-IbrPlainFolder when done.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection, [Parameter(Mandatory = $true)][string]$Destination)
    if (-not $PSCmdlet.ShouldProcess($Destination, 'Extract encrypted backup')) { return $null }
    if (Test-Path -LiteralPath $Destination) { throw "Destination $Destination already exists." }
    $parent = Split-Path -Path $Destination -Parent
    [void][IO.Directory]::CreateDirectory($parent)
    $zipPath = Join-Path $parent ('.ibr-' + [guid]::NewGuid().ToString('N') + '.zip.tmp')
    try {
        [void](Invoke-IbrArchiveDecryption -Path $Path -Protection $Protection -OutputPath $zipPath)
        # Authenticated: only now the zip is opened. Entries outside the destination are refused.
        $root = [IO.Path]::GetFullPath($Destination).TrimEnd('\') + '\'
        $archive = [IO.Compression.ZipFile]::OpenRead($zipPath)
        try {
            foreach ($entry in $archive.Entries) {
                $target = [IO.Path]::GetFullPath((Join-Path $Destination $entry.FullName))
                if (-not $target.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { throw (New-IbrProtectionException -Message 'The archive contains a path outside its folder.' -Reason Corrupted) }
                if ($entry.FullName.EndsWith('/')) { [void][IO.Directory]::CreateDirectory($target); continue }
                [void][IO.Directory]::CreateDirectory((Split-Path -Path $target -Parent))
                [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $target, $false)
            }
        }
        finally { $archive.Dispose() }
    }
    catch {
        if (Test-Path -LiteralPath $Destination) { Remove-IbrPlainFolder -Path $Destination }
        throw
    }
    finally { if (Test-Path -LiteralPath $zipPath) { Remove-IbrPlainFile -Path $zipPath } }
    return $Destination
}

function Open-IbrArchiveContent {
    <#
    .SYNOPSIS
        Opens an archive in memory: no plaintext file is written. Every chunk is authenticated
        first, and the zip is read only when the whole archive is authentic. Returns the content
        (the caller closes it with Close-IbrBackupContent), or nothing when the archive is too large
        for this method: the caller then uses Expand-IbrEncryptedBackup.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path, [AllowNull()][psobject]$Protection)
    $resolved = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
    $size = [IO.FileInfo]::new($resolved).Length
    if ($size -gt $script:IbrArchiveMemoryLimit) { return $null }
    $content = New-IbrBackupContent -Root ([IO.Path]::Combine([IO.Path]::GetDirectoryName($resolved), [IO.Path]::GetFileNameWithoutExtension($resolved)))
    $content.InMemory = $true
    # The plaintext is always shorter than the archive: one buffer, never moved, overwritten at the end.
    $content.Buffer = [byte[]]::new($size)
    $opened = $false
    try {
        $stream = [IO.MemoryStream]::new($content.Buffer)
        [void](Invoke-IbrArchiveDecryption -Path $resolved -Protection $Protection -OutputStream $stream)
        # Authenticated: only now the zip is opened. The same paths are refused as in an extraction.
        $stream.SetLength($stream.Position)
        $content.Archive = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read)
        $root = [IO.Path]::GetFullPath($content.Root).TrimEnd('\') + '\'
        foreach ($entry in $content.Archive.Entries) {
            $target = [IO.Path]::GetFullPath($root + $entry.FullName)
            if (-not $target.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { throw (New-IbrProtectionException -Message 'The archive contains a path outside its folder.' -Reason Corrupted) }
            if ($entry.FullName.EndsWith('/')) { continue }
            $relative = $target.Substring($root.Length).Replace('\', '/')
            if (-not $content.Files.TryAdd($relative, $entry)) { throw (New-IbrProtectionException -Message 'The archive contains the same file twice.' -Reason Corrupted) }
            $content.Names.Add($relative)
            $content.Sizes[$relative] = $entry.Length
        }
        $opened = $true
        return $content
    }
    finally { if (-not $opened) { Close-IbrBackupContent -Content $content } }
}

function Remove-IbrPlainFile {
    <#
    .SYNOPSIS
        Overwrites a plaintext temporary file with zeros, then deletes it (best effort on SSDs).
    #>
    param([Parameter(Mandatory = $true)][string]$Path)
    try {
        $length = (Get-Item -LiteralPath $Path).Length
        $stream = [IO.File]::OpenWrite($Path)
        try {
            $zeros = [byte[]]::new(65536)
            $written = 0L
            while ($written -lt $length) { $count = [int][Math]::Min(65536L, $length - $written); $stream.Write($zeros, 0, $count); $written += $count }
            $stream.Flush()
        }
        finally { $stream.Dispose() }
    }
    catch { Write-Verbose ("Plaintext file not overwritten: {0}" -f $_.Exception.Message) }
    Remove-Item -LiteralPath $Path -Force
}

function Remove-IbrPlainFolder {
    <#
    .SYNOPSIS
        Removes a plaintext backup folder (files overwritten first).
    #>
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return }
    foreach ($file in @(Get-ChildItem -LiteralPath $Path -Recurse -File -Force)) { Remove-IbrPlainFile -Path $file.FullName }
    Remove-Item -LiteralPath $Path -Recurse -Force
}

#endregion

Export-ModuleMember -Function @(
    'New-IbrProtectionException', 'New-IbrPasswordProtection', 'Test-IbrSecureStringEqual', 'New-IbrCertificateProtection', 'Find-IbrCertificate', 'Read-IbrArchiveHeader', 'Test-IbrArchivePath',
    'Protect-IbrBackupFolder', 'Protect-IbrFile', 'Test-IbrProtectedFile', 'Open-IbrProtectedFile', 'Test-IbrEncryptedBackup', 'Expand-IbrEncryptedBackup', 'Open-IbrArchiveContent', 'New-IbrPlainWorkPath', 'Remove-IbrPlainFolder', 'Remove-IbrPlainFile'
)

# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCDdLjCU3HkLrt/8
# 2yjNJ1/HQyOsqZS36z9B+Ksu4FHIT6CCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIExf4bnTNdC2Um5ZIfYlG2jlY4nLmMrx8xRPw5CXHCMKMA0GCSqG
# SIb3DQEBAQUABIIBgCrKcOuvnxAWee9xQb3aviMzMaz6efg7fZjcydDZ4OoK/ZkK
# y1pXdYyAdIYlnxRKhycPM3hTKM1ys5JoQYkgL7HdaPivCccwTaagkLfOSWcXJCp3
# /kjshOz3q4K8vhiVv9voPoHE4MsRwcDZ7vuVoEYFyCur+dIjLL/tt2t8zBXII4fR
# B2jrrqTtZYm6b9D7r29YL0hGPyJV26NN2ssoDN/tcM45VqH1BBkCXdj88U4Dg7IP
# xI4eZurd6jTwBoeh63/ROxvzJbWAqvP+f9SBxaWkNgaigO7/zN1uCu6TjfBq76Up
# UCZ03kucY9vJH7ekyR+mWelAzSe1Wynkes8N/c4iZ1YVmRt2ysBNntrhtEYLDtvj
# /0onWCEhjwZsAbV3PX5B+MobhPO2MlIQErvNe4VuX9p/Nh6gC3D1QJXzpNWiYIwG
# kiONvwT8az2I4TABti67dkP8iyzYyUCEEOc7WaEF/2rNZNg/Bob2paqryU7Q+VpT
# 0l8d+BCIs1eCDP6g6KGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTMz
# MjBaMC8GCSqGSIb3DQEJBDEiBCA9jMvKlljygdB9a2FpDP2S1bp2CzeX4SO3hBwR
# flFp0zANBgkqhkiG9w0BAQEFAASCAgBDOkrUtixxGb3Z3mnb1Xl9ey0+gfh0Xep6
# ZMPrkkAYrptd7VumNkLhT5qsKP4oPhl9d86G4ABtIgZpjebFUSQ3qqC/oCjY5mrk
# C1tGc4dL9YCIdrq7eqM6tBBS/w9lIYGzYz7bfsqd2nNC+sWshloS0Rn/eQuUaQn2
# uLr8PXpntKQsjyxwikyXwCdL3D54C57KzciZaFJz4MihDlmc7uiftvt0oW0r1c+4
# hSoXDY17T/e7Lx1i6em4KSI+rIlHHnMbpRV9wgkCcjgBRRYa5w2lkZymUnP9+l+f
# NBs6Acd0n4k5jrHh7BKUvmL6iTxhKji8N2vjxhDICU5PCv4itYyVYm8bxRvqS/9G
# V3FmjbQvky3i4FxGdS+MkPKWLqReLi+ckq5BDNB9ZmD2FQc+p2cNHBZTkU8E12WQ
# 0QjPU8Nbl7FERdDwiyCLlQcwz5+tsnbufoGYgomiQekdRfmMIY8I3Z2yc2yFikeV
# Punf3cAPtPkjunVGC3aStsSAtDqm22NIe49neC/iEaVQ69unLN0iTbTMJV2BwUBO
# ORzahkkZSJRzu7G9XW3riYMjhWphM6aPHnSImPjheWir8rpAVsfQmS2VaO5/R4gx
# ls9LoQj0iwX+vDwtiavJILpwECPmPe7Fqo7ZFcDJRmhl9meg+7CjUbEy+wfmZv7Y
# lDzsr9CgWQ==
# SIG # End signature block
