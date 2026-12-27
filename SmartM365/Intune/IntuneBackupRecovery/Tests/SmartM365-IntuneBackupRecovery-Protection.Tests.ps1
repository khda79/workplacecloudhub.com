#Requires -Version 7.5
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Offline tests of L5: encrypted archives (AES-256-GCM), "Include secrets", certificate
    (app-only) sign-in checks and read-only session, scheduled backup jobs, retention, backup
    schema migrations and comparisons. Certificates are created in memory; no certificate
    store, no network request.

.VERSION
    1.1.0
#>

BeforeAll {
    $script:AppRoot = Split-Path -Path $PSScriptRoot -Parent
    foreach ($module in @('Modules\SmartM365.IntuneBackupRecovery.Core.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Catalog.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Graph.psm1', 'Modules\Adapters\SmartM365.IntuneBackupRecovery.Adapters.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Protection.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Backup.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Validate.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Mapping.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Restore.psm1', 'Modules\SmartM365.IntuneBackupRecovery.Compare.psm1')) {
        Import-Module (Join-Path $script:AppRoot $module) -Force
    }
    . (Join-Path $PSScriptRoot 'SmartM365-IntuneBackupRecovery-TestHelpers.ps1')
    $script:LogLines = [Collections.Generic.List[string]]::new()
    Set-IbrLogSink -Sink { param($Line) $script:LogLines.Add([string]$Line) } -Console $false
    Set-IbrLogPath -Path ''
    Set-IbrGraphSettings -BaseUri 'https://graph.microsoft.com/beta' -V1BaseUri 'https://graph.microsoft.com/v1.0' -MaxRetries 1 -SleepMultiplier 0
    $script:Catalog = Import-IbrCatalog -Path (Get-IbrTestCatalogPath) -KnownAdapters (Get-IbrAdapterName)
    $script:SourceTenant = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'
    $script:TargetTenant = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'
    $script:Secret = 'FakeOmaSecret-7Q2x-NotReal'
    $script:AllTypes = @(Select-IbrCatalogType -Catalog $script:Catalog)

    function New-TestPassword([string]$Text = 'Correct-Horse-Battery-42') { $secure = [Security.SecureString]::new(); foreach ($character in $Text.ToCharArray()) { $secure.AppendChar($character) }; $secure }
    function New-TestProtection([string]$Text = 'Correct-Horse-Battery-42') { New-IbrPasswordProtection -Password (New-TestPassword $Text) -Iterations 100000 }
    function New-TestCertificate {
        param([datetime]$NotBefore = [datetime]::Now.AddDays(-1), [datetime]$NotAfter = [datetime]::Now.AddDays(365), [string]$Subject = 'CN=Smart IBR test')
        $rsa = [Security.Cryptography.RSA]::Create(2048)
        $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new($Subject, $rsa, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
        return $request.CreateSelfSigned([DateTimeOffset]$NotBefore, [DateTimeOffset]$NotAfter)
    }
    function New-TestFolder([string]$Name, [int]$BigBytes = 0) {
        $folder = Join-Path $TestDrive $Name
        New-Item -ItemType Directory -Path (Join-Path $folder 'Type') -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $folder 'manifest.json'), '{"marker":"PlainMarker-Visible-Text"}')
        if ($BigBytes -gt 0) { [IO.File]::WriteAllBytes((Join-Path $folder 'Type\big.bin'), [Security.Cryptography.RandomNumberGenerator]::GetBytes($BigBytes)) }
        return $folder
    }
    function New-TestArchive([string]$Name, $Protection = (New-TestProtection), [int]$BigBytes = 0) {
        $folder = New-TestFolder -Name $Name -BigBytes $BigBytes
        return (Protect-IbrBackupFolder -Path $folder -Protection $Protection -DestinationPath ($folder + '.ibrenc') -Metadata @{ tenantId = 'x'; objects = 29 } -RemoveSource -Confirm:$false).Path
    }
    function Edit-TestArchiveFile([string]$Path, [string]$NewPath, [scriptblock]$Change) {
        $bytes = [Collections.Generic.List[byte]]::new([byte[]][IO.File]::ReadAllBytes($Path))
        & $Change $bytes
        [IO.File]::WriteAllBytes($NewPath, $bytes.ToArray())
        return $NewPath
    }
    function Get-TestBackupLeaf([string]$Root) { @(Get-ChildItem -LiteralPath $Root -Recurse -Directory | Where-Object { Test-Path (Join-Path $_.FullName 'manifest.json') })[0].FullName }
}

AfterAll { Clear-IbrFakeGraph; Set-IbrGraphSessionMode -Mode ReadWrite }

Describe 'Encrypted archives (AES-256-GCM)' {
    It 'round trips a folder with a password and leaves no plaintext behind' {
        $archive = New-TestArchive -Name 'roundtrip' -BigBytes 2500000
        Test-Path (Join-Path $TestDrive 'roundtrip') | Should -BeFalse -Because 'the plaintext folder is removed after the archive is checked'
        @(Get-ChildItem -LiteralPath $TestDrive -Filter '*.tmp' -Recurse).Count | Should -Be 0
        (Test-IbrEncryptedBackup -Path $archive -Protection (New-TestProtection)).Valid | Should -BeTrue
        $out = Expand-IbrEncryptedBackup -Path $archive -Protection (New-TestProtection) -Destination (Join-Path $TestDrive 'roundtrip-out') -Confirm:$false
        (Get-Item (Join-Path $out 'Type\big.bin')).Length | Should -Be 2500000
        [IO.File]::ReadAllText((Join-Path $out 'manifest.json')) | Should -BeLike '*PlainMarker-Visible-Text*'
    }

    It 'gives its own file to each of two encrypted backups made in the same second' {
        Initialize-IbrFakeGraph
        $arguments = @{ Catalog = $script:Catalog; Types = @($script:AllTypes | Where-Object key -eq 'ScopeTag'); BackupRoot = (Join-Path $TestDrive 'same-second'); TenantId = $script:SourceTenant; Timestamp = ([datetime]::new(2026, 12, 18, 9, 0, 0, [DateTimeKind]::Utc)) }
        $one = Invoke-IbrBackup @arguments -Protection (New-TestProtection)
        $two = Invoke-IbrBackup @arguments -Protection (New-TestProtection 'Another-Password-2027')  # secret-scan:allow
        Clear-IbrFakeGraph
        $two.Path | Should -Not -Be $one.Path
        (Test-IbrEncryptedBackup -Path $two.Path -Protection (New-TestProtection 'Another-Password-2027')).Valid | Should -BeTrue  # secret-scan:allow
        @(Get-ChildItem -LiteralPath (Split-Path $one.Path -Parent)).Count | Should -Be 2 -Because 'nothing partial is left'
    }

    It 'stores no password and no plaintext in the archive file' {
        $archive = New-TestArchive -Name 'noplain'
        $text = [Text.Encoding]::Latin1.GetString([IO.File]::ReadAllBytes($archive))
        $text | Should -Not -BeLike '*Correct-Horse-Battery-42*'
        $text | Should -Not -BeLike '*PlainMarker-Visible-Text*'
        $header = Read-IbrArchiveHeader -Path $archive
        $header.cipher | Should -Be 'AES-256-GCM'
        $header.protection.kdf | Should -Be 'PBKDF2-HMAC-SHA256'
        [Convert]::FromBase64String($header.protection.salt).Length | Should -Be 32
        @($header.protection.PSObject.Properties.Name) | Should -Not -Contain 'password'
    }

    It 'uses a new salt, nonce and key for every archive' {
        $one = Read-IbrArchiveHeader -Path (New-TestArchive -Name 'unique1')
        $two = Read-IbrArchiveHeader -Path (New-TestArchive -Name 'unique2')
        $one.protection.salt | Should -Not -Be $two.protection.salt
        $one.noncePrefix | Should -Not -Be $two.noncePrefix
        $one.protection.keyCheck | Should -Not -Be $two.protection.keyCheck
    }

    It 'derives the key with 600000 PBKDF2 iterations by default and refuses short passwords' {
        (New-IbrPasswordProtection -Password (New-TestPassword)).Iterations | Should -Be 600000
        { New-IbrPasswordProtection -Password (New-TestPassword 'short') } | Should -Throw '*at least 12 characters*'
        { New-IbrPasswordProtection -Password (New-TestPassword) -Iterations 1000 } | Should -Throw
    }

    It 'reports a wrong password as WrongKey and extracts nothing' {
        $archive = New-TestArchive -Name 'wrongpw'
        $check = Test-IbrEncryptedBackup -Path $archive -Protection (New-TestProtection 'Wrong-Password-Here-1')
        $check.Valid | Should -BeFalse
        $check.Reason | Should -Be 'WrongKey'
        $destination = Join-Path $TestDrive 'wrongpw-out'
        { Expand-IbrEncryptedBackup -Path $archive -Protection (New-TestProtection 'Wrong-Password-Here-1') -Destination $destination -Confirm:$false } | Should -Throw '*Wrong password*'
        Test-Path $destination | Should -BeFalse
        { Expand-IbrEncryptedBackup -Path $archive -Protection $null -Destination $destination -Confirm:$false } | Should -Throw '*protected by a password*'
    }

    It 'detects a damaged or changed archive (<Case>) and extracts nothing' -ForEach @(
        @{ Case = 'ciphertext byte'; Change = { param($b) $b[$b.Count - 40] = $b[$b.Count - 40] -bxor 0x01 } }
        @{ Case = 'GCM tag byte'; Change = { param($b) $b[$b.Count - 1] = $b[$b.Count - 1] -bxor 0x80 } }
        @{ Case = 'truncated end'; Change = { param($b) $b.RemoveRange($b.Count - 100, 100) } }
        @{ Case = 'bytes appended'; Change = { param($b) $b.AddRange([byte[]](1, 2, 3, 4, 5, 6, 7, 8)) } }
        @{ Case = 'header metadata changed'; Change = { param($b) $i = [Text.Encoding]::ASCII.GetString($b.ToArray()).IndexOf('"objects":29'); $b[$i + 11] = [byte][char]'8' } }
    ) {
        $archive = New-TestArchive -Name ('damaged-' + ($Case -replace '\W', ''))
        $bad = Edit-TestArchiveFile -Path $archive -NewPath ($archive + '.bad.ibrenc') -Change $Change
        $check = Test-IbrEncryptedBackup -Path $bad -Protection (New-TestProtection)
        $check.Valid | Should -BeFalse
        $check.Reason | Should -Be 'Corrupted'
        $destination = $bad + '.out'
        { Expand-IbrEncryptedBackup -Path $bad -Protection (New-TestProtection) -Destination $destination -Confirm:$false } | Should -Throw
        Test-Path $destination | Should -BeFalse
    }

    It 'detects a removed or reordered chunk in a multi-chunk archive' {
        $archive = New-TestArchive -Name 'chunks' -BigBytes 3000000
        $bytes = [IO.File]::ReadAllBytes($archive)
        $headerLength = [BitConverter]::ToUInt32($bytes, 8)
        $first = 12 + $headerLength
        $chunkLength = 4 + [BitConverter]::ToUInt32($bytes, $first) + 16
        $without = [byte[]]::new($bytes.Length - $chunkLength)
        [Array]::Copy($bytes, 0, $without, 0, $first)
        [Array]::Copy($bytes, $first + $chunkLength, $without, $first, $bytes.Length - $first - $chunkLength)
        [IO.File]::WriteAllBytes(($archive + '.cut.ibrenc'), $without)
        (Test-IbrEncryptedBackup -Path ($archive + '.cut.ibrenc') -Protection (New-TestProtection)).Reason | Should -Be 'Corrupted'
        $swapped = [byte[]]$bytes.Clone()
        $secondLength = 4 + [BitConverter]::ToUInt32($bytes, $first + $chunkLength) + 16
        if ($secondLength -eq $chunkLength) {
            [Array]::Copy($bytes, $first + $chunkLength, $swapped, $first, $chunkLength)
            [Array]::Copy($bytes, $first, $swapped, $first + $chunkLength, $chunkLength)
            [IO.File]::WriteAllBytes(($archive + '.swap.ibrenc'), $swapped)
            (Test-IbrEncryptedBackup -Path ($archive + '.swap.ibrenc') -Protection (New-TestProtection)).Reason | Should -Be 'Corrupted'
        }
    }

    It 'refuses a file that is not an archive' {
        $path = Join-Path $TestDrive 'not-an-archive.ibrenc'
        [IO.File]::WriteAllText($path, 'hello world, not encrypted')
        (Test-IbrEncryptedBackup -Path $path -Protection (New-TestProtection)).Reason | Should -Be 'Unsupported'
    }

    It 'protects with a certificate: private key needed to open, other certificate refused' {
        $certificate = New-TestCertificate
        $archive = New-TestArchive -Name 'cert' -Protection (New-IbrCertificateProtection -Certificate $certificate)
        $header = Read-IbrArchiveHeader -Path $archive
        $header.protection.kind | Should -Be 'Certificate'
        $header.protection.keyWrap | Should -Be 'RSA-OAEP-SHA256'
        (Test-IbrEncryptedBackup -Path $archive -Protection (New-IbrCertificateProtection -Certificate $certificate)).Valid | Should -BeTrue
        $publicOnly = [Security.Cryptography.X509Certificates.X509Certificate2]::new($certificate.Export([Security.Cryptography.X509Certificates.X509ContentType]::Cert))
        (Test-IbrEncryptedBackup -Path $archive -Protection (New-IbrCertificateProtection -Certificate $publicOnly)).Reason | Should -Be 'NoKey'
        (Test-IbrEncryptedBackup -Path $archive -Protection (New-IbrCertificateProtection -Certificate (New-TestCertificate))).Reason | Should -Be 'WrongKey'
    }

    It 'refuses a certificate with an RSA key under 2048 bits' {
        $rsa = [Security.Cryptography.RSA]::Create(1024)
        $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=Smart IBR weak', $rsa, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $weak = $request.CreateSelfSigned([DateTimeOffset][datetime]::Now.AddDays(-1), [DateTimeOffset][datetime]::Now.AddDays(30))
        try { New-IbrCertificateProtection -Certificate $weak } catch { $caught = $_.Exception }
        $caught.Data['IbrProtection'] | Should -Be 'Unsupported'
        $caught.Message | Should -BeLike '*2048*'
    }

    It 'gives exit code 4 to every archive failure' {
        $archive = New-TestArchive -Name 'exitcode'
        try { Expand-IbrEncryptedBackup -Path $archive -Protection (New-TestProtection 'Wrong-Password-Here-1') -Destination (Join-Path $TestDrive 'exitcode-out') -Confirm:$false }
        catch { $caught = $_.Exception }
        $caught.Data['IbrExitCode'] | Should -Be 4
    }
}

Describe 'Encrypted backups and Include secrets' {
    BeforeAll {
        Initialize-IbrFakeWritableGraph
        $script:LogLines.Clear()
        $script:SecretBackup = Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot (Join-Path $TestDrive 'secret-backups') -TenantId $script:SourceTenant -Protection (New-TestProtection) -IncludeSecrets -Timestamp ([datetime]::new(2026, 12, 18, 9, 0, 0, [DateTimeKind]::Utc))
        $script:SecretSource = Open-IbrBackupSource -Path $script:SecretBackup.Path -Catalog $script:Catalog -Protection (New-TestProtection)
        $script:OmaItem = @($script:SecretSource.Items | Where-Object { $_.Secrets })[0]
    }

    It 'refuses Include secrets without encryption' {
        { Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot (Join-Path $TestDrive 'plain-secrets') -TenantId $script:SourceTenant -IncludeSecrets } | Should -Throw '*encrypted backup*'
        Test-Path (Join-Path $TestDrive 'plain-secrets') | Should -BeFalse
    }

    It 'writes one archive and no plaintext folder' {
        $script:SecretBackup.Path | Should -BeLike '*.ibrenc'
        $script:SecretBackup.Encrypted | Should -BeTrue
        @(Get-ChildItem -LiteralPath (Join-Path $TestDrive 'secret-backups') -Recurse -Directory).Count | Should -Be 1 -Because 'only the tenant folder remains'
        $list = @(Get-IbrBackupList -BackupRoot (Join-Path $TestDrive 'secret-backups'))
        $list[0].Encrypted | Should -BeTrue
        $list[0].Secrets | Should -BeTrue
        $list[0].Objects | Should -Be 42
        (Test-IbrBackupPathIntegrity -Path $script:SecretBackup.Path -Protection (New-TestProtection)).Valid | Should -BeTrue
    }

    It 'writes nothing in clear text in the backup folder, which can be synchronized' {
        $before = $env:TMP
        $script:ClearRoot = Join-Path $TestDrive 'synchronized'
        $script:ClearTemp = Join-Path $TestDrive 'clear-temp'
        [void][IO.Directory]::CreateDirectory($script:ClearTemp)
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Protection Write-IbrArchive {
            $script:ClearSeen = @(Get-ChildItem -LiteralPath $script:ClearRoot -Recurse -File -Force | ForEach-Object FullName)
            $script:ClearWork = @(Get-ChildItem -LiteralPath $script:ClearTemp -Recurse -File -Force | ForEach-Object Name)
            throw 'Stopped (simulated).'
        }
        try {
            $env:TMP = $script:ClearTemp
            { Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot $script:ClearRoot -TenantId $script:SourceTenant -Protection (New-TestProtection) -IncludeSecrets } | Should -Throw '*Stopped*'
        }
        finally { $env:TMP = $before }
        $script:ClearSeen | Should -BeNullOrEmpty
        $script:ClearWork | Should -Contain 'secrets.json'
        $script:ClearWork | Should -Contain 'manifest.json'
        @(Get-ChildItem -LiteralPath $script:ClearTemp -Force).Count | Should -Be 0 -Because 'the clear files are removed when the backup fails'
        @(Get-ChildItem -LiteralPath $script:ClearRoot -Recurse -Filter '*.partial').Count | Should -Be 0
    }

    It 'removes the plaintext working folder when an encrypted backup fails' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Backup Save-IbrJsonFile { if ($Path -like '*manifest.json') { throw 'Disk full (simulated).' } }
        $root = Join-Path $TestDrive 'failed-encrypted'
        { Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot $root -TenantId $script:SourceTenant -Protection (New-TestProtection) -IncludeSecrets } | Should -Throw '*Disk full*'
        @(Get-ChildItem -LiteralPath $root -Recurse -File -ErrorAction SilentlyContinue).Count | Should -Be 0
        @(Get-ChildItem -LiteralPath $root -Recurse -Directory -Filter '*.partial' -ErrorAction SilentlyContinue).Count | Should -Be 0
    }

    It 'keeps secret values out of comparison reports' {
        $comparison = Compare-IbrBackupSource -Reference $script:SecretSource -Difference $script:SecretSource -Catalog $script:Catalog
        $folder = Join-Path $TestDrive 'compare-secret'
        [void](Save-IbrCompareReport -Comparison $comparison -Folder $folder)
        $files = @(Get-ChildItem -LiteralPath $folder -File)
        $files.Count | Should -BeGreaterThan 0
        foreach ($file in $files) { [IO.File]::ReadAllText($file.FullName) | Should -Not -Match ([regex]::Escape($script:Secret)) }
    }

    It 'includes only the secret values Graph returns' {
        $script:SecretSource.Manifest.secretsIncluded | Should -BeTrue
        $script:SecretSource.Manifest.secretValues | Should -Be 1
        @($script:OmaItem.Secrets)[0].value | Should -Be $script:Secret
        @($script:OmaItem.Envelope.ibr.secretsIncluded) | Should -Contain 'omaSettings[1].value (encrypted, included)'
        @($script:OmaItem.Envelope.ibr.secretsNotExported) | Should -Not -Contain 'omaSettings[1].value (encrypted)'
        $stillMissing = @($script:SecretSource.Items | Where-Object { @($_.Envelope.ibr.secretsNotExported).Count -gt 0 })
        $stillMissing.Count | Should -BeGreaterThan 0 -Because 'Wi-Fi keys and Settings Catalog secrets are never returned by Graph'
    }

    It 'never writes a secret value to the logs or the object files' {
        ($script:LogLines -join "`n") | Should -Not -BeLike "*$($script:Secret)*"
        (ConvertTo-Json -InputObject $script:OmaItem.Envelope -Depth 50) | Should -Not -BeLike "*$($script:Secret)*"
        [Text.Encoding]::Latin1.GetString([IO.File]::ReadAllBytes($script:SecretBackup.Path)) | Should -Not -BeLike "*$($script:Secret)*"
        @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Directory -Filter 'SmartM365-IBR-Open-*' | Where-Object { $_.LastWriteTime -gt (Get-Date).AddMinutes(-5) }).Count | Should -Be 0 -Because 'the extracted copy is removed after loading'
    }

    It 'keeps the value out when Graph refuses to read it' {
        Initialize-IbrFakeWritableGraph -Mutate { param($store) $store.ErrorPatterns['getOmaSettingPlainTextValue'] = 403 }
        $backup = Invoke-IbrBackup -Catalog $script:Catalog -Types @($script:AllTypes | Where-Object { $_.key -eq $script:OmaItem.TypeKey }) -BackupRoot (Join-Path $TestDrive 'secret-403') -TenantId $script:SourceTenant -Protection (New-TestProtection) -IncludeSecrets
        $backup.Status | Should -Be 'CompletedWithWarnings'
        $source = Open-IbrBackupSource -Path $backup.Path -Catalog $script:Catalog -Protection (New-TestProtection)
        $source.Manifest.secretValues | Should -Be 0
        $item = @($source.Items | Where-Object { $_.SourceId -eq $script:OmaItem.SourceId })[0]
        @($item.Envelope.ibr.secretsNotExported) | Should -Contain 'omaSettings[1].value (encrypted)'
        @($item.Envelope.ibr.warnings) -join ' ' | Should -BeLike '*not included*'
    }

    It 'restores the secret value to another tenant without writing it to the journal or the report' {
        Initialize-IbrFakeWritableGraph -Empty -Groups @(@{ id = 'b2000001-0000-4000-8000-000000000001'; displayName = 'Contoso-Paris-Admins' }, @{ id = 'b2000002-0000-4000-8000-000000000002'; displayName = 'Contoso-Devices-Pilot' })
        $types = @($script:Catalog.types | Where-Object { $_.key -eq $script:OmaItem.TypeKey -or $_.referenceKind -in @('scopeTag', 'assignmentFilter') })
        $inventory = Get-IbrTargetInventory -Catalog $script:Catalog -Types $types
        $map = New-IbrReferenceMap -Source $script:SecretSource -Catalog $script:Catalog -Inventory $inventory -TargetTenantId $script:TargetTenant
        $plan = New-IbrRestorePlan -Source $script:SecretSource -Catalog $script:Catalog -Map $map -TargetEnvironment 'Test' -AllowUnvalidatedTypes -IncludeType @($script:OmaItem.TypeKey, 'ScopeTag') -SkipUnresolvedAssignments
        $run = Invoke-IbrRestorePlan -Plan $plan -Source $script:SecretSource -Catalog $script:Catalog -Map $map -RunRoot (Join-Path $TestDrive 'secret-runs') -Confirm:$false
        $write = @($script:IbrFakeStore.Writes | Where-Object { $_.Method -eq 'POST' -and $_.Path -eq '/deviceManagement/deviceConfigurations' -and @($_.Body['omaSettings'] | Where-Object { $null -ne $_ -and $_['omaUri'] -eq './Device/Vendor/MSFT/Contoso/Token' }).Count -gt 0 })[0]
        $setting = @($write.Body['omaSettings'] | Where-Object { $_['omaUri'] -eq './Device/Vendor/MSFT/Contoso/Token' })[0]
        $setting['value'] | Should -Be $script:Secret
        $setting.Contains('isEncrypted') | Should -BeFalse
        $setting.Contains('secretReferenceValueId') | Should -BeFalse
        $item = @($run.Items | Where-Object { $_.sourceId -eq $script:OmaItem.SourceId })[0]
        (@($item.limitations) -join ' ') | Should -BeLike '*restored from the encrypted backup*'
        # Intune returns the value hidden: a documented limit, neither a failure nor a verified value.
        $item.validation.status | Should -Be 'Partial' -Because (@($item.validation.undocumented) -join '; ')
        (@($item.validation.documented) -join ' ') | Should -BeLike '*Contoso/Token*not compared*'
        $stored = @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceConfigurations' | Where-Object { $_.id -eq $item.targetId })[0]
        @($stored.omaSettings | Where-Object { $_.omaUri -eq './Device/Vendor/MSFT/Contoso/Token' })[0].value | Should -Be '****'
        foreach ($file in @(Get-ChildItem -LiteralPath $run.RunFolder -Recurse -File)) {
            [IO.File]::ReadAllText($file.FullName) | Should -Not -BeLike "*$($script:Secret)*" -Because $file.Name
        }
        ($script:LogLines -join "`n") | Should -Not -BeLike "*$($script:Secret)*"
    }
}

Describe 'Validation of a restored secret OMA-URI value' {
    BeforeAll {
        function Get-TestSecretResult([bool]$Second = $true, [scriptblock]$Change, [string[]]$Included = @('omaSettings[0].value (encrypted, included)'), [switch]$PlainOnly, [string]$PlainValue = '') {
            $source = '{"@odata.type":"#microsoft.graph.windows10CustomConfiguration","displayName":"T","omaSettings":[{"omaUri":"./a","displayName":"a","value":"****","isEncrypted":true,"secretReferenceValueId":"old"},{"omaUri":"./b","displayName":"b","value":"1","isEncrypted":false}]}' | ConvertFrom-Json
            $sent = '{"@odata.type":"#microsoft.graph.windows10CustomConfiguration","displayName":"T","omaSettings":[{"omaUri":"./a","displayName":"a","value":"CLEAR-FICTITIOUS"},{"omaUri":"./b","displayName":"b","value":"1","isEncrypted":false}]}' | ConvertFrom-Json
            $target = '{"@odata.type":"#microsoft.graph.windows10CustomConfiguration","displayName":"T","omaSettings":[{"omaUri":"./a","displayName":"a","value":"****","isEncrypted":true,"secretReferenceValueId":"new"},{"omaUri":"./b","displayName":"b","value":"1","isEncrypted":false}]}' | ConvertFrom-Json
            if (-not $Second) { foreach ($object in $source, $sent, $target) { $object.omaSettings = @($object.omaSettings[0]) } }
            if ($PlainValue) { foreach ($object in $source, $sent) { $object.omaSettings[1].value = $PlainValue } }
            if ($Change) { & $Change $target }
            if ($PlainOnly) { foreach ($object in $source, $sent, $target) { $object.omaSettings = @($object.omaSettings[1]) } }
            $before = $target | ConvertTo-Json -Depth 10
            $script:TestTarget = $target
            Mock -ModuleName SmartM365.IntuneBackupRecovery.Restore Get-IbrTargetObjectState { [pscustomobject]@{ Body = $script:TestTarget; Assignments = @() } }
            $type = @($script:Catalog.types | Where-Object { $_.key -eq 'DeviceConfiguration' })[0]
            $envelope = [pscustomobject]@{ object = $source; ibr = [pscustomobject]@{ secretsIncluded = $Included; secretsNotExported = @() } }
            $module = Get-Module SmartM365.IntuneBackupRecovery.Restore
            $result = & $module { param($Target, $Arguments) $script:TestTarget = $Target; Test-IbrRestoredItem @Arguments } $target @{ Type = $type; Envelope = $envelope; TargetId = 'x'; Endpoint = '/deviceManagement/deviceConfigurations'; ExpectedObject = $sent }
            ($target | ConvertTo-Json -Depth 10) | Should -Be $before
            ($result | ConvertTo-Json -Depth 5) | Should -Not -Match 'CLEAR-FICTITIOUS'
            return $result
        }
    }

    It 'is Partial, with one setting or two' {
        foreach ($second in $false, $true) {
            $result = Get-TestSecretResult -Second $second
            $result.status | Should -Be 'Partial' -Because (@($result.undocumented) -join '; ')
            @($result.documented).Count | Should -Be 1
        }
    }

    It 'stays Failed when <Case>' -ForEach @(
        @{ Case = 'another value differs'; Change = { param($t) $t.omaSettings[1].value = '2' }; Path = '*omaSettings*value*' }
        @{ Case = 'another setting is said encrypted but shows its value'; Change = { param($t) $t.omaSettings[1].isEncrypted = $true }; Path = '*isEncrypted*' }
        @{ Case = 'the name of the secret setting differs'; Change = { param($t) $t.omaSettings[0].displayName = 'z' }; Path = '*displayName*' }
        @{ Case = 'the target holds another value that is not encrypted'; Change = { param($t) $t.omaSettings[0].value = 'other'; $t.omaSettings[0].isEncrypted = $false }; Path = '*value*' }
        @{ Case = 'the secret setting is missing'; Change = { param($t) $t.omaSettings = @($t.omaSettings[1]) }; Path = '*omaSettings*' }
    ) {
        $result = Get-TestSecretResult -Change $Change
        $result.status | Should -Be 'Failed'
        (@($result.undocumented) -join '; ') | Should -BeLike $Path
    }

    It 'is Partial when Intune encrypted a value that the backup holds in clear: <Case>' -ForEach @(
        @{ Case = 'next to a secret of the backup'; Included = @('omaSettings[0].value (encrypted, included)'); Expected = 2 }
        @{ Case = 'the only one to compare'; Included = @(); Expected = 1 }
    ) {
        $hide = { param($t) $t.omaSettings[1].value = '****'; $t.omaSettings[1].isEncrypted = $true; $t.omaSettings[1] | Add-Member secretReferenceValueId 'new-b' }
        $result = if ($Included) { Get-TestSecretResult -Change $hide -Included $Included } else { Get-TestSecretResult -Change $hide -Included @() -PlainOnly }
        $result.status | Should -Be 'Partial' -Because (@($result.undocumented) -join '; ')
        @($result.documented).Count | Should -Be $Expected
        (@($result.documented) -join ' ') | Should -BeLike '*./b*encrypted by Intune, not compared*'
    }

    It 'stays Failed for a clear value that Intune encrypted when <Case>' -ForEach @(
        @{ Case = 'its name differs'; Change = { param($t) $t.omaSettings[1].displayName = 'z' }; Path = '*displayName*' }
        @{ Case = 'its type differs'; Change = { param($t) $t.omaSettings[1] | Add-Member '@odata.type' '#microsoft.graph.omaSettingInteger' }; Path = '*odata.type*' }
        @{ Case = 'the object has another name'; Change = { param($t) $t.displayName = 'z' }; Path = '*displayName*' }
        @{ Case = 'the same address is there twice'; Change = { param($t) $t.omaSettings = @($t.omaSettings) + @($t.omaSettings[1]) }; Path = '*omaSettings*' }
    ) {
        $hide = { param($t) $t.omaSettings[1].value = '****'; $t.omaSettings[1].isEncrypted = $true; & $Change $t }.GetNewClosure()
        $result = Get-TestSecretResult -Change $hide
        $result.status | Should -Be 'Failed'
        (@($result.undocumented) -join '; ') | Should -BeLike $Path
    }

    It 'stays Failed when the value of the backup is only a mask' {
        $hide = { param($t) $t.omaSettings[1].value = '****'; $t.omaSettings[1].isEncrypted = $true }
        (Get-TestSecretResult -Change $hide -PlainValue '****').status | Should -Be 'Failed'
    }

    It 'stays Failed when the value does not come from the backup' {
        (Get-TestSecretResult -Included @()).status | Should -Be 'Failed'
    }
}

Describe 'Certificate (app-only) sign-in' {
    It 'accepts a valid certificate and warns before it expires' {
        (Test-IbrAuthCertificate -Certificate (New-TestCertificate) -WarningDays 30).Status | Should -Be 'Valid'
        $script:LogLines.Clear()
        $soon = Test-IbrAuthCertificate -Certificate (New-TestCertificate -NotAfter ([datetime]::Now.AddDays(10))) -WarningDays 30
        $soon.Status | Should -Be 'ExpiresSoon'
        $soon.DaysLeft | Should -BeLessOrEqual 10
        ($script:LogLines -join ' ') | Should -BeLike '*expires in*'
    }

    It 'refuses the certificate with exit code 3 when <Case>' -ForEach @(
        @{ Case = 'it expired'; Make = { New-TestCertificate -NotBefore ([datetime]::Now.AddDays(-400)) -NotAfter ([datetime]::Now.AddDays(-1)) }; Message = '*expired*' }
        @{ Case = 'it is not valid yet'; Make = { New-TestCertificate -NotBefore ([datetime]::Now.AddDays(2)) -NotAfter ([datetime]::Now.AddDays(300)) }; Message = '*not valid before*' }
        @{ Case = 'its private key is missing'; Make = { $c = New-TestCertificate; [Security.Cryptography.X509Certificates.X509Certificate2]::new($c.Export([Security.Cryptography.X509Certificates.X509ContentType]::Cert)) }; Message = '*private key*' }
    ) {
        $certificate = & $Make
        $caught = $null
        try { Test-IbrAuthCertificate -Certificate $certificate } catch { $caught = $_.Exception }
        $caught | Should -Not -BeNullOrEmpty
        $caught.Message | Should -BeLike $Message
        $caught.Data['IbrExitCode'] | Should -Be 3
    }

    It 'refuses a thumbprint that is not in the certificate stores' {
        $caught = $null
        try { Test-IbrAuthCertificate -Thumbprint ('00' * 20) } catch { $caught = $_.Exception }
        $caught.Message | Should -BeLike '*not found*'
        $caught.Data['IbrExitCode'] | Should -Be 3
    }

    It 'makes the session read only after a certificate sign-in' {
        $tenantProfile = [pscustomobject]@{ Name = 'scheduled'; TenantId = $script:SourceTenant; TenantIdKind = 'Guid'; AuthMode = 'Certificate'; DelegatedSignIn = 'Auto'; ClientId = '11111111-2222-4333-8444-555555555555'; CertificateThumbprint = ('AB' * 20); CertificateExpiryWarningDays = 30; Environment = 'Production' }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Assert-IbrGraphModule { }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Disconnect-MgGraph { }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Test-IbrAuthCertificate { [pscustomobject]@{ Status = 'Valid' } }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Connect-MgGraph { }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Get-IbrGraphContext { [pscustomobject]@{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; Account = $null; ClientId = '11111111-2222-4333-8444-555555555555'; AuthType = 'AppOnly'; Scopes = @('DeviceManagementConfiguration.Read.All', 'DeviceManagementApps.ReadWrite.All') } }
        $script:LogLines.Clear()
        $connection = Connect-IbrGraph -TenantProfile $tenantProfile -Scopes @('DeviceManagementConfiguration.Read.All')
        $connection.Identity | Should -BeLike 'application *'
        Get-IbrGraphSessionMode | Should -Be 'ReadOnly'
        ($script:LogLines -join ' ') | Should -BeLike '*write permissions (DeviceManagementApps.ReadWrite.All)*'
        Initialize-IbrFakeWritableGraph
        { Invoke-IbrGraphRequest -Method GET -Uri '/deviceManagement/deviceManagementScripts' } | Should -Not -Throw
        { Invoke-IbrGraphRequest -Method POST -Uri '/deviceManagement/deviceManagementScripts' -Body @{ displayName = 'x' } } | Should -Throw '*read only (application sign-in with a certificate*'
        { Invoke-IbrGraphRequest -Method DELETE -Uri '/deviceManagement/deviceManagementScripts/1' } | Should -Throw '*read only*'
        @($script:IbrFakeStore.Writes).Count | Should -Be 0
        Disconnect-IbrGraph
        Get-IbrGraphSessionMode | Should -Be 'ReadWrite'
    }

    It 'keeps a BackupOnly profile read only even with a delegated sign-in' {
        $tenantProfile = [pscustomobject]@{ Name = 'source'; TenantId = $script:SourceTenant; TenantIdKind = 'Guid'; AuthMode = 'Delegated'; DelegatedSignIn = 'DeviceCode'; ClientId = ''; CertificateThumbprint = ''; CertificateExpiryWarningDays = 30; Environment = 'Production'; Usage = 'BackupOnly'; RequireEncryption = $true }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Assert-IbrGraphModule { }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Disconnect-MgGraph { }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Connect-MgGraph { }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Get-IbrGraphContext { [pscustomobject]@{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; Account = 'admin@example.invalid'; ClientId = 'c'; AuthType = 'Delegated'; Scopes = @('DeviceManagementConfiguration.ReadWrite.All') } }
        $caught = $null
        try { Connect-IbrGraph -TenantProfile $tenantProfile -Scopes @('DeviceManagementConfiguration.ReadWrite.All') } catch { $caught = $_.Exception }
        $caught.Message | Should -BeLike '*BackupOnly*'
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Graph Connect-MgGraph -Times 0 -Exactly
        [void](Connect-IbrGraph -TenantProfile $tenantProfile -Scopes @('DeviceManagementConfiguration.Read.All'))
        Get-IbrGraphSessionMode | Should -Be 'ReadOnly'
        Initialize-IbrFakeWritableGraph
        { Invoke-IbrGraphRequest -Method PATCH -Uri '/deviceManagement/deviceManagementScripts/1' -Body @{ displayName = 'x' } } | Should -Throw '*read only (BackupOnly tenant profile*'
        @($script:IbrFakeStore.Writes).Count | Should -Be 0
        Disconnect-IbrGraph
    }

    It 'turns a failed sign-in and a tenant mismatch into exit code 3' {
        $tenantProfile = [pscustomobject]@{ Name = 'scheduled'; TenantId = $script:SourceTenant; TenantIdKind = 'Guid'; AuthMode = 'Certificate'; DelegatedSignIn = 'Auto'; ClientId = '11111111-2222-4333-8444-555555555555'; CertificateThumbprint = ('AB' * 20); CertificateExpiryWarningDays = 30; Environment = 'Production' }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Assert-IbrGraphModule { }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Disconnect-MgGraph { }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Test-IbrAuthCertificate { [pscustomobject]@{ Status = 'Valid' } }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Connect-MgGraph { throw 'AADSTS700027: Client assertion contains an invalid signature.' }
        $caught = $null
        try { Connect-IbrGraph -TenantProfile $tenantProfile -Scopes @('x') } catch { $caught = $_.Exception }
        $caught.Message | Should -BeLike '*AADSTS700027*'
        $caught.Data['IbrExitCode'] | Should -Be 3
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Connect-MgGraph { }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Graph Get-IbrGraphContext { [pscustomobject]@{ TenantId = '9b1e7c42-0d3a-4f6b-8e2c-5a7d9f1b3c80'; Account = $null; ClientId = 'c'; AuthType = 'AppOnly'; Scopes = @() } }
        $caught = $null
        try { Connect-IbrGraph -TenantProfile $tenantProfile -Scopes @('x') } catch { $caught = $_.Exception }
        $caught.Message | Should -BeLike '*does not match*'
        $caught.Data['IbrExitCode'] | Should -Be 3
        Get-IbrGraphSessionMode | Should -Be 'ReadWrite'
    }
}

Describe 'Scheduled backup jobs and retention' {
    BeforeAll {
        $script:JobProfile = [pscustomobject]@{ Name = 'scheduled'; TenantId = $script:SourceTenant; TenantIdKind = 'Guid'; AuthMode = 'Certificate'; DelegatedSignIn = 'Auto'; ClientId = 'c'; CertificateThumbprint = ('AB' * 20); CertificateExpiryWarningDays = 30; Environment = 'Production' }
        $script:EncryptionCertificate = New-TestCertificate
        function New-JobConfig([int]$KeepLast = 0, [int]$KeepDays = 0) {
            [pscustomobject]@{
                Graph  = [pscustomobject]@{ BaseUri = 'https://graph.microsoft.com/beta'; V1BaseUri = 'https://graph.microsoft.com/v1.0'; MaxRetries = 1 }
                Backup = [pscustomobject]@{ MaxFileNameLength = 60; WriteContentFiles = $true; Retention = [pscustomobject]@{ KeepLast = $KeepLast; KeepDays = $KeepDays } }
            }
        }
        function New-OldBackup([string]$Root, [string]$Name, [string]$Status, [datetime]$Created) {
            $folder = Join-Path (Join-Path $Root $script:SourceTenant) $Name
            New-Item -ItemType Directory -Path $folder -Force | Out-Null
            if ($Name -notlike '*.partial') {
                $manifest = [ordered]@{ backupSchemaVersion = 2; tenantId = $script:SourceTenant; createdUtc = $Created.ToString('yyyy-MM-ddTHH:mm:ssZ'); status = $Status; types = @(); files = @() }
                [IO.File]::WriteAllText((Join-Path $folder 'manifest.json'), (ConvertTo-Json $manifest -Depth 5))
            }
            (Get-Item $folder).LastWriteTimeUtc = $Created
            return $folder
        }
    }

    BeforeEach {
        # The scheduled task signs in with the application certificate: simulated by a read-only session.
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Backup Connect-IbrGraph { Set-IbrGraphSessionMode -Mode ReadOnly; [pscustomobject]@{ TenantId = '3f5d8a21-6c4b-4e9f-a7d2-1b8c9e0f2a64'; Identity = 'application c'; AuthType = 'AppOnly'; Scopes = @() } }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Backup Disconnect-IbrGraph { Set-IbrGraphSessionMode -Mode ReadWrite }
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Backup Set-IbrGraphSettings { }
        # The fixture has one type that answers 403 (an Incomplete backup): removed here, tested below.
        Initialize-IbrFakeWritableGraph -Mutate { param($store) $store.Errors.Clear() }
    }

    It 'writes a certificate-encrypted backup that needs no password, read only' {
        $root = Join-Path $TestDrive 'job-cert'
        $job = Invoke-IbrBackupJob -Config (New-JobConfig) -TenantProfile $script:JobProfile -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot $root -Protection (New-IbrCertificateProtection -Certificate $script:EncryptionCertificate)
        $job.ExitCode | Should -Be 0
        $job.Result.Path | Should -BeLike '*.ibrenc'
        $job.Check.Valid | Should -BeTrue
        @($script:IbrFakeStore.Writes).Count | Should -Be 0
        (Read-IbrArchiveHeader -Path $job.Result.Path).protection.kind | Should -Be 'Certificate'
        Get-IbrGraphSessionMode | Should -Be 'ReadWrite' -Because 'the session is closed after the job'
    }

    It 'backs up a Production tenant without encryption only when the risks are accepted' {
        $root = Join-Path $TestDrive 'job-plain'
        $arguments = @{ Config = (New-JobConfig); TenantProfile = $script:JobProfile; Catalog = $script:Catalog; Types = $script:AllTypes; BackupRoot = $root }
        { Invoke-IbrBackupJob @arguments } | Should -Throw '*needs -AcceptUnencryptedBackup*'
        Should -Invoke -ModuleName SmartM365.IntuneBackupRecovery.Backup Connect-IbrGraph -Times 0 -Exactly
        Test-Path $root | Should -BeFalse
        { Invoke-IbrBackupJob @arguments -AcceptUnencryptedBackup -IncludeSecrets } | Should -Throw '*needs an encrypted backup*'
        $job = Invoke-IbrBackupJob @arguments -AcceptUnencryptedBackup
        $job.ExitCode | Should -Be 0
        $job.Check.Valid | Should -BeTrue
        Test-Path (Join-Path $job.Result.Path 'manifest.json') | Should -BeTrue
        $job.Result.Manifest.encryption | Should -BeNullOrEmpty
        $strict = $script:JobProfile.PSObject.Copy()
        $strict | Add-Member -NotePropertyName RequireEncryption -NotePropertyValue $true
        $arguments.TenantProfile = $strict
        { Invoke-IbrBackupJob @arguments -AcceptUnencryptedBackup } | Should -Throw '*requires encrypted backups*'
    }

    It 'applies the retention after a usable backup' {
        $root = Join-Path $TestDrive 'job-retention'
        $old1 = New-OldBackup -Root $root -Name '20261201-010000' -Status 'Complete' -Created ([datetime]::UtcNow.AddDays(-17))
        $old2 = New-OldBackup -Root $root -Name '20261210-010000' -Status 'CompletedWithWarnings' -Created ([datetime]::UtcNow.AddDays(-8))
        $old3 = New-OldBackup -Root $root -Name '20261215-010000' -Status 'Complete' -Created ([datetime]::UtcNow.AddDays(-3))
        $incomplete = New-OldBackup -Root $root -Name '20261205-010000' -Status 'Incomplete' -Created ([datetime]::UtcNow.AddDays(-13))
        $partialOld = New-OldBackup -Root $root -Name '20261211-010000.partial' -Status '' -Created ([datetime]::UtcNow.AddDays(-7))
        $job = Invoke-IbrBackupJob -Config (New-JobConfig -KeepLast 2) -TenantProfile $script:JobProfile -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot $root -Protection (New-IbrCertificateProtection -Certificate $script:EncryptionCertificate)
        $job.ExitCode | Should -Be 0
        Test-Path $job.Result.Path | Should -BeTrue
        Test-Path $old3 | Should -BeTrue
        foreach ($path in @($old1, $old2, $incomplete, $partialOld)) { Test-Path $path | Should -BeFalse -Because $path }
        @($job.Removed).Count | Should -Be 4
    }

    It 'returns exit code 2 and removes nothing when the backup is Incomplete' {
        Initialize-IbrFakeWritableGraph -Mutate { param($store) $store.Errors.Clear(); $store.ErrorPatterns['^GET beta /deviceManagement/deviceManagementScripts$'] = 500 }
        $root = Join-Path $TestDrive 'job-incomplete'
        $old = New-OldBackup -Root $root -Name '20261201-010000' -Status 'Complete' -Created ([datetime]::UtcNow.AddDays(-30))
        $job = Invoke-IbrBackupJob -Config (New-JobConfig -KeepLast 1) -TenantProfile $script:JobProfile -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot $root -Protection (New-IbrCertificateProtection -Certificate $script:EncryptionCertificate)
        $job.Result.Status | Should -Be 'Incomplete'
        $job.ExitCode | Should -Be 2
        Test-Path $old | Should -BeTrue
        @($job.Removed).Count | Should -Be 0
    }

    It 'lets a sign-in failure through with exit code 3 and writes nothing' {
        Mock -ModuleName SmartM365.IntuneBackupRecovery.Backup Connect-IbrGraph { throw (New-IbrAuthException -Message 'Sign-in certificate expired.') }
        $root = Join-Path $TestDrive 'job-auth'
        $caught = $null
        try { Invoke-IbrBackupJob -Config (New-JobConfig) -TenantProfile $script:JobProfile -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot $root -Protection (New-IbrCertificateProtection -Certificate $script:EncryptionCertificate) } catch { $caught = $_.Exception }
        $caught.Data['IbrExitCode'] | Should -Be 3
        Test-Path $root | Should -BeFalse
    }

    It 'keeps by age with KeepDays and always keeps the newest usable backup' {
        $root = Join-Path $TestDrive 'retention-days'
        $recent = New-OldBackup -Root $root -Name 'a-recent' -Status 'Complete' -Created ([datetime]::UtcNow.AddDays(-2))
        $older = New-OldBackup -Root $root -Name 'b-older' -Status 'Complete' -Created ([datetime]::UtcNow.AddDays(-20))
        $partialNew = New-OldBackup -Root $root -Name 'c-now.partial' -Status '' -Created ([datetime]::UtcNow.AddHours(-2))
        $removed = @(Invoke-IbrBackupRetention -BackupRoot $root -TenantId $script:SourceTenant -KeepDays 7 -Confirm:$false)
        $removed.Count | Should -Be 1
        Test-Path $older | Should -BeFalse
        Test-Path $recent | Should -BeTrue
        Test-Path $partialNew | Should -BeTrue -Because 'a running or recent interrupted backup is left alone'
        $removed = @(Invoke-IbrBackupRetention -BackupRoot $root -TenantId $script:SourceTenant -KeepDays 1 -Confirm:$false)
        Test-Path $recent | Should -BeTrue -Because 'the newest usable backup is never removed'
    }

    It 'removes the clear working folder of a backup stopped more than one day ago' {
        $before = $env:TMP
        $temp = Join-Path $TestDrive 'retention-temp'
        $root = Join-Path $TestDrive 'retention-clear'
        [void](New-OldBackup -Root $root -Name 'a' -Status 'Complete' -Created ([datetime]::UtcNow.AddDays(-2)))
        $paths = foreach ($line in @(@('a', 30), @('b', 2))) {
            $path = Join-Path $temp ('SmartM365-IBR-Backup-' + $line[0] * 32)
            [void][IO.Directory]::CreateDirectory($path)
            [IO.File]::WriteAllText((Join-Path $path 'secrets.json'), 'plain')
            $time = [datetime]::UtcNow.AddHours(-$line[1])
            [IO.Directory]::SetCreationTimeUtc($path, $time); [IO.Directory]::SetLastWriteTimeUtc($path, $time)
            $path
        }
        try { $env:TMP = $temp; $removed = @(Invoke-IbrBackupRetention -BackupRoot $root -TenantId $script:SourceTenant -KeepLast 5 -Confirm:$false) } finally { $env:TMP = $before }
        $removed.Path | Should -Be $paths[0]
        Test-Path -LiteralPath $paths[0] | Should -BeFalse
        Test-Path -LiteralPath $paths[1] | Should -BeTrue
    }

    It 'removes nothing when retention is off or with -WhatIf' {
        $root = Join-Path $TestDrive 'retention-off'
        $one = New-OldBackup -Root $root -Name 'one' -Status 'Complete' -Created ([datetime]::UtcNow.AddDays(-50))
        $two = New-OldBackup -Root $root -Name 'two' -Status 'Complete' -Created ([datetime]::UtcNow.AddDays(-40))
        @(Invoke-IbrBackupRetention -BackupRoot $root -TenantId $script:SourceTenant -Confirm:$false).Count | Should -Be 0
        @(Invoke-IbrBackupRetention -BackupRoot $root -TenantId $script:SourceTenant -KeepLast 1 -WhatIf).Count | Should -Be 0
        Test-Path $one | Should -BeTrue
        Test-Path $two | Should -BeTrue
    }

    It 'counts encrypted archives with their header' {
        $root = Join-Path $TestDrive 'retention-archives'
        $tenantFolder = Join-Path $root $script:SourceTenant
        New-Item -ItemType Directory -Path $tenantFolder -Force | Out-Null
        $paths = foreach ($index in 1..3) {
            $folder = New-TestFolder -Name ("arch$index")
            $created = [datetime]::UtcNow.AddDays(-10 * $index).ToString('yyyy-MM-ddTHH:mm:ssZ')
            (Protect-IbrBackupFolder -Path $folder -Protection (New-TestProtection) -DestinationPath (Join-Path $tenantFolder ("2026120$index.ibrenc")) -Metadata @{ tenantId = $script:SourceTenant; status = 'Complete'; createdUtc = $created; objects = 1 } -RemoveSource -Confirm:$false).Path
        }
        $removed = @(Invoke-IbrBackupRetention -BackupRoot $root -TenantId $script:SourceTenant -KeepLast 1 -Confirm:$false)
        $removed.Count | Should -Be 2
        Test-Path $paths[0] | Should -BeTrue
    }
}

Describe 'Backup schema migrations' {
    BeforeAll {
        Initialize-IbrFakeWritableGraph
        $script:PlainBackup = (Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot (Join-Path $TestDrive 'migration') -TenantId $script:SourceTenant).Path
    }

    It 'reads a schema 1 backup as the current schema without changing its files' {
        $copy = Join-Path $TestDrive 'schema1'
        Copy-Item -LiteralPath $script:PlainBackup -Destination $copy -Recurse
        $manifestPath = Join-Path $copy 'manifest.json'
        $manifest = Get-Content $manifestPath -Raw | ConvertFrom-Json -AsHashtable
        $manifest.backupSchemaVersion = 1
        foreach ($name in @('secretValues', 'encryption', 'intuneServiceRelease', 'intuneServiceReleaseSource', 'intuneServiceReleaseDetectedAtUtc', 'intuneServiceReleaseStatus')) { $manifest.Remove($name) }
        $envelopeFile = Get-ChildItem -LiteralPath (Join-Path $copy 'PowerShellScript') -Filter '*.json' | Where-Object { $_.Name -notlike '*.assignments.json' } | Select-Object -First 1
        $envelope = Get-Content $envelopeFile.FullName -Raw | ConvertFrom-Json -AsHashtable
        $envelope.ibr.Remove('secretsIncluded')
        [IO.File]::WriteAllText($envelopeFile.FullName, (ConvertTo-Json $envelope -Depth 50))
        $relative = 'PowerShellScript/' + $envelopeFile.Name
        foreach ($file in $manifest.files) { if ($file.path -eq $relative) { $file.sha256 = (Get-FileHash $envelopeFile.FullName -Algorithm SHA256).Hash.ToLowerInvariant(); $file.size = (Get-Item $envelopeFile.FullName).Length } }
        [IO.File]::WriteAllText($manifestPath, (ConvertTo-Json $manifest -Depth 50))
        $before = (Get-FileHash $manifestPath).Hash
        $script:LogLines.Clear()
        $source = Import-IbrRestoreSource -Path $copy -Catalog $script:Catalog
        @($source.Items | Where-Object { $_.Problems.Count -gt 0 }).Count | Should -Be 0
        $source.Manifest.backupSchemaVersion | Should -Be 3
        $source.Manifest.intuneServiceReleaseStatus | Should -Be 'Unknown'
        $source.Manifest.migratedFrom | Should -Be 1
        $source.Manifest.secretValues | Should -Be 0
        $item = @($source.Items | Where-Object { $_.File -eq $relative -or $_.File -eq $relative.Replace('/', '\') })[0]
        $item.Envelope.ibr.PSObject.Properties.Name | Should -Contain 'secretsIncluded'
        (Get-FileHash $manifestPath).Hash | Should -Be $before
        ($script:LogLines -join ' ') | Should -BeLike '*schema 1 read as schema 3*'
    }

    It 'refuses a schema it does not know' {
        { Update-IbrBackupSchema -Manifest ([pscustomobject]@{ backupSchemaVersion = 0 }) } | Should -Throw '*No migration*'
    }
}

Describe 'Compare' {
    BeforeAll {
        Initialize-IbrFakeWritableGraph
        $script:CompareRoot = Join-Path $TestDrive 'compare'
        $script:Before = Import-IbrRestoreSource -Path (Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot $script:CompareRoot -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 18, 9, 0, 0, [DateTimeKind]::Utc))).Path -Catalog $script:Catalog
        $script:ScriptItem = @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/deviceManagementScripts')[0]
        $script:ScriptItem['description'] = 'Changed-Description-Value-Not-In-Report'
        $filter = @(Get-IbrFakeStoredItem -CollectionPath '/deviceManagement/assignmentFilters')[0]
        $script:IbrFakeStore.Collections['beta /deviceManagement/assignmentFilters'].Remove([string]$filter['id'])
        $script:IbrFakeStore.Collections['beta /deviceManagement/roleScopeTags']['99'] = [ordered]@{ id = '99'; displayName = 'Compare-New-Tag'; description = ''; isBuiltIn = $false }
        $script:After = Import-IbrRestoreSource -Path (Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot $script:CompareRoot -TenantId $script:SourceTenant -Timestamp ([datetime]::new(2026, 12, 18, 10, 0, 0, [DateTimeKind]::Utc))).Path -Catalog $script:Catalog
        $script:Comparison = Compare-IbrBackupSource -Reference $script:Before -Difference $script:After -Catalog $script:Catalog
    }

    It 'finds nothing between a backup and itself' {
        $same = Compare-IbrBackupSource -Reference $script:Before -Difference $script:Before -Catalog $script:Catalog
        $same.summary.Same | Should -Be 42
        $same.summary.Changed + $same.summary.OnlyInReference + $same.summary.OnlyInDifference | Should -Be 0
    }

    It 'reports changed, removed and added objects of the same tenant' {
        $script:Comparison.sameTenant | Should -BeTrue
        $changed = @($script:Comparison.items | Where-Object { $_.status -eq 'Changed' })
        $changed.Count | Should -Be 1
        $changed[0].typeKey | Should -Be 'PowerShellScript'
        @($changed[0].differences) -like 'description (*' | Should -Not -BeNullOrEmpty
        @($script:Comparison.items | Where-Object { $_.status -eq 'OnlyInReference' }).typeKey | Should -Contain 'AssignmentFilter'
        @($script:Comparison.items | Where-Object { $_.status -eq 'OnlyInDifference' }).displayName | Should -Contain 'Compare-New-Tag'
    }

    It 'writes reports with paths only, never values' {
        $report = Save-IbrCompareReport -Comparison $script:Comparison -Folder (Join-Path $TestDrive 'compare-report') -Confirm:$false
        foreach ($path in @($report.Json, $report.Html)) {
            Test-Path $path | Should -BeTrue
            [IO.File]::ReadAllText($path) | Should -Not -BeLike '*Changed-Description-Value-Not-In-Report*'
        }
        [IO.File]::ReadAllText($report.Html) | Should -BeLike '*description (*'
    }

    It 'pairs by name across tenants and does not compare assignments' {
        $other = [pscustomobject]@{ Path = 'other'; Manifest = [pscustomobject]@{ tenantId = $script:TargetTenant; createdUtc = '' }; Items = $script:Before.Items }
        $cross = Compare-IbrBackupSource -Reference $script:Before -Difference $other -Catalog $script:Catalog
        $cross.sameTenant | Should -BeFalse
        $cross.notes[0] | Should -BeLike '*different tenants*'
        @($cross.items | Where-Object { $_.pairedBy -eq 'id' }).Count | Should -Be 0
        @($cross.items | Where-Object { @($_.differences) -like 'assignment*' }).Count | Should -Be 0
    }

    It 'compares an encrypted backup opened with its password' {
        $archive = Invoke-IbrBackup -Catalog $script:Catalog -Types $script:AllTypes -BackupRoot (Join-Path $TestDrive 'compare-enc') -TenantId $script:SourceTenant -Protection (New-TestProtection)
        $opened = Open-IbrBackupSource -Path $archive.Path -Catalog $script:Catalog -Protection (New-TestProtection)
        $result = Compare-IbrBackupSource -Reference $script:After -Difference $opened -Catalog $script:Catalog
        $result.summary.Changed + $result.summary.OnlyInReference + $result.summary.OnlyInDifference | Should -Be 0
        { Open-IbrBackupSource -Path $archive.Path -Catalog $script:Catalog -Protection (New-TestProtection 'Wrong-Password-Here-1') } | Should -Throw '*Wrong password*'
    }
}

Describe 'Password typed twice' {
    It 'compares two SecureStrings without a plain-text copy, like the window and the command line' {
        $a = New-TestPassword 'Same-Password-2026' # secret-scan:allow
        $b = New-TestPassword 'Same-Password-2026' # secret-scan:allow
        $c = New-TestPassword 'Same-Password-2027' # secret-scan:allow
        $d = New-TestPassword 'Same-Password-20266' # secret-scan:allow
        Test-IbrSecureStringEqual -First $a -Second $b | Should -BeTrue
        Test-IbrSecureStringEqual -First $a -Second $c | Should -BeFalse
        Test-IbrSecureStringEqual -First $a -Second $d | Should -BeFalse
    }

    It 'no longer converts passwords to plain text in the command line or the window' {
        foreach ($file in @('SmartM365-IntuneBackupRecovery.ps1', 'UI\SmartM365-IntuneBackupRecovery-GUI.ps1')) {
            $text = [IO.File]::ReadAllText((Join-Path $script:AppRoot $file))
            $text | Should -Not -Match 'ConvertFrom-SecureString[^\r\n]*-AsPlainText' -Because $file
            $text | Should -Match 'Test-IbrSecureStringEqual' -Because $file
        }
    }
}
# SIG # Begin signature block
# MIIeYwYJKoZIhvcNAQcCoIIeVDCCHlACAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCCwmk0F+mh6L+Aq
# by/o/Ph6fl27QTe0gp4ktCu4gPsrjaCCF/swggS9MIIDJaADAgECAhAebu87xzjh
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
# hvcNAQkEMSIEIDFsmcuoGXPHe+PbdSqpG7DVqpe7MOoUzyjfFwmE29GGMA0GCSqG
# SIb3DQEBAQUABIIBgKzrQBNzmG/K/RpIXJy61VyPPvok3JgkW9hHR5Ov06hBC2Il
# DsmhxtcYos3CcGuqxFMRFUkCYQJ0RzWYBfBGmJPS35vxNohNG6fZiOhl2bMrG1lw
# NwYmmy2exr6t9NvqzQHrhHMRMc/i2TYRZf/uFRAEgZNImTdmL0nFe+Hih17G7F+u
# ck9O73N77TLt+ECNV/g6QLgnVMLo+VnzB7MuJ9dqYhTzd68YfbJMS9UOb0lPBVoS
# KVScQPzNcyjO0XkpulNDUll2BZr7EJ2gkAWUVeRHBt2dM7Y/AoNvjKPv2fl8HQjC
# ZA+J+5lLsZpgnhx3Gk6nwGBrlt7FUcdyuXCUqmpJdhvbsMLp9rpJEDS7xUVE5aBU
# DQJ5zR1eYjLTMW53hJ37vOj8fYcmYe2NDfVgMXihrqyYKWcVv1s7ewww9NzWF4Is
# hCmDgio+zW8f5SqIYszCDjnhTbFLASp6go30EEpAz+kgCMGTf8HOpc6ZNgzHJE/y
# Mh4oE7p31kTru444yKGCAyYwggMiBgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYg
# MjAyNSBDQTECEAhP3DNPfkVO28MPj/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkq
# hkiG9w0BCQMxCwYJKoZIhvcNAQcBMBwGCSqGSIb3DQEJBTEPFw0yNjEyMjcxNTU1
# MjhaMC8GCSqGSIb3DQEJBDEiBCA1jsh2vI4scuWu3xdZUhEztESvLSp+lsu22RVs
# AyxtrDANBgkqhkiG9w0BAQEFAASCAgCOrVhszojTPaMd5++6TfSJgUPrJDKMRyvj
# zuJawYv4Ve6xu4wLS81I0NPEEwyC7DqpRdRW0/BMtUVxnfgFFbn6ODff7vfzX0yU
# 5v9+qTtaH+2Mg2c6ftCX/W9DkI+LEEDZLLjnwWh7uSsMWjZYWBzZ7U6JNYATvqM7
# T9LeKX7EXScLMx9UKmjbpg2S6EIzI0rO2N0zDf3RljrzVRiTy1RFHRGk6gaxx44v
# YThWy9twMfFKpOqD5MyRaBCWwHYIHNEDd1SX7YIq+GLE4f9AFoNF7hiYuU/eeZGz
# JPfqWv+UJI852sku8p5mv2RFVgx6tp00xe9wmG5Nxn06DOMRrQIsoXM3gEIOc81V
# T9E7fYqG1Ekgy2c0ykxT4IWHxs8XuiN9DLdt0xzwllFgnRr6gtgUmnOMN6+L1aR5
# lOduTXc//tPtQm/sQ/VaHJ7KLpEhZqEn5WaBhUmjnPMqezxL6wyRwy0sffaqlzEQ
# 2j4mRGy86mX0Ecl+YQEoh1MiOOLsfmDlBeKwg/iXzdL2a/IpxE6MEMnX3SWchcRH
# ya0HRHjOCsb/q86cDcLBA8Y4qf+33JvTp4s7Z7GoRwWpST5/rd5XBgiIOkyuAYdY
# T+8VoGXj+fW2h9O9TqUWQLWKwPTTG6iQcon2eoMBwMXpls50QDaDwGdK44jz8J2/
# 9NmcafSmag==
# SIG # End signature block
